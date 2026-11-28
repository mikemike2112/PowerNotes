using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Model;

namespace PowerNotes.Core.Edit;

/// <summary>Revisione: accetta / rifiuta tutte le modifiche rilevate del corpo.</summary>
public sealed partial class EditorSession
{
    // ponytail: solo corpo (non intestazioni/note) e tutte le revisioni insieme, non una alla volta → accettazione per selezione
    static bool IsRev(OpenXmlElement e) => e is InsertedRun or DeletedRun or MoveFromRun or MoveToRun or Inserted or Deleted or MoveFrom or MoveTo
        or RunPropertiesChange or ParagraphPropertiesChange or SectionPropertiesChange or TablePropertiesChange or TableGridChange or TableRowPropertiesChange or TableCellPropertiesChange
        or ParagraphMarkRunPropertiesChange or NumberingChange or CellInsertion or CellDeletion or CellMerge
        or MoveFromRangeStart or MoveFromRangeEnd or MoveToRangeStart or MoveToRangeEnd;

    public int RevisionCount() => Doc.Body.Descendants().Count(IsRev);

    public void AcceptAllRevisions() => ResolveRevisions(true);
    public bool AcceptRevisionsAtSelection() => ResolveRevisions(true, ScopeAtSelection());
    public bool RejectRevisionsAtSelection() => ResolveRevisions(false, ScopeAtSelection());
    public void RejectAllRevisions() => ResolveRevisions(false);

    static void Unwrap(OpenXmlElement e)
    {
        foreach (var c in e.ChildElements.ToList()) { c.Remove(); e.InsertBeforeSelf(c); }
        e.Remove();
    }

    bool ResolveRevisions(bool accept, HashSet<OpenXmlElement>? scope = null)
    {
        if (scope is { Count: 0 } || RevisionCount() == 0) return false;
        bool In(OpenXmlElement e) => scope == null || scope.Contains(e);
        Begin();
        var body = Doc.Body;
        // 1. contenitori di run: inserito/spostato-a si tengono se accetto, cancellato/spostato-da si tengono se rifiuto
        foreach (var e in body.Descendants().Where(x => x is InsertedRun or DeletedRun or MoveFromRun or MoveToRun && In(x)).ToList())
        {
            bool keep = e is InsertedRun or MoveToRun ? accept : !accept;
            if (!keep) { e.Remove(); continue; }
            if (e is DeletedRun or MoveFromRun)
            {
                foreach (var dt in e.Descendants<DeletedText>().ToList()) dt.InsertBeforeSelf(new Text(dt.Text) { Space = SpaceProcessingModeValues.Preserve }).Parent!.RemoveChild(dt);
                foreach (var dc in e.Descendants<DeletedFieldCode>().ToList()) dc.InsertBeforeSelf(new FieldCode(dc.Text) { Space = SpaceProcessingModeValues.Preserve }).Parent!.RemoveChild(dc);
            }
            Unwrap(e);
        }
        // 2. righe di tabella
        foreach (var tr in body.Descendants<TableRow>().ToList())
        {
            var trp = tr.TableRowProperties;
            if (trp == null) continue;
            bool ins = trp.GetFirstChild<Inserted>() is { } ri && In(ri), del = trp.GetFirstChild<Deleted>() is { } rd && In(rd);
            if ((ins && !accept) || (del && accept)) { tr.Remove(); continue; }
            if (ins) trp.GetFirstChild<Inserted>()!.Remove(); if (del) trp.GetFirstChild<Deleted>()!.Remove();
        }
        // 3. segni di paragrafo: se il segno sparisce (cancellato accettato / inserito rifiutato) il paragrafo si fonde col successivo
        foreach (var p in body.Descendants<Paragraph>().ToList())
        {
            var mark = p.ParagraphProperties?.ParagraphMarkRunProperties;
            if (mark == null) continue;
            var mi = (mark.GetFirstChild<Inserted>() as OpenXmlElement ?? mark.GetFirstChild<MoveTo>()); var md = (mark.GetFirstChild<Deleted>() as OpenXmlElement ?? mark.GetFirstChild<MoveFrom>());
            bool ins = mi != null && In(mi), del = md != null && In(md);
            if (ins) mi!.Remove(); if (del) md!.Remove();
            if (!((del && accept) || (ins && !accept))) continue;
            if (p.ParagraphProperties?.SectionProperties != null || p.NextSibling() is not Paragraph next) continue;   // fine sezione / seguito da tabella: segno conservato
            var content = p.ChildElements.Where(c => c is not ParagraphProperties).ToList();
            OpenXmlElement? at = next.ParagraphProperties;
            foreach (var c in content) { c.Remove(); if (at == null) { next.InsertAt(c, 0); at = c; } else { at.InsertAfterSelf(c); at = c; } }
            p.Remove();
        }
        // 4. modifiche di formato: accetto = tengo il nuovo; rifiuto = ripristino il vecchio
        foreach (var ch in body.Descendants().Where(x => x is RunPropertiesChange or ParagraphPropertiesChange or ParagraphMarkRunPropertiesChange && In(x)).ToList())
        {
            var host = ch.Parent;
            if (!accept && host != null)
            {
                if (ch is RunPropertiesChange rc && rc.PreviousRunProperties is { } old) { foreach (var c in host.ChildElements.Where(x => x != ch).ToList()) c.Remove(); foreach (var c in old.ChildElements.ToList()) { c.Remove(); host.InsertBefore(c, ch); } }
                else if (ch is ParagraphPropertiesChange pc && pc.ParagraphPropertiesExtended is { } op)
                {
                    foreach (var c in host.ChildElements.Where(x => x is not (ParagraphMarkRunProperties or SectionProperties or ParagraphPropertiesChange)).ToList()) c.Remove();
                    int i = 0; foreach (var c in op.ChildElements.Where(x => x is not (ParagraphMarkRunProperties or SectionProperties)).ToList()) { c.Remove(); host.InsertAt(c, i++); }
                }
                else if (ch is ParagraphMarkRunPropertiesChange mc && mc.PreviousParagraphMarkRunProperties is { } om) { foreach (var c in host.ChildElements.Where(x => x != ch).ToList()) c.Remove(); foreach (var c in om.ChildElements.ToList()) { c.Remove(); host.InsertBefore(c, ch); } }
            }
            ch.Remove();
        }
        // 5. resto: marcatori residui (altre *Change, intervalli di spostamento)
        if (scope == null) foreach (var e in body.Descendants().Where(IsRev).ToList()) e.Remove();
        var ps = Paragraphs();
        if (!ps.Contains(Caret.P)) Set(new Pos(ps[0], 0)); else Set(new Pos(Caret.P, Math.Min(Caret.Off, ParaText.Length(Caret.P))));
        Changed();
        return true;
    }
}

public sealed partial class EditorSession
{
    public sealed record TextStats(int Words, int Chars, int CharsNoSpaces, int Paragraphs);


    /// <summary>Paragrafi di note a piè di pagina/di chiusura (senza separatori) e caselle di testo (senza il Fallback di mc:AlternateContent, che duplica la scelta).</summary>
    IEnumerable<string> ExtraTexts()
    {
        var main = Doc.Pkg.MainDocumentPart!;
        static string T(Paragraph p) => string.Concat(p.Descendants<Text>().Select(t => t.Text));
        foreach (var fn in (main.FootnotesPart?.Footnotes?.Elements<Footnote>() ?? Enumerable.Empty<Footnote>()).Where(f => f.Type == null || f.Type.Value == FootnoteEndnoteValues.Normal))
            foreach (var p in fn.Descendants<Paragraph>()) yield return T(p);
        foreach (var en in (main.EndnotesPart?.Endnotes?.Elements<Endnote>() ?? Enumerable.Empty<Endnote>()).Where(f => f.Type == null || f.Type.Value == FootnoteEndnoteValues.Normal))
            foreach (var p in en.Descendants<Paragraph>()) yield return T(p);
        foreach (var tb in Doc.Body.Descendants<TextBoxContent>().Where(x => !x.Ancestors<AlternateContentFallback>().Any()))
            foreach (var p in tb.Elements<Paragraph>()) yield return T(p);
    }

    /// <summary>Conteggio del corpo o della selezione; extra: aggiunge note e caselle di testo. ponytail: intestazioni/piè escluse (come Word) e caselle di testo senza forme annidate.</summary>
    public TextStats Stats(bool selectionOnly = false, bool extra = false)
    {
        string[] paras = selectionOnly && HasSelection ? SelectedText().Split('\n') : Paragraphs().Select(ParaText.Text).Concat(extra ? ExtraTexts() : []).ToArray();
        int w = 0, c = 0, cn = 0;
        foreach (var t in paras)
        {
            w += t.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Count(x => x.Any(ch => ch != '￼'));
            var vis = t.Replace("￼", "").Replace("\n", "");
            c += vis.Length; cn += vis.Count(ch => !char.IsWhiteSpace(ch));
        }
        return new TextStats(w, c, cn, paras.Length);
    }
}

public sealed partial class EditorSession
{
    static bool IsRevMarker(OpenXmlElement e) => IsRev(e) && e is not (MoveFromRangeStart or MoveFromRangeEnd or MoveToRangeStart or MoveToRangeEnd);

    /// <summary>Posizione (paragrafo, intervallo di offset) di una revisione; null se non collocabile.</summary>
    (Paragraph P, int S, int E)? RevSpan(OpenXmlElement e)
    {
        var tr = e.Parent is TableRowProperties ? e.Ancestors<TableRow>().FirstOrDefault() : null;
        var p = tr != null ? tr.Descendants<Paragraph>().FirstOrDefault() : e.Ancestors<Paragraph>().FirstOrDefault();
        if (p == null) return null;
        if (tr != null) return (p, 0, 0);
        int len = ParaText.Length(p);
        if (e.Ancestors<ParagraphProperties>().Any() || e is ParagraphPropertiesChange) return (p, len, len);   // segno di paragrafo
        var all = p.Descendants().ToList(); int ei = all.IndexOf(e);
        var leaves = ParaText.Leaves(p);
        var host = e is RunPropertiesChange ? e.Ancestors<Run>().FirstOrDefault() : null;
        var inside = leaves.Where(l => host != null ? l.Run == host : l.El.Ancestors().Contains(e)).ToList();
        int s = inside.Count > 0 ? inside.Min(l => l.Start) : leaves.Where(l => all.IndexOf(l.El) < ei).Sum(l => l.Length);
        return (p, s, inside.Count > 0 ? inside.Max(l => l.End) : s);
    }

    /// <summary>Revisioni sul cursore (la prima) o nella selezione.</summary>
    HashSet<OpenXmlElement> ScopeAtSelection()
    {
        var ps = Paragraphs();
        var (a, b) = Range;
        var ka = (ps.IndexOf(a.P), a.Off); var kb = (ps.IndexOf(b.P), b.Off);
        var res = new HashSet<OpenXmlElement>();
        foreach (var e in Doc.Body.Descendants().Where(IsRevMarker))
        {
            if (RevSpan(e) is not { } sp) continue;
            int pi = ps.IndexOf(sp.P); if (pi < 0) continue;
            var s = (pi, sp.S); var en = (pi, sp.E);
            // selezione: le revisioni senza testo (cancellazioni, segni) contano solo se strettamente dentro; quelle adiacenti ai bordi no
            bool hit = !HasSelection ? s.CompareTo(ka) <= 0 && en.CompareTo(ka) >= 0
                : sp.S == sp.E ? s.CompareTo(ka) > 0 && s.CompareTo(kb) < 0 : s.CompareTo(kb) < 0 && en.CompareTo(ka) > 0;
            if (!hit) continue;
            res.Add(e);
            if (!HasSelection) break;   // sul cursore: una sola revisione
        }
        return res;
    }

    /// <summary>Seleziona la revisione successiva/precedente al cursore; false se non ce ne sono.</summary>
    public bool GoToRevision(bool next)
    {
        var ps = Paragraphs();
        var cur = (ps.IndexOf(Range.Start.P), Range.Start.Off); var curE = (ps.IndexOf(Range.End.P), Range.End.Off);
        var cand = new List<(Paragraph P, int S, int E, (int, int) Key)>();
        foreach (var e in Doc.Body.Descendants().Where(IsRevMarker))
            if (RevSpan(e) is { } sp && ps.IndexOf(sp.P) is var pi and >= 0) cand.Add((sp.P, sp.S, sp.E, (pi, sp.S)));
        var pick = next ? cand.Where(c => HasSelection ? c.Key.CompareTo(curE) >= 0 && c.Key.CompareTo(cur) > 0 : c.Key.CompareTo(cur) > 0).OrderBy(c => c.Key).Cast<(Paragraph P, int S, int E, (int, int) Key)?>().FirstOrDefault()
                         : cand.Where(c => c.Key.CompareTo(cur) < 0).OrderByDescending(c => c.Key).Cast<(Paragraph P, int S, int E, (int, int) Key)?>().FirstOrDefault();
        if (pick is not { } t) return false;
        SetCaret(t.P, t.S); SetCaret(t.P, t.E, true);
        return true;
    }
}
