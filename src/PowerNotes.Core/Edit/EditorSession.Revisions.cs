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
    public void RejectAllRevisions() => ResolveRevisions(false);

    static void Unwrap(OpenXmlElement e)
    {
        foreach (var c in e.ChildElements.ToList()) { c.Remove(); e.InsertBeforeSelf(c); }
        e.Remove();
    }

    void ResolveRevisions(bool accept)
    {
        if (RevisionCount() == 0) return;
        Begin();
        var body = Doc.Body;
        // 1. contenitori di run: inserito/spostato-a si tengono se accetto, cancellato/spostato-da si tengono se rifiuto
        foreach (var e in body.Descendants().Where(x => x is InsertedRun or DeletedRun or MoveFromRun or MoveToRun).ToList())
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
            bool ins = trp.GetFirstChild<Inserted>() != null, del = trp.GetFirstChild<Deleted>() != null;
            if ((ins && !accept) || (del && accept)) { tr.Remove(); continue; }
            trp.GetFirstChild<Inserted>()?.Remove(); trp.GetFirstChild<Deleted>()?.Remove();
        }
        // 3. segni di paragrafo: se il segno sparisce (cancellato accettato / inserito rifiutato) il paragrafo si fonde col successivo
        foreach (var p in body.Descendants<Paragraph>().ToList())
        {
            var mark = p.ParagraphProperties?.ParagraphMarkRunProperties;
            if (mark == null) continue;
            bool ins = mark.GetFirstChild<Inserted>() != null || mark.GetFirstChild<MoveTo>() != null, del = mark.GetFirstChild<Deleted>() != null || mark.GetFirstChild<MoveFrom>() != null;
            mark.GetFirstChild<Inserted>()?.Remove(); mark.GetFirstChild<MoveTo>()?.Remove(); mark.GetFirstChild<Deleted>()?.Remove(); mark.GetFirstChild<MoveFrom>()?.Remove();
            if (!((del && accept) || (ins && !accept))) continue;
            if (p.ParagraphProperties?.SectionProperties != null || p.NextSibling() is not Paragraph next) continue;   // fine sezione / seguito da tabella: segno conservato
            var content = p.ChildElements.Where(c => c is not ParagraphProperties).ToList();
            OpenXmlElement? at = next.ParagraphProperties;
            foreach (var c in content) { c.Remove(); if (at == null) { next.InsertAt(c, 0); at = c; } else { at.InsertAfterSelf(c); at = c; } }
            p.Remove();
        }
        // 4. modifiche di formato: accetto = tengo il nuovo; rifiuto = ripristino il vecchio
        foreach (var ch in body.Descendants().Where(x => x is RunPropertiesChange or ParagraphPropertiesChange or ParagraphMarkRunPropertiesChange).ToList())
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
        foreach (var e in body.Descendants().Where(IsRev).ToList()) e.Remove();
        var ps = Paragraphs();
        if (!ps.Contains(Caret.P)) Set(new Pos(ps[0], 0)); else Set(new Pos(Caret.P, Math.Min(Caret.Off, ParaText.Length(Caret.P))));
        Changed();
    }
}

public sealed partial class EditorSession
{
    public sealed record TextStats(int Words, int Chars, int CharsNoSpaces, int Paragraphs);

    /// <summary>Conteggio del corpo (o della selezione). ponytail: note, caselle di testo e intestazioni escluse → includerle come Word.</summary>
    public TextStats Stats(bool selectionOnly = false)
    {
        string[] paras = selectionOnly && HasSelection ? SelectedText().Split('\n') : Paragraphs().Select(ParaText.Text).ToArray();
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
