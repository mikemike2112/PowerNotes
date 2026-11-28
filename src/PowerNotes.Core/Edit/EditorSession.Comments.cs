using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Model;

namespace PowerNotes.Core.Edit;

/// <summary>Commenti: inserimento sulla selezione (comments.xml + commentRangeStart/End + commentReference), elenco, eliminazione.</summary>
public sealed partial class EditorSession
{
    public sealed record CommentInfo(long Id, string Author, string Text, string Anchor);

    /// <summary>Inserisce nodi in sequenza all'offset: prima della foglia che vi inizia, altrimenti in coda al paragrafo.</summary>
    static void PlaceNodes(Paragraph p, int off, params OpenXmlElement[] nodes)
    {
        XmlOps.EnsureBoundary(p, off);
        var leaves = ParaText.Leaves(p);
        var at = leaves.FirstOrDefault(l => l.Start == off);
        if (at != null) { foreach (var n in nodes) at.Run.InsertBeforeSelf(n); return; }
        OpenXmlElement prev = leaves.LastOrDefault()?.Run ?? (OpenXmlElement?)p.ParagraphProperties ?? p;
        if (prev == p) { foreach (var n in nodes) p.Append(n); return; }
        foreach (var n in nodes) { prev.InsertAfterSelf(n); prev = n; }
    }

    /// <summary>ponytail: commento di solo testo, senza risposte né resa sul foglio → fili di risposta (commentsExtended) e riquadro dei commenti.</summary>
    public void InsertComment(string text, string? author = null)
    {
        text = XmlOps.Clean(text ?? "").Trim();
        if (text.Length == 0) throw new ArgumentException("Il commento è vuoto.");
        if (EditingHF || Caret.P.Ancestors<Body>().Count() == 0 || Caret.P.Ancestors<Footnote>().Any() || Caret.P.Ancestors<Endnote>().Any()) throw new InvalidOperationException("I commenti si inseriscono solo nel corpo del documento.");
        author = XmlOps.Clean(author ?? "").Trim(); if (author.Length == 0) author = "Autore";
        if (author.Length > 100) author = author[..100];
        var main = Doc.Pkg.MainDocumentPart!;
        var cp = main.WordprocessingCommentsPart ?? main.AddNewPart<WordprocessingCommentsPart>();
        cp.Comments ??= new Comments();
        Begin();   // dopo la creazione della parte: l'istantanea di annullamento la contiene già (vuota)
        long id = cp.Comments.Elements<Comment>().Select(c => c.Id?.Value is { } s && long.TryParse(s, out var n) ? n : 0).DefaultIfEmpty(-1).Max() + 1;
        string initials = string.Concat(author.Split(' ', StringSplitOptions.RemoveEmptyEntries).Take(3).Select(w => char.ToUpperInvariant(w[0])));
        var c = new Comment(new Paragraph(new Run(new AnnotationReferenceMark()), new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve })))
        { Id = id.ToString(), Author = author, Initials = initials, Date = DateTime.UtcNow };
        cp.Comments.Append(c);
        var (a, b) = Range;
        var start = new CommentRangeStart { Id = id.ToString() }; var end = new CommentRangeEnd { Id = id.ToString() };
        var rr = new Run(new CommentReference { Id = id.ToString() });
        if (a.P == b.P && a.Off == b.Off) PlaceNodes(a.P, a.Off, start, end, rr);
        else { PlaceNodes(b.P, b.Off, end, rr); PlaceNodes(a.P, a.Off, start); }
        Set(new Pos(Caret.P, Math.Min(Caret.Off, ParaText.Length(Caret.P))));
        Changed();
    }

    int OffsetOf(OpenXmlElement e)
    {
        var p = e.Ancestors<Paragraph>().First();
        var all = p.Descendants().ToList(); int ei = all.IndexOf(e);
        return ParaText.Leaves(p).Where(l => all.IndexOf(l.El) < ei).Sum(l => l.Length);
    }

    List<(string Id, Paragraph SP, int SO, Paragraph EP, int EO)> CommentRanges()
    {
        var res = new List<(string, Paragraph, int, Paragraph, int)>();
        foreach (var s in Doc.Body.Descendants<CommentRangeStart>())
        {
            var end = Doc.Body.Descendants<CommentRangeEnd>().FirstOrDefault(x => x.Id?.Value == s.Id?.Value);
            if (s.Id?.Value is not { } id || end == null || s.Ancestors<Paragraph>().FirstOrDefault() is not { } sp || end.Ancestors<Paragraph>().FirstOrDefault() is not { } ep) continue;
            res.Add((id, sp, OffsetOf(s), ep, OffsetOf(end)));
        }
        return res;
    }

    string AnchorText(Paragraph sp, int so, Paragraph ep, int eo)
    {
        if (sp == ep) { var t = ParaText.Text(sp); return t[Math.Min(so, t.Length)..Math.Clamp(eo, Math.Min(so, t.Length), t.Length)]; }
        var ts = ParaText.Text(sp); return ts[Math.Min(so, ts.Length)..] + "…";
    }

    public List<CommentInfo> Comments()
    {
        var cp = Doc.Pkg.MainDocumentPart?.WordprocessingCommentsPart?.Comments;
        if (cp == null) return [];
        var ranges = CommentRanges();
        return cp.Elements<Comment>().Select(c =>
        {
            var r = ranges.FirstOrDefault(x => x.Id == c.Id?.Value);
            return new CommentInfo(long.TryParse(c.Id?.Value, out var n) ? n : -1, c.Author?.Value ?? "", string.Join("\n", c.Descendants<Paragraph>().Select(p => string.Concat(p.Descendants<Text>().Select(t => t.Text)))),
                r.Id == null ? "" : AnchorText(r.SP, r.SO, r.EP, r.EO));
        }).ToList();
    }

    /// <summary>Elimina il commento che contiene il cursore (o la selezione); false se non ce n'è.</summary>
    public bool DeleteComment()
    {
        var ps = Paragraphs(); var (a, b) = Range;
        var ka = (ps.IndexOf(a.P), a.Off); var kb = (ps.IndexOf(b.P), b.Off);
        var hit = CommentRanges().FirstOrDefault(r => (ps.IndexOf(r.SP), r.SO).CompareTo(kb) <= 0 && (ps.IndexOf(r.EP), r.EO).CompareTo(ka) >= 0);
        if (hit.Id == null) return false;
        Begin();
        foreach (var e in Doc.Body.Descendants().Where(x => (x is CommentRangeStart or CommentRangeEnd or CommentReference) && ((x as CommentRangeStart)?.Id?.Value ?? (x as CommentRangeEnd)?.Id?.Value ?? (x as CommentReference)?.Id?.Value) == hit.Id).ToList())
        {
            if (e is CommentReference && e.Parent is Run r && r.ChildElements.All(x => x is CommentReference or RunProperties)) r.Remove(); else e.Remove();
        }
        Doc.Pkg.MainDocumentPart!.WordprocessingCommentsPart?.Comments?.Elements<Comment>().Where(c => c.Id?.Value == hit.Id).ToList().ForEach(c => c.Remove());
        var all = Paragraphs(); Set(new Pos(all.Contains(Caret.P) ? Caret.P : all[0], 0));
        Changed();
        return true;
    }
}
