using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2013.Word;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Model;

namespace PowerNotes.Core.Edit;

/// <summary>Commenti: inserimento sulla selezione (comments.xml + commentRangeStart/End + commentReference), modifica, risposte (commentsExtended), elenco, eliminazione.</summary>
public sealed partial class EditorSession
{
    public sealed record CommentInfo(long Id, string Author, string Text, string Anchor, long? ParentId = null);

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

    static string CleanText(string? text)
    {
        var t = XmlOps.Clean(text ?? "").Trim();
        if (t.Length == 0) throw new ArgumentException("Il commento è vuoto.");
        return t;
    }

    static string CleanAuthor(string? author)
    {
        var a = XmlOps.Clean(author ?? "").Trim();
        if (a.Length == 0) a = "Autore";
        return a.Length > 100 ? a[..100] : a;
    }

    WordprocessingCommentsPart EnsureCommentsPart()
    {
        var main = Doc.Pkg.MainDocumentPart!;
        var cp = main.WordprocessingCommentsPart ?? main.AddNewPart<WordprocessingCommentsPart>();
        cp.Comments ??= new Comments();
        return cp;
    }

    long NextCommentId(Comments cs) => Math.Max(cs.Elements<Comment>().Select(c => long.TryParse(c.Id?.Value, out var n) ? n : 0).DefaultIfEmpty(-1).Max(),
        Doc.Body.Descendants<CommentReference>().Select(x => long.TryParse(x.Id?.Value, out var n) ? n : 0).DefaultIfEmpty(-1).Max()) + 1;

    static Comment BuildComment(long id, string text, string author)
    {
        string initials = string.Concat(author.Split(' ', StringSplitOptions.RemoveEmptyEntries).Take(3).Select(w => char.ToUpperInvariant(w[0])));
        return new Comment(new Paragraph(new Run(new AnnotationReferenceMark()), new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve })))
        { Id = id.ToString(), Author = author, Initials = initials, Date = DateTime.UtcNow };
    }

    /// <summary>ponytail: commento di solo testo (un paragrafo), evidenziato sul foglio ma senza palloncini a margine.</summary>
    public void InsertComment(string text, string? author = null)
    {
        text = CleanText(text);
        if (EditingHF || Caret.P.Ancestors<Body>().Count() == 0 || Caret.P.Ancestors<Footnote>().Any() || Caret.P.Ancestors<Endnote>().Any()) throw new InvalidOperationException("I commenti si inseriscono solo nel corpo del documento.");
        author = CleanAuthor(author);
        var cp = EnsureCommentsPart();
        Begin();   // dopo la creazione della parte: l'istantanea di annullamento la contiene già (vuota)
        long id = NextCommentId(cp.Comments!);
        cp.Comments!.Append(BuildComment(id, text, author));
        var (a, b) = Range;
        var start = new CommentRangeStart { Id = id.ToString() }; var end = new CommentRangeEnd { Id = id.ToString() };
        var rr = new Run(new CommentReference { Id = id.ToString() });
        if (a.P == b.P && a.Off == b.Off) PlaceNodes(a.P, a.Off, start, end, rr);
        else { PlaceNodes(b.P, b.Off, end, rr); PlaceNodes(a.P, a.Off, start); }
        Set(new Pos(Caret.P, Math.Min(Caret.Off, ParaText.Length(Caret.P))));
        Changed();
    }

    // ---------- commentsExtended (risposte) ----------
    string NewParaId()
    {
        var used = Doc.Pkg.MainDocumentPart!.WordprocessingCommentsPart?.Comments?.Descendants<Paragraph>().Select(p => p.ParagraphId?.Value).ToHashSet() ?? [];
        var rnd = new Random();
        while (true) { var id = rnd.Next(0x10000000, 0x7FFFFFFF).ToString("X8"); if (!used.Contains(id)) return id; }
    }

    static Paragraph LastPara(Comment c) => c.Descendants<Paragraph>().Last();

    string EnsureParaId(Comment c)
    {
        var p = LastPara(c);
        if (p.ParagraphId?.Value is not { Length: > 0 } id) { id = NewParaId(); p.ParagraphId = id; }
        return id;
    }

    CommentsEx? CommentsExRoot(bool create)
    {
        var main = Doc.Pkg.MainDocumentPart!;
        var part = main.WordprocessingCommentsExPart ?? (create ? main.AddNewPart<WordprocessingCommentsExPart>() : null);
        if (part == null) return null;
        return part.CommentsEx ??= new CommentsEx();
    }

    /// <summary>paraId del commento → paraId del genitore (da commentsExtended).</summary>
    Dictionary<string, string> ReplyMap() =>
        CommentsExRoot(false)?.Elements<CommentEx>().Where(x => x.ParaId?.Value != null && x.ParaIdParent?.Value != null).ToDictionary(x => x.ParaId!.Value!, x => x.ParaIdParent!.Value!) ?? [];

    Comment? ParentOf(Comment c, Comments all)
    {
        var map = ReplyMap();
        var pid = LastPara(c).ParagraphId?.Value;
        if (pid == null || !map.TryGetValue(pid, out var par)) return null;
        return all.Elements<Comment>().FirstOrDefault(x => LastPara(x).ParagraphId?.Value == par);
    }

    /// <summary>Risposta a un commento (anche a una risposta: Word le tiene piatte sotto il commento radice). Compatibile con Word 2013+ (paraIdParent).</summary>
    public void ReplyToComment(long parentId, string text, string? author = null)
    {
        text = CleanText(text); author = CleanAuthor(author);
        var cs = Doc.Pkg.MainDocumentPart!.WordprocessingCommentsPart?.Comments ?? throw new InvalidOperationException("Commento non trovato.");
        var parent = cs.Elements<Comment>().FirstOrDefault(c => c.Id?.Value == parentId.ToString()) ?? throw new InvalidOperationException("Commento non trovato.");
        while (ParentOf(parent, cs) is { } up) parent = up;   // radice
        string pidStr = parent.Id!.Value!;
        var ps = Doc.Body.Descendants<CommentRangeStart>().FirstOrDefault(x => x.Id?.Value == pidStr);
        var pe = Doc.Body.Descendants<CommentRangeEnd>().FirstOrDefault(x => x.Id?.Value == pidStr);
        var pr = Doc.Body.Descendants<CommentReference>().FirstOrDefault(x => x.Id?.Value == pidStr)?.Parent as Run;
        if (ps == null || pe == null || pr == null) throw new InvalidOperationException("Il commento non è ancorato al testo.");
        var ex = CommentsExRoot(true)!;
        Begin();
        long id = NextCommentId(cs);
        var reply = BuildComment(id, text, author); cs.Append(reply);
        string ppid = EnsureParaId(parent), rpid = EnsureParaId(reply);
        if (!ex.Elements<CommentEx>().Any(x => x.ParaId?.Value == ppid)) ex.Append(new CommentEx { ParaId = ppid, Done = false });
        ex.Append(new CommentEx { ParaId = rpid, ParaIdParent = ppid, Done = false });
        ps.InsertAfterSelf(new CommentRangeStart { Id = id.ToString() });
        pe.InsertAfterSelf(new CommentRangeEnd { Id = id.ToString() });
        pr.InsertAfterSelf(new Run(new CommentReference { Id = id.ToString() }));
        Changed();
    }

    /// <summary>Sostituisce il testo di un commento (un solo paragrafo; autore e data restano).</summary>
    public void EditComment(long id, string text)
    {
        text = CleanText(text);
        var c = Doc.Pkg.MainDocumentPart!.WordprocessingCommentsPart?.Comments?.Elements<Comment>().FirstOrDefault(x => x.Id?.Value == id.ToString()) ?? throw new InvalidOperationException("Commento non trovato.");
        Begin();
        var paras = c.Elements<Paragraph>().ToList();
        var first = paras[0];
        foreach (var r in first.Elements<Run>().Where(r => r.GetFirstChild<AnnotationReferenceMark>() == null).ToList()) r.Remove();
        foreach (var x in first.ChildElements.Where(e => e is not (ParagraphProperties or Run)).ToList()) x.Remove();   // collegamenti, segni di revisione ecc.
        first.Append(new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
        // paraId: resta quello dell'ultimo paragrafo, che era il riferimento di commentsExtended
        if (paras.Count > 1) { var keep = LastPara(c).ParagraphId?.Value; foreach (var p in paras.Skip(1).ToList()) p.Remove(); if (keep != null) first.ParagraphId = keep; }
        Changed();
    }

    // ---------- posizione e elenco ----------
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
            var par = ParentOf(c, cp);
            return new CommentInfo(long.TryParse(c.Id?.Value, out var n) ? n : -1, c.Author?.Value ?? "", string.Join("\n", c.Descendants<Paragraph>().Select(p => string.Concat(p.Descendants<Text>().Select(t => t.Text)))),
                r.Id == null ? "" : AnchorText(r.SP, r.SO, r.EP, r.EO), par != null && long.TryParse(par.Id?.Value, out var pn) ? pn : null);
        }).ToList();
    }

    /// <summary>Id del primo commento sul cursore o nella selezione; null se non ce n'è.</summary>
    public long? CommentAtSelection()
    {
        var ps = Paragraphs(); var (a, b) = Range;
        var ka = (ps.IndexOf(a.P), a.Off); var kb = (ps.IndexOf(b.P), b.Off);
        var hit = CommentRanges().FirstOrDefault(r => (ps.IndexOf(r.SP), r.SO).CompareTo(kb) <= 0 && (ps.IndexOf(r.EP), r.EO).CompareTo(ka) >= 0);
        return hit.Id != null && long.TryParse(hit.Id, out var n) ? n : null;
    }

    /// <summary>Elimina il commento sul cursore (o nella selezione) con le sue risposte; false se non ce n'è.</summary>
    public bool DeleteComment()
    {
        if (CommentAtSelection() is not { } hid) return false;
        var cs = Doc.Pkg.MainDocumentPart!.WordprocessingCommentsPart?.Comments;
        var hitC = cs?.Elements<Comment>().FirstOrDefault(c => c.Id?.Value == hid.ToString());
        Begin();
        var ids = new HashSet<string> { hid.ToString() };
        if (cs != null && hitC != null) foreach (var c in cs.Elements<Comment>()) if (ParentOf(c, cs) == hitC) ids.Add(c.Id!.Value!);   // le risposte
        foreach (var e in Doc.Body.Descendants().Where(x => x is CommentRangeStart or CommentRangeEnd or CommentReference).ToList())
        {
            var eid = (e as CommentRangeStart)?.Id?.Value ?? (e as CommentRangeEnd)?.Id?.Value ?? (e as CommentReference)?.Id?.Value;
            if (eid == null || !ids.Contains(eid)) continue;
            if (e is CommentReference && e.Parent is Run r && r.ChildElements.All(x => x is CommentReference or RunProperties)) r.Remove(); else e.Remove();
        }
        var gone = cs?.Elements<Comment>().Where(c => ids.Contains(c.Id?.Value ?? "")).ToList() ?? [];
        var goneP = gone.Select(c => LastPara(c).ParagraphId?.Value).Where(x => x != null).ToHashSet();
        foreach (var c in gone) c.Remove();
        if (CommentsExRoot(false) is { } ex) foreach (var x in ex.Elements<CommentEx>().Where(x => goneP.Contains(x.ParaId?.Value) || goneP.Contains(x.ParaIdParent?.Value)).ToList()) x.Remove();
        var all = Paragraphs(); Set(new Pos(all.Contains(Caret.P) ? Caret.P : all[0], 0));
        Changed();
        return true;
    }
}
