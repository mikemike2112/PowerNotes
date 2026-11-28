using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

public class CommentTests
{
    static WordDoc Reopen(WordDoc d)
    {
        var path = Path.Combine(Path.GetTempPath(), "pn-com-" + Guid.NewGuid().ToString("N") + ".docx");
        d.Save(path);
        try { return WordDoc.Open(path); } finally { File.Delete(path); }
    }

    [Fact]
    public void Insert_OnSelection_RoundTrips_Lists_Deletes_Undoes()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due tre");
        var p = s.Paragraphs()[0]; s.SetCaret(p, 4); s.SetCaret(p, 7, true);
        s.InsertComment("verifica <questo> & quello", "Mario Rossi");
        Assert.Equal("uno due tre", ParaText.Text(s.Paragraphs()[0]));
        var c = Assert.Single(s.Comments());
        Assert.Equal(("Mario Rossi", "verifica <questo> & quello", "due"), (c.Author, c.Text, c.Anchor));
        Assert.Single(d.Body.Descendants<CommentReference>());
        TableCommandTests.AssertValid(d);
        using (var d2 = Reopen(d)) { var s2 = new EditorSession(d2); Assert.Equal("due", Assert.Single(s2.Comments()).Anchor); }
        Assert.True(s.Undo()); Assert.Empty(s.Comments()); Assert.Empty(d.Body.Descendants<CommentRangeStart>());
        Assert.True(s.Redo()); Assert.Single(s.Comments());
        s.SetCaret(s.Paragraphs()[0], 5);
        Assert.True(s.DeleteComment());
        Assert.Empty(s.Comments()); Assert.Empty(d.Body.Descendants<CommentReference>()); Assert.Empty(d.Body.Descendants<CommentRangeEnd>());
        Assert.Equal("uno due tre", ParaText.Text(s.Paragraphs()[0]));
        Assert.False(s.DeleteComment());
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void Insert_NoSelection_AtEnd_AndAcrossParagraphs_AndIds()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno\ndue\ntre");
        var ps = s.Paragraphs();
        s.SetCaret(ps[2], 3); s.InsertComment("fine");                  // zero-length in coda
        s.SetCaret(ps[0], 1); s.SetCaret(ps[1], 2, true); s.InsertComment("due paragrafi", "  ");
        var cs = s.Comments();
        Assert.Equal(2, cs.Count); Assert.Equal(2, cs.Select(x => x.Id).Distinct().Count());
        Assert.All(cs, x => Assert.Equal("Autore", x.Author));
        Assert.Equal("uno|due|tre", string.Join("|", s.Paragraphs().Select(ParaText.Text)));
        TableCommandTests.AssertValid(d);
        Assert.Throws<ArgumentException>(() => s.InsertComment("   "));
        Assert.Equal(2, s.Comments().Count);
    }

    [Fact]
    public void CopyPaste_NewIdsForCommentAndBookmark()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due tre");
        var p = s.Paragraphs()[0];
        s.SetCaret(p, 4); s.SetCaret(p, 7, true); s.AddBookmark("bk"); s.InsertComment("c");
        s.SetCaret(p, 0); s.SetCaret(p, 11, true);
        var f = s.CopyFragment()!; s.SetCaret(p, 11); s.PasteFragment(f, true);
        Assert.Equal("uno due treuno due tre", ParaText.Text(s.Paragraphs()[0]));
        Assert.Equal(2, d.Body.Descendants<CommentRangeStart>().Count()); Assert.Equal(2, d.Body.Descendants<BookmarkStart>().Select(b => b.Name!.Value).Distinct().Count());
        TableCommandTests.AssertValid(d);
    }

    static (WordDoc d, EditorSession s) WithNotes()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due tre quattro");
        var p = s.Paragraphs()[0];
        s.SetCaret(p, 3); s.InsertFootnote("nota uno");
        s.SetCaret(p, 8); s.InsertEndnote("fine uno");
        s.SetCaret(p, 12); s.SetCaret(p, 16, true); s.AddBookmark("bk"); s.InsertComment("commento uno", "Mario");
        return (d, s);
    }
    static string Plain(EditorSession s) => ParaText.Text(s.Paragraphs()[0]);

    [Fact]
    public void CopyPaste_DuplicatesNotesCommentsAndBookmarksWithNewIds()
    {
        var (d, s) = WithNotes();
        var p = s.Paragraphs()[0];
        s.SetCaret(p, 0); s.SetCaret(p, ParaText.Length(p), true);
        var f = s.CopyFragment()!;
        s.SetCaret(p, ParaText.Length(p)); s.PasteFragment(f, true);
        Assert.Equal(2, d.Body.Descendants<FootnoteReference>().Count());
        Assert.Equal(2, d.Body.Descendants<FootnoteReference>().Select(r => r.Id!.Value).Distinct().Count());
        Assert.Equal(2, d.Body.Descendants<EndnoteReference>().Count());
        Assert.Equal(2, s.Comments().Count); Assert.All(s.Comments(), c => Assert.Equal("commento uno", c.Text));
        Assert.Equal(2, d.Body.Descendants<BookmarkStart>().Select(b => b.Name!.Value).Distinct().Count());
        var fns = d.Pkg.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>().Where(x => x.Type == null).ToList();
        Assert.Equal(2, fns.Count); Assert.All(fns, x => Assert.Contains("nota uno", x.InnerText));
        TableCommandTests.AssertValid(d);
        Assert.True(s.Undo());
        Assert.Single(d.Body.Descendants<FootnoteReference>()); Assert.Single(s.Comments());
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void CutPaste_MovesNotesAndComments_NothingLost_NoOrphans()
    {
        var (d, s) = WithNotes();
        var p = s.Paragraphs()[0];
        s.SetCaret(p, 0); s.SetCaret(p, ParaText.Length(p), true);
        var f = s.CopyFragment()!; s.DeleteSelection();
        var fns0 = d.Pkg.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>().Where(x => x.Type == null).ToList();
        Assert.Empty(fns0); Assert.Empty(s.Comments());
        s.PasteFragment(f, true);
        Assert.Equal("uno due tre quattro", Plain(s));
        Assert.Single(d.Body.Descendants<FootnoteReference>()); Assert.Single(d.Body.Descendants<EndnoteReference>());
        var c = Assert.Single(s.Comments()); Assert.Equal(("Mario", "commento uno"), (c.Author, c.Text));
        Assert.Single(d.Body.Descendants<BookmarkStart>());
        Assert.Single(d.Pkg.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>().Where(x => x.Type == null));
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void Paste_IntoOtherDocument_CreatesNoteParts_AndKeepsBookmarkNameConflictFree()
    {
        var (d, s) = WithNotes();
        var p = s.Paragraphs()[0];
        s.SetCaret(p, 0); s.SetCaret(p, ParaText.Length(p), true);
        var f = s.CopyFragment()!;
        var (d2, s2) = TableCommandTests.NewDoc();
        s2.Type("x"); var p2 = s2.Paragraphs()[0]; s2.SetCaret(p2, 0); s2.SetCaret(p2, 1, true); s2.AddBookmark("bk");
        s2.SetCaret(p2, 1); s2.PasteFragment(f, false);
        Assert.Equal("xuno due tre quattro", ParaText.Text(s2.Paragraphs()[0]));
        Assert.Equal(new[] { "bk", "bk_2" }, d2.Body.Descendants<BookmarkStart>().Select(b => b.Name!.Value!).OrderBy(x => x).ToArray());
        Assert.Single(d2.Body.Descendants<FootnoteReference>()); Assert.Single(s2.Comments());
        TableCommandTests.AssertValid(d2);
        using var d3 = d2; // riapertura
        var path = Path.Combine(Path.GetTempPath(), "pn-pst-" + Guid.NewGuid().ToString("N") + ".docx");
        try { d2.Save(path); using var r = WordDoc.Open(path); Assert.Single(new EditorSession(r).Comments()); } finally { File.Delete(path); }
    }

    [Fact]
    public void Backspace_BeforeNoteKeepsNote_PartialCopyTakesOnlySelectedNotes()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due tre");
        var p = s.Paragraphs()[0];
        s.SetCaret(p, 3); s.InsertFootnote("a");      // uno¹ due tre
        s.SetCaret(p, 11); s.InsertFootnote("b");     // ... tre²
        s.SetCaret(p, 3); s.Backspace();
        Assert.Equal(2, d.Body.Descendants<FootnoteReference>().Count());
        s.SetCaret(p, 0); s.SetCaret(p, 1, true);     // "u": nessun richiamo
        Assert.DoesNotContain("footnoteReference", s.CopyFragment()!);
        s.SetCaret(p, 3); s.SetCaret(p, 9, true);     // senza i richiami (uno a 2, l'altro a 10)
        Assert.DoesNotContain("<w:footnote ", s.CopyFragment()!.Replace("<w:footnoteReference", ""));
        s.SetCaret(p, 1); s.SetCaret(p, 10, true);    // include entrambi
        Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(s.CopyFragment()!, "<w:footnote ").Count);
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void CommentedText_IsShadedInLayout_AndPlainAfterDelete()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due tre\nquattro");
        var ps = s.Paragraphs();
        s.SetCaret(ps[0], 4); s.SetCaret(ps[1], 3, true); s.InsertComment("x");   // da "due" a "qua" (due paragrafi)
        var rects = d.Layout().Pages[0].Prims.OfType<PowerNotes.Core.Layout.RectPrim>().Where(r => r.Fill == "FFE9A8").ToList();
        Assert.True(rects.Count >= 3, $"riquadri: {rects.Count}");   // due, tre, qua
        Assert.All(rects, r => Assert.True(r.W > 1 && r.H > 5));
        s.SetCaret(s.Paragraphs()[1], 1); Assert.True(s.DeleteComment());
        Assert.DoesNotContain(d.Layout().Pages[0].Prims.OfType<PowerNotes.Core.Layout.RectPrim>(), r => r.Fill == "FFE9A8");
    }

    [Fact]
    public void Backspace_Delete_BookmarkVanishesOnlyWhenItsTextIsGone()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("abcdef"); var p = s.Paragraphs()[0];
        s.SetCaret(p, 2); s.SetCaret(p, 4, true); s.AddBookmark("bk");           // ab[cd]ef
        s.SetCaret(p, 4); s.Backspace();                                           // resta "c"
        Assert.Single(d.Body.Descendants<BookmarkStart>());
        s.Backspace();                                                             // tolto anche "c": il segnalibro sparisce
        Assert.Empty(d.Body.Descendants<BookmarkStart>()); Assert.Empty(d.Body.Descendants<BookmarkEnd>());
        Assert.Equal("abef", ParaText.Text(s.Paragraphs()[0]));
        s.SetCaret(p, 1); s.AddBookmark("vuoto");                                  // segnalibro vuoto: non lo tocca una cancellazione altrove
        s.SetCaret(p, 3); s.Backspace();
        Assert.Single(d.Body.Descendants<BookmarkStart>());
        s.SetCaret(p, 1); s.SetCaret(p, 3, true); s.AddBookmark("due");            // a[be]f ... cancellazione in avanti
        s.SetCaret(p, 1); s.DeleteForward(); s.DeleteForward();
        Assert.DoesNotContain(d.Body.Descendants<BookmarkStart>(), b => b.Name!.Value == "due");
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void Edit_Reply_Delete_RoundTrip_AndUndo()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due tre"); var p = s.Paragraphs()[0];
        s.SetCaret(p, 4); s.SetCaret(p, 7, true); s.InsertComment("primo", "Mario");
        long id = s.Comments()[0].Id;
        s.EditComment(id, "primo (modificato)");
        Assert.Equal("primo (modificato)", s.Comments()[0].Text); Assert.Equal("Mario", s.Comments()[0].Author);
        Assert.Throws<ArgumentException>(() => s.EditComment(id, "  "));
        Assert.Throws<InvalidOperationException>(() => s.EditComment(999, "x"));
        s.ReplyToComment(id, "risposta", "Luisa");
        var rid = s.Comments().Single(c => c.ParentId != null).Id;
        s.ReplyToComment(rid, "risposta alla risposta", "Mario");   // piatta sotto la radice
        var cs = s.Comments();
        Assert.Equal(3, cs.Count); Assert.Equal(2, cs.Count(c => c.ParentId == id)); Assert.All(cs.Where(c => c.ParentId != null), c => Assert.Equal("due", c.Anchor));
        var ex = d.Pkg.MainDocumentPart!.WordprocessingCommentsExPart!.CommentsEx!.Elements<DocumentFormat.OpenXml.Office2013.Word.CommentEx>().ToList();
        Assert.Equal(3, ex.Count); Assert.Equal(2, ex.Count(x => x.ParaIdParent?.Value != null));
        Assert.Equal(3, d.Pkg.MainDocumentPart.WordprocessingCommentsPart!.Comments!.Descendants<Paragraph>().Select(x => x.ParagraphId!.Value).Distinct().Count());
        TableCommandTests.AssertValid(d);
        using (var d2 = Reopen(d)) { var c2 = new EditorSession(d2).Comments(); Assert.Equal(3, c2.Count); Assert.Equal(2, c2.Count(c => c.ParentId == id)); }
        Assert.True(s.Undo()); Assert.Equal(2, s.Comments().Count);
        Assert.True(s.Redo()); Assert.Equal(3, s.Comments().Count);
        s.SetCaret(s.Paragraphs()[0], 5);
        Assert.True(s.DeleteComment());                      // radice: porta via anche le risposte
        Assert.Empty(s.Comments());
        Assert.Empty(d.Pkg.MainDocumentPart.WordprocessingCommentsExPart!.CommentsEx!.Elements<DocumentFormat.OpenXml.Office2013.Word.CommentEx>());
        Assert.Empty(d.Body.Descendants<CommentReference>()); Assert.Empty(d.Body.Descendants<CommentRangeStart>());
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void CopyPaste_CommentWithReply_GivesIndependentCommentsWithNewParaIds()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due"); var p = s.Paragraphs()[0];
        s.SetCaret(p, 0); s.SetCaret(p, 3, true); s.InsertComment("c", "A"); s.ReplyToComment(s.Comments()[0].Id, "r", "B");
        s.SetCaret(p, 0); s.SetCaret(p, 7, true); var f = s.CopyFragment()!; s.SetCaret(p, 7); s.PasteFragment(f, true);
        Assert.Equal(4, s.Comments().Count);
        var pids = d.Pkg.MainDocumentPart!.WordprocessingCommentsPart!.Comments!.Descendants<Paragraph>().Select(x => x.ParagraphId?.Value).ToList();
        Assert.Equal(pids.Count, pids.Distinct().Count());
        TableCommandTests.AssertValid(d);
    }

    static void AssertBookmarksPaired(WordDoc d)
    {
        var st = d.Body.Descendants<BookmarkStart>().Select(b => b.Id!.Value).ToList(); var en = d.Body.Descendants<BookmarkEnd>().Select(b => b.Id!.Value).ToList();
        Assert.Equal(st.OrderBy(x => x), en.OrderBy(x => x)); Assert.Equal(st.Count, st.Distinct().Count());
        Assert.Equal(st.Count, d.Body.Descendants<BookmarkStart>().Select(b => b.Name!.Value).Distinct().Count());
    }

    static (WordDoc d, EditorSession s) Spanning()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("alfa\nbeta\ngamma");
        var ps = s.Paragraphs();
        s.SetCaret(ps[0], 2); s.SetCaret(ps[1], 2, true); s.AddBookmark("bk");   // al[fa|be]ta
        return (d, s);
    }

    [Fact]
    public void Bookmark_AcrossParagraphs_SurvivesMerge_AndPartialDeletes()
    {
        var (d, s) = Spanning(); var ps = s.Paragraphs();
        s.SetCaret(ps[1], 0); s.Backspace();                                      // unisce alfa+beta
        Assert.Equal("alfabeta|gamma", string.Join("|", s.Paragraphs().Select(ParaText.Text)));
        Assert.Single(d.Body.Descendants<BookmarkStart>()); AssertBookmarksPaired(d); TableCommandTests.AssertValid(d);
        var (d2, s2) = Spanning(); var q = s2.Paragraphs();
        s2.SetCaret(q[0], 1); s2.SetCaret(q[1], 1, true); s2.DeleteSelection();   // taglia dentro il segnalibro: resta pari
        AssertBookmarksPaired(d2); Assert.Single(d2.Body.Descendants<BookmarkStart>()); TableCommandTests.AssertValid(d2);
        var (d3, s3) = Spanning(); var r = s3.Paragraphs();
        s3.SetCaret(r[0], 0); s3.SetCaret(r[2], 2, true); s3.DeleteSelection();   // tutto il segnalibro è nella selezione: sparisce
        Assert.Empty(d3.Body.Descendants<BookmarkStart>()); AssertBookmarksPaired(d3); TableCommandTests.AssertValid(d3);
    }

    [Fact]
    public void Bookmark_AcrossParagraphs_CopyCutPartial_NeverLeavesOrphans()
    {
        var (d, s) = Spanning(); var ps = s.Paragraphs();
        s.SetCaret(ps[0], 0); s.SetCaret(ps[1], 1, true);                         // la fine del segnalibro è fuori dalla copia
        var partial = s.CopyFragment()!;
        s.SetCaret(s.Paragraphs()[2], 5); s.PasteFragment(partial, true);
        AssertBookmarksPaired(d); Assert.Equal(2, d.Body.Descendants<BookmarkStart>().Count());   // gli estremi cadono nel frammento ritagliato: copia con nome nuovo TableCommandTests.AssertValid(d);
        s.SetCaret(s.Paragraphs()[0], 0); s.SetCaret(s.Paragraphs()[1], 4, true);  // tutto il segnalibro
        var full = s.CopyFragment()!; s.SetCaret(s.Paragraphs()[^1], ParaText.Length(s.Paragraphs()[^1])); s.PasteFragment(full, true);
        AssertBookmarksPaired(d); Assert.Equal(3, d.Body.Descendants<BookmarkStart>().Count()); TableCommandTests.AssertValid(d);
        // taglia parziale (solo l'inizio) e incolla altrove
        var (d2, s2) = Spanning(); var q = s2.Paragraphs();
        s2.SetCaret(q[0], 0); s2.SetCaret(q[0], 4, true);
        var piece = s2.CopyFragment()!; s2.DeleteSelection();
        s2.SetCaret(s2.Paragraphs()[2], 0); s2.PasteFragment(piece, true);
        AssertBookmarksPaired(d2); TableCommandTests.AssertValid(d2);
    }
}
