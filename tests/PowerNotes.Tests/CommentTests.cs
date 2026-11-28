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
    public void CopyPaste_DoesNotDuplicateCommentOrBookmarkIds()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due tre");
        var p = s.Paragraphs()[0];
        s.SetCaret(p, 4); s.SetCaret(p, 7, true); s.AddBookmark("bk"); s.InsertComment("c");
        s.SetCaret(p, 0); s.SetCaret(p, 11, true);
        var f = s.CopyFragment()!; s.SetCaret(p, 11); s.PasteFragment(f, true);
        Assert.Equal("uno due treuno due tre", ParaText.Text(s.Paragraphs()[0]));
        Assert.Single(d.Body.Descendants<CommentRangeStart>()); Assert.Single(d.Body.Descendants<BookmarkStart>());
        TableCommandTests.AssertValid(d);
    }
}
