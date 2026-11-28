using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

public class RevisionTests
{
    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    const string A = "w:id=\"{0}\" w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"";

    static (WordDoc d, EditorSession s) Make(params string[] paras)
    {
        var (d, s) = TableCommandTests.NewDoc();
        var first = d.Body.Elements<Paragraph>().First();
        foreach (var x in paras) first.InsertBeforeSelf(new Paragraph(x.Replace("<w:p>", $"<w:p {W}>")));
        first.Remove(); d.Touched();
        return (d, new EditorSession(d));
    }
    static string Texts(EditorSession s) => string.Join("|", s.Paragraphs().Select(ParaText.Text));

    [Fact]
    public void Accept_And_Reject_InsDel_Text()
    {
        string p = $"<w:p><w:r><w:t>ab</w:t></w:r><w:ins {string.Format(A, 1)}><w:r><w:t>NEW</w:t></w:r></w:ins><w:del {string.Format(A, 2)}><w:r><w:delText>OLD</w:delText></w:r></w:del></w:p>";
        var (d, s) = Make(p);
        Assert.Equal(2, s.RevisionCount());
        Assert.Equal("abNEW", Texts(s));
        s.AcceptAllRevisions();
        Assert.Equal("abNEW", Texts(s)); Assert.Equal(0, s.RevisionCount());
        Assert.DoesNotContain("OLD", d.Body.OuterXml);
        TableCommandTests.AssertValid(d);
        Assert.True(s.Undo()); Assert.Equal(2, s.RevisionCount());
        s.RejectAllRevisions();
        Assert.Equal("abOLD", Texts(s)); Assert.Equal(0, s.RevisionCount());
        Assert.DoesNotContain("delText", d.Body.OuterXml);
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void ParagraphMark_Deleted_Accept_Merges_Reject_Keeps()
    {
        string p1 = $"<w:p><w:pPr><w:rPr><w:del {string.Format(A, 1)}/></w:rPr></w:pPr><w:r><w:t>uno</w:t></w:r></w:p>", p2 = "<w:p><w:r><w:t>due</w:t></w:r></w:p>";
        var (d, s) = Make(p1, p2);
        s.AcceptAllRevisions(); Assert.Equal("unodue", Texts(s)); TableCommandTests.AssertValid(d);
        var (d2, s2) = Make(p1, p2);
        s2.RejectAllRevisions(); Assert.Equal("uno|due", Texts(s2)); TableCommandTests.AssertValid(d2);
    }

    [Fact]
    public void ParagraphMark_Inserted_Reject_Merges()
    {
        string p1 = "<w:p><w:r><w:t>uno</w:t></w:r></w:p>", p2 = $"<w:p><w:pPr><w:rPr><w:ins {string.Format(A, 1)}/></w:rPr></w:pPr><w:ins {string.Format(A, 2)}><w:r><w:t>X</w:t></w:r></w:ins></w:p>", p3 = "<w:p><w:r><w:t>tre</w:t></w:r></w:p>";
        var (d, s) = Make(p1, p2, p3);
        s.RejectAllRevisions(); Assert.Equal("uno|tre", Texts(s)); TableCommandTests.AssertValid(d);
        var (d2, s2) = Make(p1, p2, p3);
        s2.AcceptAllRevisions(); Assert.Equal("uno|X|tre", Texts(s2)); TableCommandTests.AssertValid(d2);
    }

    [Fact]
    public void FormatChange_Reject_Restores_Accept_Keeps()
    {
        string p = $"<w:p><w:r><w:rPr><w:b/><w:rPrChange {string.Format(A, 1)}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>ab</w:t></w:r></w:p>";
        var (d, s) = Make(p);
        s.RejectAllRevisions();
        Assert.Contains("<w:i", d.Body.OuterXml); Assert.DoesNotContain("<w:b", d.Body.OuterXml.Replace("<w:body", "").Replace("<w:br", ""));
        TableCommandTests.AssertValid(d);
        var (d2, s2) = Make(p);
        s2.AcceptAllRevisions();
        Assert.Contains("<w:b", d2.Body.OuterXml); Assert.DoesNotContain("rPrChange", d2.Body.OuterXml);
        TableCommandTests.AssertValid(d2);
    }

    [Fact]
    public void Corpus_TrackChanges_BothWays_Valid()
    {
        var path = Path.Combine(TestPaths.Corpus, "track-changes.docx");
        foreach (bool acc in new[] { true, false })
        {
            using var d = WordDoc.Open(path); var s = new EditorSession(d);
            Assert.True(s.RevisionCount() > 0);
            if (acc) s.AcceptAllRevisions(); else s.RejectAllRevisions();
            Assert.Equal(0, s.RevisionCount());
            TableCommandTests.AssertValid(d);
            Assert.Contains(acc ? "Testo inserito" : "Testo originale", Texts(s));
        }
    }
}

public class StatsTests
{
    [Fact]
    public void Stats_Counts_Body_And_Selection()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due  tre\ncasa");
        var a = s.Stats();
        Assert.Equal(new EditorSession.TextStats(4, 16, 13, 2), a);
        var p = s.Paragraphs()[0]; s.SetCaret(p, 0); s.SetCaret(p, 7, true);
        Assert.Equal(2, s.Stats(true).Words);
        Assert.Equal(4, s.Stats(false).Words);
    }
}

public class RevisionScopeTests
{
    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    const string At = "w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"";
    static (WordDoc d, EditorSession s) Make()
    {
        var (d, s) = TableCommandTests.NewDoc();
        var first = d.Body.Elements<Paragraph>().First();
        first.InsertBeforeSelf(new Paragraph($"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:ins w:id=\"1\" {At}><w:r><w:t>NEW</w:t></w:r></w:ins><w:r><w:t>cd</w:t></w:r><w:del w:id=\"2\" {At}><w:r><w:delText>OLD</w:delText></w:r></w:del><w:r><w:t>ef</w:t></w:r></w:p>"));
        first.Remove(); d.Touched();
        return (d, new EditorSession(d));
    }

    [Fact]
    public void AtCaret_ResolvesOnlyThatRevision()
    {
        var (d, s) = Make(); var p = s.Paragraphs()[0];
        s.SetCaret(p, 4);   // dentro NEW
        Assert.True(s.RejectRevisionsAtSelection());
        Assert.Equal("abcdef", string.Concat(s.Paragraphs().Select(ParaText.Text)).Replace("OLD", ""));
        Assert.Equal(1, s.RevisionCount());   // resta il cancellato
        TableCommandTests.AssertValid(d);
        Assert.True(s.Undo()); Assert.Equal(2, s.RevisionCount());
        s.SetCaret(s.Paragraphs()[0], 0);
        Assert.False(s.AcceptRevisionsAtSelection());   // nessuna revisione sul cursore
    }

    [Fact]
    public void Selection_ResolvesAllInside_Navigation_Works()
    {
        var (d, s) = Make(); var p = s.Paragraphs()[0];
        s.SetCaret(p, 0);
        Assert.True(s.GoToRevision(true)); Assert.Equal("NEW", s.SelectedText());
        Assert.True(s.GoToRevision(true)); Assert.False(s.GoToRevision(true));
        Assert.True(s.GoToRevision(false)); Assert.Equal("NEW", s.SelectedText());
        s.SetCaret(p, 0); s.SetCaret(p, 5, true);
        Assert.True(s.AcceptRevisionsAtSelection());
        Assert.Equal(1, s.RevisionCount());
        TableCommandTests.AssertValid(d);
    }
}

public class StatsExtraTests
{
    [Fact]
    public void Stats_Extra_IncludesFootnotesAndTextBoxes_NotFallbackDuplicate()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due");
        s.InsertFootnote("nota di prova");
        Assert.Equal(2, s.Stats().Words);
        Assert.Equal(2 + 3, s.Stats(false, true).Words);
        var host = s.Paragraphs()[0];
        host.Append(new Run(new TextBoxContent(new Paragraph(new Run(new Text("casella testo"))))));   // 2 parole
        host.Append(new Run(new DocumentFormat.OpenXml.AlternateContent(new DocumentFormat.OpenXml.AlternateContentFallback(new Run(new TextBoxContent(new Paragraph(new Run(new Text("duplicato")))))))));
        Assert.Equal(2 + 3 + 2, s.Stats(false, true).Words);
        Assert.Equal(2, s.Stats().Words);
    }

    [Fact]
    public void GoToRevision_AdjacentRevisions_StepsOneByOne()
    {
        const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"", At = "w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"";
        var (d, s) = TableCommandTests.NewDoc();
        var first = d.Body.Elements<Paragraph>().First();
        first.InsertBeforeSelf(new Paragraph($"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:ins w:id=\"1\" {At}><w:r><w:t>NEW</w:t></w:r></w:ins><w:del w:id=\"2\" {At}><w:r><w:delText>OLD</w:delText></w:r></w:del></w:p>"));
        first.Remove(); d.Touched();
        var p = s.Paragraphs()[0]; s.SetCaret(p, 0);
        Assert.True(s.GoToRevision(true)); Assert.Equal("NEW", s.SelectedText());
        Assert.True(s.GoToRevision(true)); Assert.False(s.HasSelection); Assert.Equal(5, s.Caret.Off);   // cancellazione adiacente
        Assert.False(s.GoToRevision(true));
        Assert.True(s.GoToRevision(false)); Assert.Equal("NEW", s.SelectedText());
    }

}

public class RevisionBoundaryTests
{
    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"", At = "w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"";

    // ab[NEW]{OLD}cd : NEW = 2..5, cancellazione OLD a 5 (senza testo), cd 5..7
    static (WordDoc d, EditorSession s) Make()
    {
        var (d, s) = TableCommandTests.NewDoc();
        var first = d.Body.Elements<Paragraph>().First();
        first.InsertBeforeSelf(new Paragraph($"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:ins w:id=\"1\" {At}><w:r><w:t>NEW</w:t></w:r></w:ins><w:del w:id=\"2\" {At}><w:r><w:delText>OLD</w:delText></w:r></w:del><w:r><w:t>cd</w:t></w:r></w:p>"));
        first.Remove(); d.Touched();
        return (d, s);
    }
    static string Xml(WordDoc d) => d.Body.OuterXml;

    [Fact]
    public void SelectionOnInsertion_DoesNotTouchAdjacentDeletion()
    {
        var (d, s) = Make(); var p = s.Paragraphs()[0];
        s.SetCaret(p, 2); s.SetCaret(p, 5, true);
        Assert.True(s.RejectRevisionsAtSelection());
        Assert.Equal(1, s.RevisionCount()); Assert.Contains("OLD", Xml(d)); Assert.DoesNotContain("NEW", Xml(d));
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void SelectionRightOfDeletion_AndLeftOfInsertion_TouchNothing()
    {
        var (d, s) = Make(); var p = s.Paragraphs()[0];
        s.SetCaret(p, 5); s.SetCaret(p, 7, true);     // "cd": la cancellazione è adiacente a sinistra
        Assert.False(s.AcceptRevisionsAtSelection()); Assert.Equal(2, s.RevisionCount());
        s.SetCaret(p, 0); s.SetCaret(p, 2, true);     // "ab": l'inserimento è adiacente a destra
        Assert.False(s.RejectRevisionsAtSelection()); Assert.Equal(2, s.RevisionCount());
    }

    [Fact]
    public void SelectionAcrossBoth_ResolvesBoth_CaretOnEdgeResolvesOne()
    {
        var (d, s) = Make(); var p = s.Paragraphs()[0];
        s.SetCaret(p, 3); s.SetCaret(p, 6, true);     // dentro NEW fino dopo la cancellazione
        Assert.True(s.AcceptRevisionsAtSelection()); Assert.Equal(0, s.RevisionCount());
        var (d2, s2) = Make(); var p2 = s2.Paragraphs()[0];
        s2.SetCaret(p2, 5);                           // cursore sul bordo: una sola revisione
        Assert.True(s2.AcceptRevisionsAtSelection()); Assert.Equal(1, s2.RevisionCount());
        TableCommandTests.AssertValid(d2);
    }

    [Fact]
    public void Type_SeparateUndo_DoesNotMergeWithTyping()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("ab"); s.Type("1", true); s.Type("2", true);
        Assert.Equal("ab12", ParaText.Text(s.Paragraphs()[0]));
        Assert.True(s.Undo()); Assert.Equal("ab1", ParaText.Text(s.Paragraphs()[0]));
        Assert.True(s.Undo()); Assert.Equal("ab", ParaText.Text(s.Paragraphs()[0]));
    }

    [Fact]
    public void SplitAndCopyOfTrackedText_GiveDistinctRevisionIds()
    {
        const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"", At = "w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"";
        var (d, s) = TableCommandTests.NewDoc();
        var first = d.Body.Elements<Paragraph>().First();
        first.InsertBeforeSelf(new Paragraph($"<w:p {W}><w:ins w:id=\"7\" {At}><w:r><w:t>abcdef</w:t></w:r></w:ins></w:p>")); first.Remove(); d.Touched();
        var p = s.Paragraphs()[0];
        s.SetCaret(p, 3); s.Enter();                                                    // spezza il testo inserito: due w:ins
        var ids = XmlOps.TrackEls(d.Body).Select(XmlOps.TrackId).ToList();
        Assert.Equal(2, ids.Count); Assert.Equal(2, ids.Distinct().Count());
        var ps = s.Paragraphs(); s.SetCaret(ps[0], 0); s.SetCaret(ps[1], 3, true);
        var f = s.CopyFragment()!; s.SetCaret(ps[1], 3); s.PasteFragment(f, true);
        var ids2 = XmlOps.TrackEls(d.Body).Select(XmlOps.TrackId).ToList();
        Assert.Equal(ids2.Count, ids2.Distinct().Count());
        TableCommandTests.AssertValid(d);
    }
}
