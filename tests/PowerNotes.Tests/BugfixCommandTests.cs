using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

/// <summary>Correzioni dell'audit: numero di pagina duplicato, campi persi nel dialogo intestazione/piè, Legal/Letter, intervallo e copie di stampa.</summary>
public class BugfixCommandTests
{
    static (WordDoc d, EditorSession s) NewDoc() => TableCommandTests.NewDoc();
    static int Snap(WordDoc d) => d.Pkg.MainDocumentPart!.FooterParts.Select(f => f.Footer!.OuterXml).DefaultIfEmpty("").Aggregate((a, b) => a + b).GetHashCode();
    static List<string> Fields(WordDoc d) => d.Pkg.MainDocumentPart!.FooterParts.SelectMany(f => f.Footer!.Descendants<FieldCode>()).Select(f => f.Text.Trim()).ToList();

    [Fact]
    public void InsertPageNumber_Repeated_DoesNotDuplicate()
    {
        var (d, s) = NewDoc();
        s.Type("corpo");
        s.SetHeaderFooter(false, "Riservato", Align.Right, PageNumFormat.None);
        s.InsertPageNumber(); s.InsertPageNumber(); s.InsertPageNumber();
        Assert.Equal(["PAGE", "NUMPAGES"], Fields(d));
        var m = s.GetHeaderFooter(false);
        Assert.Equal(new HeaderFooterInfo("Riservato", Align.Right, PageNumFormat.PageOfTotal, false), m);
        Assert.Equal("Riservato Pagina 1 di 1", string.Join(" ", d.Layout().Pages[0].Prims.OfType<PowerNotes.Core.Layout.TextPrim>().Select(t => t.Text).Skip(1)));
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void InsertPageNumber_EmptyFooter_DefaultsToCentered()
    {
        var (d, s) = NewDoc();
        s.Type("x");
        s.InsertPageNumber();
        Assert.Equal(new HeaderFooterInfo("", Align.Center, PageNumFormat.PageOfTotal, false), s.GetHeaderFooter(false));
        Assert.True(s.Undo());
        Assert.Empty(d.Body.Descendants<FooterReference>());
    }

    [Theory]
    [InlineData("", PageNumFormat.PageOfTotal, Align.Center)]
    [InlineData("Doc X", PageNumFormat.PageOfTotal, Align.Right)]
    [InlineData("Pag.", PageNumFormat.Number, Align.Left)]
    [InlineData("Solo testo", PageNumFormat.None, Align.Left)]
    public void HeaderFooterDialog_PrefillThenSave_KeepsFields(string text, PageNumFormat pn, Align al)
    {
        var (d, s) = NewDoc();
        s.Type("x");
        s.SetHeaderFooter(false, text, al, pn);
        var before = Fields(d);
        var m = s.GetHeaderFooter(false);
        Assert.Equal(new HeaderFooterInfo(text, al, pn, false), m);
        s.SetHeaderFooter(false, m.Text, m.Align, m.Pn);          // OK senza modifiche nel dialogo
        Assert.Equal(before, Fields(d));
        s.SetHeaderFooter(false, m.Text, m.Align, m.Pn);
        Assert.Equal(before, Fields(d));
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void ComplexFooter_IsDetected_AndNeverRewritten()
    {
        var (d, s) = NewDoc();
        s.Type("x");
        s.SetHeaderFooter(false, "uno", Align.Left, PageNumFormat.None);
        var ft = d.Pkg.MainDocumentPart!.FooterParts.Single().Footer!;
        ft.Append(new Paragraph(new Run(new Text("seconda riga"))));
        Assert.True(s.GetHeaderFooter(false).Complex);
        int before = Snap(d);
        Assert.Throws<InvalidOperationException>(() => s.InsertPageNumber());
        Assert.Equal(before, Snap(d));
        // campo DATE e testo dopo il numero: complessi
        ft.RemoveAllChildren();
        ft.Append(new Paragraph(new SimpleField { Instruction = "DATE", }, new Run(new Text("fine"))));
        Assert.True(s.GetHeaderFooter(false).Complex);
        ft.RemoveAllChildren();
        ft.Append(new Paragraph(new Run(new Text("a")), new Run(new TabChar()), new Run(new Text("b"))));
        Assert.True(s.GetHeaderFooter(false).Complex);
    }

    [Theory]
    [InlineData(612, 792, "Letter")]
    [InlineData(612, 1008, "Legal")]
    [InlineData(1008, 612, "Legal")]
    [InlineData(792, 612, "Letter")]
    [InlineData(595.3, 841.9, "A4")]
    [InlineData(841.9, 595.3, "A4")]
    [InlineData(419.5, 595.3, "A5")]
    [InlineData(500, 700, "Personalizzato")]
    public void PaperName_UsesBothDimensions(double w, double h, string expected) => Assert.Equal(expected, EditorSession.PaperName(w, h));

    [Fact]
    public void PrintPlan_RangeAndCopies()
    {
        Assert.Equal([0, 1, 2, 3], PrintPlan.Pages(4, 1, 4, 1, true));
        Assert.Equal([1, 2], PrintPlan.Pages(4, 2, 3, 1, true));
        Assert.Equal([1, 2, 1, 2], PrintPlan.Pages(4, 2, 3, 2, true));
        Assert.Equal([1, 1, 2, 2], PrintPlan.Pages(4, 2, 3, 2, false));
        Assert.Equal([2, 3], PrintPlan.Pages(4, 3, 99, 1, true));        // oltre la fine: ridotto
        Assert.Equal([0], PrintPlan.Pages(4, -5, 1, 1, true));
        Assert.Empty(PrintPlan.Pages(4, 3, 2, 1, true));
        Assert.Empty(PrintPlan.Pages(0, 1, 1, 1, true));
        Assert.Equal(999, PrintPlan.Pages(1, 1, 1, 100000, true).Count);
    }

    [Fact]
    public void ReplaceAll_NoMatch_DoesNotDirtyOrUndo()
    {
        var (d, s) = NewDoc();
        s.Type("ciao");
        var tmp = Path.Combine(Path.GetTempPath(), "pn-ra-" + Guid.NewGuid().ToString("N") + ".docx");
        try
        {
            d.Save(tmp);
            Assert.False(d.Dirty);
            Assert.Equal(0, s.ReplaceAll("zebra", "x", false));
            Assert.False(d.Dirty);
        }
        finally { File.Delete(tmp); }
    }

    [Fact]
    public void HeaderFooter_RejectsImageAndBreaks()
    {
        var (d, s) = NewDoc();
        s.Type("corpo");
        s.EnterHeaderFooter(true);
        Assert.Throws<InvalidOperationException>(() => s.InsertPageBreak());
        Assert.Throws<InvalidOperationException>(() => s.InsertSectionBreak(false));
        Assert.Throws<InvalidOperationException>(() => s.InsertImageData([0x89, (byte)'P', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0], "x"));
        Assert.Empty(d.Pkg.MainDocumentPart!.ImageParts);
    }

    [Fact]
    public void Save_Failure_LeavesOriginalUntouchedAndNoTemp()
    {
        var (d, s) = NewDoc();
        s.Type("nuovo");
        var dir = Path.Combine(Path.GetTempPath(), "pn-sv-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(dir);
        var f = Path.Combine(dir, "a.docx");
        try
        {
            File.WriteAllText(f, "originale"); File.SetAttributes(f, FileAttributes.ReadOnly);
            Assert.ThrowsAny<IOException>(() => { try { d.Save(f); } catch (UnauthorizedAccessException e) { throw new IOException(e.Message); } });
            File.SetAttributes(f, FileAttributes.Normal);
            Assert.Equal("originale", File.ReadAllText(f));
            Assert.Single(Directory.GetFiles(dir));
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public void Type_Multiline_KeepsPendingFormat()
    {
        var (d, s) = NewDoc();
        s.ToggleBold();
        s.Type("a\nb\tc");
        Assert.All(d.Body.Descendants<Run>().Where(r => r.Descendants<Text>().Any()), r => Assert.NotNull(r.RunProperties?.Bold));
    }

    [Fact]
    public void Layout_TableWithEmptyRow_DoesNotThrow()
    {
        var (d, s) = NewDoc();
        s.InsertTable(2, 2);
        d.Body.Descendants<TableRow>().First().RemoveAllChildren<TableCell>();
        Assert.NotEmpty(d.Layout().Pages);
    }

    [Fact]
    public void InsertFootnote_ControlChars_AreStripped()
    {
        var (d, s) = NewDoc();
        s.Type("corpo");
        s.InsertFootnote("nota" + (char)1 + " ok");
        var tmp = Path.Combine(Path.GetTempPath(), "pn-fn-" + Guid.NewGuid().ToString("N") + ".docx");
        try { d.Save(tmp); } finally { File.Delete(tmp); }
        Assert.Contains(" nota ok", d.Pkg.MainDocumentPart!.FootnotesPart!.Footnotes!.InnerText);
    }

    [Fact]
    public void SetHyperlink_Rejected_LeavesNoUndoEntry()
    {
        var (d, s) = NewDoc();
        s.Type("abc");
        var run = d.Body.Descendants<Run>().First();
        var ins = new InsertedRun { Author = "x", Id = "1" };
        run.InsertBeforeSelf(ins); run.Remove(); ins.Append(run);
        var tmp = Path.Combine(Path.GetTempPath(), "pn-hl-" + Guid.NewGuid().ToString("N") + ".docx");
        try
        {
            d.Save(tmp);
            using var d2 = WordDoc.Open(tmp);   // documento riaperto: nessuna voce di annullamento
            var s2 = new EditorSession(d2);
            s2.SetCaret(s2.Paragraphs()[0], 0); s2.SetCaret(s2.Paragraphs()[0], 3, true);
            Assert.Throws<InvalidOperationException>(() => s2.SetHyperlink("https://example.com"));
            Assert.False(d2.CanUndo);
        }
        finally { File.Delete(tmp); }
    }

    [Fact]
    public void Layout_TallEmptyRow_DoesNotThrow()
    {
        var (d, s) = NewDoc();
        s.InsertTable(2, 2);
        var row = d.Body.Descendants<TableRow>().First();
        row.RemoveAllChildren<TableCell>();
        row.TableRowProperties = new TableRowProperties(new TableRowHeight { Val = 30000, HeightType = HeightRuleValues.Exact });
        Assert.NotEmpty(d.Layout().Pages);
    }

    [Theory]
    [InlineData(0, 0, 1440, 1)]
    [InlineData(100, 100, 1440, 1)]
    [InlineData(11906, 16838, 1440, 12)]
    [InlineData(2000, 3000, 900, 6)]
    [InlineData(11906, 300, 1440, 1)]
    public void Layout_DegeneratePage_TerminatesWithoutThrowing(uint w, uint h, int margin, int cols)
    {
        var (d, s) = NewDoc();
        s.Type(string.Join(" ", Enumerable.Repeat("parola lunghissima", 40)));
        s.InsertTable(3, 3);
        var sp = d.Body.Elements<SectionProperties>().Last();
        sp.GetFirstChild<PageSize>()!.Width = w; sp.GetFirstChild<PageSize>()!.Height = h;
        var m = sp.GetFirstChild<PageMargin>()!; m.Top = margin; m.Bottom = margin; m.Left = (uint)margin; m.Right = (uint)margin;
        sp.AppendChild(new Columns { ColumnCount = (short)cols, Space = "720" });
        var task = Task.Run(() => d.Layout().Pages.Count);
        Assert.True(task.Wait(TimeSpan.FromSeconds(20)), "layout non termina");
        Assert.True(task.Result >= 1);
    }

    [Fact]
    public void PaperDims_KnownNamesOnly()
    {
        Assert.Equal((612.0, 792.0), EditorSession.PaperDims("Letter"));
        Assert.Equal((595.3, 841.9), EditorSession.PaperDims("A4"));
        Assert.Null(EditorSession.PaperDims("Personalizzato (10 × 20 cm)"));
        Assert.Null(EditorSession.PaperDims(null));
    }

    [Fact]
    public void MoveVertical_BodyNeverEntersFooterOrHeader()
    {
        var (d, s) = NewDoc();
        s.Type("corpo");
        s.SetHeaderFooter(false, "Piè di pagina", Align.Left, PageNumFormat.None);
        s.SetHeaderFooter(true, "Testata", Align.Left, PageNumFormat.None);
        var body = d.Body.Elements<Paragraph>().First();
        s.SetCaret(body, 5);
        s.MoveVertical(1, false);
        Assert.Same(body, s.Caret.P);
        s.MoveVertical(-1, false);
        Assert.Same(body, s.Caret.P);
        s.MoveVertical(1, false, 600);
        Assert.Same(body, s.Caret.P);
    }

    [Fact]
    public void Navigation_AtDocumentEdges_NoThrowAndClamped()
    {
        var (d, s) = NewDoc();   // documento vuoto
        foreach (var ext in new[] { false, true })
        {
            s.MoveHorizontal(-1, ext); s.MoveHorizontal(1, ext); s.MoveHorizontal(-1, ext, true); s.MoveHorizontal(1, ext, true);
            s.MoveVertical(-1, ext); s.MoveVertical(1, ext); s.MoveVertical(1, ext, 500); s.MoveVertical(-1, ext, 500);
            s.MoveLineEdge(false, ext); s.MoveLineEdge(true, ext); s.MoveLineEdge(true, ext, true); s.MoveLineEdge(false, ext, true);
        }
        s.SetCaretAt(0, 1e6, 1e6); s.SetCaretAt(0, -50, -50, true); s.SetCaretAt(99, 0, 0);
        // documento con testo e tabella: clic oltre l'ultima riga, Ctrl+Fine, PagGiù oltre il fondo
        s.Type("uno" + (char)10 + "due");
        s.InsertTable(2, 2);
        var last = s.Paragraphs()[^1];
        s.MoveLineEdge(true, false, true);
        Assert.Same(last, s.Caret.P);
        s.MoveVertical(1, true, 5000);
        Assert.Same(last, s.Caret.P); Assert.Equal(ParaTextLen(last), s.Caret.Off);
        s.MoveLineEdge(false, true, true);
        Assert.Same(s.Paragraphs()[0], s.Caret.P); Assert.Equal(0, s.Caret.Off);
        Assert.True(s.HasSelection);
        s.SetCaretAt(0, 300, 1e5);
        Assert.NotNull(s.Caret.P);
        s.SelectAll(); s.DeleteSelection(); s.Backspace(); s.DeleteForward();
        Assert.NotEmpty(s.Paragraphs());
    }
    static int ParaTextLen(Paragraph p) => PowerNotes.Core.Model.ParaText.Length(p);
}
