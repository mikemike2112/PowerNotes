using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Layout;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

public class PageDecorTests
{
    static WordDoc Reopen(WordDoc d)
    {
        var path = Path.Combine(Path.GetTempPath(), "pn-pd-" + Guid.NewGuid().ToString("N") + ".docx");
        d.Save(path);
        try { return WordDoc.Open(path); } finally { File.Delete(path); }
    }

    [Fact]
    public void PageColor_Drawn_RoundTrips_Undoes_RejectsBadHex()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("ciao");
        Assert.Throws<ArgumentException>(() => s.SetPageColor("rosso"));
        s.SetPageColor("ffee00");
        Assert.Equal("FFEE00", s.PageColor());
        var bg = d.Layout().Pages[0].Prims.OfType<RectPrim>().First();
        Assert.Equal(("FFEE00", 0.0, 0.0), (bg.Fill, bg.X, bg.Y));
        Assert.Equal(595.3, bg.W, 0.1);
        TableCommandTests.AssertValid(d);
        using (var d2 = Reopen(d)) Assert.Equal("FFEE00", new EditorSession(d2).PageColor());
        s.Undo(); Assert.Null(s.PageColor());
        Assert.Empty(d.Layout().Pages[0].Prims.OfType<RectPrim>());
        s.SetPageColor("ffee00"); s.SetPageColor(null);
        Assert.Null(s.PageColor()); TableCommandTests.AssertValid(d);
    }

    [Theory]
    [InlineData(false)] [InlineData(true)]
    public void PageBorders_FourLines_RoundTrip_Remove(bool fromText)
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("ciao");
        s.SetPageBorders("0000ff", 1.5, 20, fromText);
        var lines = d.Layout().Pages[0].Prims.OfType<LinePrim>().Where(l => l.Color == "0000FF").ToList();
        Assert.Equal(4, lines.Count); Assert.All(lines, l => Assert.Equal(1.5, l.Width));
        double minX = lines.Min(l => Math.Min(l.X1, l.X2)), maxX = lines.Max(l => Math.Max(l.X1, l.X2));
        if (fromText) Assert.True(minX > 20 && maxX < 575); else Assert.True(minX < 21 && maxX > 574);
        TableCommandTests.AssertValid(d);
        using (var d2 = Reopen(d)) Assert.Equal("0000FF", new EditorSession(d2).PageBorderColor());
        s.SetPageBorders(null);
        Assert.Empty(d.Layout().Pages[0].Prims.OfType<LinePrim>().Where(l => l.Color == "0000FF"));
        Assert.Null(s.PageBorderColor()); TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void PageBorders_Double_DrawsTwoThinLinesPerSide_AndReadsWordStyles()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("ciao");
        s.SetPageBorders("00AA00", 3, 20, false, true);
        var lines = d.Layout().Pages[0].Prims.OfType<LinePrim>().Where(l => l.Color == "00AA00").ToList();
        Assert.Equal(8, lines.Count); Assert.All(lines, l => Assert.Equal(1.0, l.Width));
        TableCommandTests.AssertValid(d);
        // stile di Word letto dal file (thinThickSmallGap) → doppio
        foreach (var b in d.Body.Descendants<PageBorders>().SelectMany(pb => pb.ChildElements.OfType<BorderType>())) b.Val = BorderValues.ThinThickSmallGap;
        d.Touched();
        Assert.Equal(8, d.Layout().Pages[0].Prims.OfType<LinePrim>().Count(l => l.Color == "00AA00"));
    }

    [Theory, InlineData(true), InlineData(false)]
    public void Watermark_Drawn_Rotated_BehindText_RoundTrips_Removes(bool diagonal)
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("corpo del documento"); s.SetHeaderFooter(true, "Testata", Align.Left, PageNumFormat.None);
        s.SetWatermark("BOZZA", diagonal);
        Assert.Equal("BOZZA", s.WatermarkText());
        var pg = d.Layout().Pages[0];
        var wm = pg.Prims.OfType<TextPrim>().Single(t => t.Text == "BOZZA");
        Assert.Equal(diagonal ? 315.0 : 0.0, wm.Rotation);
        Assert.True(wm.Fmt.Size > 50 && wm.Width > 150, $"dimensione {wm.Fmt.Size}, larghezza {wm.Width}");
        Assert.NotEqual("000000", wm.Fmt.Color);                                                   // grigio chiaro
        Assert.True(pg.Prims.IndexOf(wm) < pg.Prims.OfType<TextPrim>().Where(t => t.Text == "corpo").Select(t => pg.Prims.IndexOf(t)).First(), "la filigrana sta dietro il testo");
        Assert.Contains(pg.Lines, l => l.Segs.Any(x => x.Text.Contains("Testata")));              // l'intestazione resta
        _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout());
        TableCommandTests.AssertValid(d);
        using (var d2 = Reopen(d)) { var s2 = new EditorSession(d2); Assert.Equal("BOZZA", s2.WatermarkText()); Assert.Contains(d2.Layout().Pages[0].Prims.OfType<TextPrim>(), t => t.Text == "BOZZA"); }
        Assert.True(s.Undo()); Assert.Null(s.WatermarkText());
        s.Redo(); s.SetWatermark("");
        Assert.Null(s.WatermarkText()); Assert.DoesNotContain(d.Layout().Pages[0].Prims.OfType<TextPrim>(), t => t.Text == "BOZZA");
        Assert.Contains(d.Layout().Pages[0].Lines, l => l.Segs.Any(x => x.Text.Contains("Testata")));
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void Watermark_CreatesHeader_WhenMissing_AndRejectsTooLong()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("x"); s.SetWatermark("RISERVATO");
        Assert.Contains(d.Layout().Pages[0].Prims.OfType<TextPrim>(), t => t.Text == "RISERVATO");
        Assert.Throws<ArgumentException>(() => s.SetWatermark(new string('a', 61)));
        TableCommandTests.AssertValid(d);
    }

    [Fact]
    public void ImageWatermark_FromWordVml_IsDrawnWashedOutAtCenter_AndSurvivesSave()
    {
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("corpo"); s.SetHeaderFooter(true, "T", Align.Left, PageNumFormat.None);
        var hp = d.Pkg.MainDocumentPart!.HeaderParts.First();
        var png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEgAF/QualzQAAAABJRU5ErkJggg==");
        var ip = hp.AddNewPart<DocumentFormat.OpenXml.Packaging.ImagePart>("image/png"); using (var ms = new MemoryStream(png)) ip.FeedData(ms);
        string rid = hp.GetIdOfPart(ip);
        hp.Header!.Elements<Paragraph>().First().Append(new Run(new Picture($"<w:pict xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><v:shape id=\"WordPictureWatermark1\" type=\"#_x0000_t75\" style=\"position:absolute;margin-left:0;margin-top:0;width:200pt;height:100pt;z-index:-251657216;mso-position-horizontal:center;mso-position-vertical:center\"><v:imagedata r:id=\"{rid}\" o:title=\"logo\" gain=\"19661f\" blacklevel=\"22938f\"/></v:shape></w:pict>")));
        d.Touched();
        var pg = d.Layout().Pages[0];
        var im = pg.Prims.OfType<ImagePrim>().Single();
        Assert.Equal((200.0, 100.0, 0.4), (im.W, im.H, im.Opacity));
        Assert.Equal(pg.Width / 2, im.X + im.W / 2, 3); Assert.True(Math.Abs((pg.MarT + (pg.Height - pg.MarT - pg.MarB) / 2) - (im.Y + im.H / 2)) < 0.01);
        Assert.True(pg.Prims.IndexOf(im) < pg.Prims.IndexOf(pg.Prims.OfType<TextPrim>().First(t => t.Text == "corpo")));
        _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout());
        TableCommandTests.AssertValid(d);
        using var d2 = Reopen(d); Assert.Single(d2.Layout().Pages[0].Prims.OfType<ImagePrim>());
    }
}
