using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

/// <summary>File aperti ma insoliti: nessun crash in apertura, layout, modifica, salvataggio.</summary>
public class OddPackageTests
{
    static string Tmp() => Path.Combine(Path.GetTempPath(), "pn-odd-" + Guid.NewGuid().ToString("N") + ".docx");

    [Theory]
    [InlineData(0)] [InlineData(1)] [InlineData(2)]
    public void NotADocx_ThrowsDocumentLoadException(int kind)
    {
        var p = Tmp();
        try
        {
            if (kind == 0) File.WriteAllBytes(p, []);
            else if (kind == 1) File.WriteAllText(p, "ciao");
            else { using var z = ZipFile.Open(p, ZipArchiveMode.Create); z.CreateEntry("x.txt"); }
            Assert.Throws<DocumentLoadException>(() => WordDoc.Open(p));
        }
        finally { File.Delete(p); }
    }

    [Theory]
    [InlineData("<w:body/>")]
    [InlineData("<w:body><w:p/></w:body>")]
    [InlineData("<w:body><w:sectPr/></w:body>")]
    [InlineData("<w:body><w:tbl/><w:sectPr/></w:body>")]
    [InlineData("<w:body><w:tbl><w:tr/></w:tbl><w:p/></w:body>")]
    [InlineData("<w:body><w:p><w:r><w:t>x</w:t></w:r></w:p><w:sectPr><w:pgSz/><w:pgMar/></w:sectPr></w:body>")]
    [InlineData("<w:body><w:p><w:pPr><w:pStyle w:val=\"Inesistente\"/><w:numPr><w:numId w:val=\"77\"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p></w:body>")]
    public void OddBody_LayoutEditSave_DoNotThrow(string body)
    {
        var p = Tmp();
        try
        {
            using (var d0 = WordDoc.CreateNew())
            {
                d0.Pkg.MainDocumentPart!.Document!.Body!.RemoveAllChildren();
                var doc = d0.Pkg.MainDocumentPart.Document;
                var tmp = new Document($"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{body}</w:document>");
                foreach (var c in tmp.Body!.ChildElements.ToList()) d0.Body.AppendChild(c.CloneNode(true));
                d0.Save(p);
            }
            using var d = WordDoc.Open(p);
            _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout());
            var s = new EditorSession(d);
            var ps = s.Paragraphs();
            if (ps.Count > 0) { s.SetCaret(ps[0], 0); s.Type("ab"); s.Enter(); s.Backspace(); s.SelectAll(); s.ToggleBold(); s.Undo(); }
            else s.Type("ab");   // corpo senza paragrafi
            _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout());
            d.Save(p);
            using var d2 = WordDoc.Open(p);
            _ = d2.Layout();
        }
        finally { File.Delete(p); }
    }
}
