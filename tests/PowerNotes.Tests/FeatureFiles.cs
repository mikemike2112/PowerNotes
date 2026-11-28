using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

/// <summary>File con commento, nota, colore e bordi di pagina, revisioni accettate/rifiutate e incolla con note: per Word COM e per la validazione headless.</summary>
static class FeatureFiles
{
    public static void Build(string path, bool accept)
    {
        const string Wn = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        using var d = WordDoc.CreateNew(); var s = new EditorSession(d);
        s.Type("uno due tre quattro"); var par = s.Paragraphs()[0];
        s.SetCaret(par, 3); s.InsertFootnote("nota");
        s.SetCaret(par, 4); s.SetCaret(par, 7, true); s.InsertComment("commento", "Tester");
        s.EditComment(s.Comments()[0].Id, "commento modificato"); s.ReplyToComment(s.Comments()[0].Id, "risposta", "Altro");
        s.SetPageColor("FFF2CC"); s.SetPageBorders("2F5496", 1.5, 24, false);
        s.SetWatermark("BOZZA", true);
        d.Body.PrependChild(new Paragraph($"<w:p {Wn}><w:r><w:t>ab</w:t></w:r><w:ins w:id=\"501\" w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"><w:r><w:t>NEW</w:t></w:r></w:ins><w:del w:id=\"502\" w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"><w:r><w:delText>OLD</w:delText></w:r></w:del></w:p>"));
        if (accept) s.AcceptAllRevisions(); else s.RejectAllRevisions();
        var q = s.Paragraphs()[1]; s.SetCaret(q, 0); s.SetCaret(q, ParaText.Length(q), true);
        var frag = s.CopyFragment()!; s.SetCaret(q, ParaText.Length(q)); s.PasteFragment(frag, true);   // note e commento duplicati con id nuovi
        TableCommandTests.AssertValid(d);
        d.Save(path);
    }
}

public class FeatureFilesTests
{
    [Theory, InlineData(true), InlineData(false)]
    public void Build_ProducesValidFile(bool accept)
    {
        var path = Path.Combine(Path.GetTempPath(), "pn-ff-" + Guid.NewGuid().ToString("N") + ".docx");
        try
        {
            FeatureFiles.Build(path, accept);
            Assert.Empty(PackageIntegrity.Problems(path));
            using var r = WordDoc.Open(path);
            var t = string.Join("|", r.Paragraphs().Select(ParaText.Text));
            Assert.Contains(accept ? "abNEW" : "abOLD", t); Assert.Contains("uno due tre quattrouno due tre quattro", t);
            Assert.Equal(4, new EditorSession(r).Comments().Count);   // commento + risposta, incollati due volte
        }
        finally { File.Delete(path); }
    }
}
