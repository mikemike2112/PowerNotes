using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

/// <summary>Combinazioni delle funzioni più recenti: sezioni con intestazioni/piè diversi, filigrana, colore e bordi di pagina, commenti con risposte, revisioni, taglia/incolla, annulla multiplo.
/// Dopo ogni gruppo di comandi: file valido, riapertura, PDF e layout incrementale identico a quello da zero.</summary>
public class FuzzCombinedTests
{
    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"", At = "w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"";

    [Theory]
    [InlineData(1)] [InlineData(2)] [InlineData(3)] [InlineData(4)] [InlineData(5)] [InlineData(6)]
    public void Combined(int s0) { for (int k = 0; k < 6; k++) Run(s0 * 100 + k); }

    static void Run(int seed)
    {
        var rnd = new Random(seed);
        var (d, s) = TableCommandTests.NewDoc();
        for (int i = 0; i < 40; i++) { s.Type($"Paragrafo {i} di prova con testo che va a capo e riempie la pagina un po' alla volta, riga dopo riga, parola dopo parola."); if (i < 39) s.Enter(); }
        var log = new List<string>();
        for (int i = 0; i < 60; i++)
        {
            var ps = s.Paragraphs(); var p = ps[rnd.Next(ps.Count)];
            s.SetCaret(p, rnd.Next(ParaText.Length(p) + 1));
            if (rnd.Next(3) == 0) s.SetCaret(ps[Math.Min(ps.Count - 1, ps.IndexOf(p) + rnd.Next(4))], rnd.Next(20), true);
            int op = rnd.Next(26); log.Add(op.ToString());
            try
            {
                switch (op)
                {
                    case 0: s.InsertSectionBreak(rnd.Next(2) == 0); break;
                    case 1: s.SetHeaderFooter(true, "Testata " + rnd.Next(5), Align.Center, PageNumFormat.None); break;
                    case 2: s.SetHeaderFooter(false, "", Align.Right, PageNumFormat.PageOfTotal); break;
                    case 3: s.SetWatermark(rnd.Next(4) == 0 ? "" : "BOZZA", rnd.Next(2) == 0); break;
                    case 4: s.SetPageColor(rnd.Next(3) == 0 ? null : "FFF2CC"); break;
                    case 5: s.SetPageBorders(rnd.Next(3) == 0 ? null : "2F5496", 1 + rnd.Next(3), 10 + rnd.Next(20), rnd.Next(2) == 0, rnd.Next(2) == 0); break;
                    case 6: s.InsertComment("c" + rnd.Next(9), "A"); break;
                    case 7: if (s.CommentAtSelection() is { } c1) s.ReplyToComment(c1, "r", "B"); break;
                    case 8: if (s.CommentAtSelection() is { } c2) s.EditComment(c2, "mod"); break;
                    case 9: s.DeleteComment(); break;
                    case 10: { var f = s.CopyFragment(); if (f != null) { s.DeleteSelection(); s.PasteFragment(f, true); } break; }
                    case 11: { var f = s.CopyFragment(); if (f != null) s.PasteFragment(f, true); break; }
                    case 12: s.Undo(); break;
                    case 13: s.Undo(); s.Undo(); s.Undo(); break;
                    case 14: s.Redo(); s.Redo(); break;
                    case 15: { d.Body.PrependChild(new Paragraph($"<w:p {W}><w:r><w:t>r</w:t></w:r><w:ins w:id=\"{900 + i}\" {At}><w:r><w:t>NEW</w:t></w:r></w:ins><w:del w:id=\"{950 + i}\" {At}><w:r><w:delText>OLD</w:delText></w:r></w:del></w:p>")); d.Touched(); break; }
                    case 16: s.AcceptRevisionsAtSelection(); break;
                    case 17: s.RejectAllRevisions(); break;
                    case 18: s.AcceptAllRevisions(); break;
                    case 19: s.GoToRevision(rnd.Next(2) == 0); break;
                    case 20: s.InsertFootnote("n"); break;
                    case 21: s.Type("xy"); break;
                    case 22: s.Enter(); break;
                    case 23: s.InsertPageBreak(); break;
                    case 24: s.Backspace(); break;
                    case 25: s.SetPageSetup(new EditorSession.PageInfo(500 + rnd.Next(100), 700 + rnd.Next(100), false, 50, 50, 50, 50)); break;
                }
            }
            catch (InvalidOperationException e) when (!e.Message.Contains("Sequence")) { }
            catch (Exception e) { throw new Exception($"seed {seed} passo {i} ({string.Join(",", log)}): {e}", e); }
            if (i % 12 == 11) Verify(d, seed, i, log);
        }
        Verify(d, seed, 99, log);
    }

    static void Verify(WordDoc d, int seed, int step, List<string> log)
    {
        string ctx = $"seed {seed} passo {step} ({string.Join(",", log)})";
        var inc = LoadPerfTests.Sig(d.Layout());
        _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout());
        var path = Path.Combine(Path.GetTempPath(), "pn-fzc-" + Guid.NewGuid().ToString("N") + ".docx");
        try
        {
            d.Save(path);
            using var fresh = WordDoc.Open(path);
            Assert.True(inc == LoadPerfTests.Sig(fresh.Layout()), "layout incrementale diverso da quello da zero: " + ctx);
        }
        finally { File.Delete(path); }
        try { TableCommandTests.AssertValid(d); } catch (Xunit.Sdk.XunitException e) { throw new Exception(ctx + ": " + e.Message + " IDS: " + string.Join(";", d.Body.Descendants<DocumentFormat.OpenXml.Wordprocessing.TrackChangeType>().Select(x => x.GetType().Name + ":" + x.Id?.Value + "@" + x.Ancestors<Paragraph>().Select(q => d.Body.Elements<Paragraph>().ToList().IndexOf(q)).FirstOrDefault())), e); }
    }
}
