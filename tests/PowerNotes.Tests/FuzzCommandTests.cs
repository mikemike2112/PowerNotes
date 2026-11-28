using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

/// <summary>Sequenze casuali (seme fisso) di comandi: nessuna eccezione, il documento resta valido e si riapre.</summary>
public class FuzzCommandTests
{
    [Theory]
    [InlineData(1)] [InlineData(2)] [InlineData(3)] [InlineData(4)] [InlineData(5)] [InlineData(6)]
    public void RandomCommands_KeepDocumentValid(int s0) { for (int k = 0; k < 10; k++) Run(s0 * 100 + k); }

    static void Run(int seed)
    {
        var rnd = new Random(seed);
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno due tre\nquattro cinque\nsei");
        var log = new List<string>();
        for (int i = 0; i < 60; i++)
        {
            var ps = s.Paragraphs();
            var p = ps[rnd.Next(ps.Count)];
            int len = ParaText.Length(p);
            s.SetCaret(p, rnd.Next(len + 1));
            if (rnd.Next(3) == 0) s.SetCaret(ps[rnd.Next(ps.Count)], rnd.Next(5), true);
            int op = rnd.Next(45);
            log.Add(op.ToString());
            try
            {
                switch (op)
                {
                    case 0: s.Type("xy"); break;
                    case 1: s.Backspace(); break;
                    case 2: s.DeleteForward(); break;
                    case 3: s.Enter(); break;
                    case 4: s.ToggleBold(); break;
                    case 5: s.ToggleList("bullet"); break;
                    case 6: s.ToggleList("decimal"); break;
                    case 7: s.SetStyle("Heading1"); break;
                    case 8: if (!s.InTable) s.InsertTable(2, 2); break;
                    case 9: s.AddRowBelow(); break;
                    case 10: s.AddColumnRight(); break;
                    case 11: s.MergeCells(); break;
                    case 12: s.DeleteRow(); break;
                    case 13: s.InsertPageBreak(); break;
                    case 14: s.SetAlignment(Align.Center); break;
                    case 15: { var f = s.CopyFragment(); if (f != null) s.PasteFragment(f, true); break; }
                    case 16: s.Undo(); break;
                    case 17: s.ChangeIndent(36); break;
                    case 18: s.InsertComment("nota", "Mario Rossi"); break;
                    case 19: s.DeleteComment(); break;
                    case 20: s.InsertComment("altra"); s.Undo(); break;
                    case 21: s.InsertFootnote("nota"); break;
                    case 22: s.InsertEndnote("fine"); break;
                    case 23: { var f = s.CopyFragment(); if (f != null) { s.DeleteSelection(); s.PasteFragment(f, true); } break; }
                    case 24: s.AddBookmark("b" + rnd.Next(3)); break;
                    case 25: s.RejectAllRevisions(); s.AcceptRevisionsAtSelection(); break;
                    case 26: s.SetHyperlink("example.com/x" + rnd.Next(9)); break;
                    case 27: s.RemoveHyperlink(); break;
                    case 28: s.InsertSectionBreak(rnd.Next(2) == 0); break;
                    case 29: s.ReplaceAll("u", "UU", false); break;
                    case 30: s.SetColumns(1 + rnd.Next(3)); break;
                    case 31: s.SetParaShading("FFFF00"); break;
                    case 32: s.SetPageColor("DDEEFF"); s.SetPageBorders("000000"); break;
                    case 33: s.Redo(); break;
                    case 34: { var q = s.Paragraphs(); s.SelectAll(); s.ToggleItalic(); s.SetCaret(q[0], 0); break; }
                    case 35: s.InsertShape("rect", 50, 30, "FF0000", null); break;
                    case 36: s.SelectWord(); s.SetFont("Arial"); break;
                    case 37: s.EnterHeaderFooter(rnd.Next(2) == 0); s.Type("hf"); s.ExitHeaderFooter(); break;
                    case 38: s.MoveVertical(1, rnd.Next(2) == 0); s.MoveHorizontal(-1, true, true); s.Backspace(); break;
                    case 39: s.InsertPageNumber(); break;
                    case 40: if (s.CommentAtSelection() is { } cid) s.ReplyToComment(cid, "r", "B"); break;
                    case 41: if (s.CommentAtSelection() is { } cid2) s.EditComment(cid2, "nuovo testo"); break;
                    case 42: s.InsertComment("c"); break;
                    case 43: s.SetWatermark(rnd.Next(3) == 0 ? "" : "BOZZA", rnd.Next(2) == 0); break;
                    case 44: s.SetHeaderFooter(rnd.Next(2) == 0, "t", Align.Left, PageNumFormat.None); break;
                }
            }
            catch (InvalidOperationException e) when (!e.Message.Contains("Sequence")) { /* rifiuto dichiarato */ }
            catch (Exception e) { throw new Exception($"seed {seed} passo {i} ({string.Join(",", log)}): {e}", e); }
            if (i % 15 == 14) { _ = d.Layout(); TableCommandTests.AssertValid(d); }
        }
        _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout());
        TableCommandTests.AssertValid(d);
    }
}
