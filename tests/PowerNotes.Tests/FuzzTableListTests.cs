using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

/// <summary>Sequenze casuali su tabelle (celle, righe, colonne, bordi, larghezze) ed elenchi multilivello: nessuna eccezione, file valido, riapertura e layout/PDF senza errori.</summary>
public class FuzzTableListTests
{
    [Theory]
    [InlineData(1)] [InlineData(2)] [InlineData(3)] [InlineData(4)] [InlineData(5)] [InlineData(6)]
    public void RandomTableAndListCommands_KeepDocumentValid_AndReopen(int s0) { for (int k = 0; k < 8; k++) Run(s0 * 1000 + k); }

    static void Run(int seed)
    {
        var rnd = new Random(seed);
        var (d, s) = TableCommandTests.NewDoc();
        s.Type("uno\ndue\ntre\nquattro\ncinque");
        s.SetCaret(s.Paragraphs()[1], 0); s.InsertTable(3, 3);
        var log = new List<string>();
        for (int i = 0; i < 70; i++)
        {
            var ps = s.Paragraphs();
            var p = ps[rnd.Next(ps.Count)];
            s.SetCaret(p, rnd.Next(ParaText.Length(p) + 1));
            if (rnd.Next(3) == 0) s.SetCaret(ps[rnd.Next(ps.Count)], rnd.Next(3), true);
            int op = rnd.Next(30);
            log.Add(op.ToString());
            try
            {
                switch (op)
                {
                    case 0: if (!s.InTable) s.InsertTable(1 + rnd.Next(3), 1 + rnd.Next(4)); break;
                    case 1: s.AddRowBelow(); break;
                    case 2: s.AddRowAbove(); break;
                    case 3: s.AddColumnRight(); break;
                    case 4: s.AddColumnLeft(); break;
                    case 5: s.DeleteRow(); break;
                    case 6: s.MergeCells(); break;
                    case 7: s.SplitCell(2 + rnd.Next(2)); break;
                    case 8: s.SplitTable(); break;
                    case 9: s.DistributeRows(); break;
                    case 10: s.DistributeColumns(); break;
                    case 11: s.AutoFit((TableFit)rnd.Next(3)); break;
                    case 12: s.SortTable(rnd.Next(2) == 0); break;
                    case 13: s.ToggleRepeatHeader(); break;
                    case 14: s.SelectTablePart((TableSel)rnd.Next(4)); break;
                    case 15: s.SetTableProps(new[] { "Sinistra", "Centro", "Destra" }[rnd.Next(3)], 20 + rnd.Next(81), rnd.Next(60)); break;
                    case 16: s.ConvertTableToText(); break;
                    case 17: s.DeleteTable(); break;
                    case 18: s.TabInTable(rnd.Next(2) == 0); break;
                    case 19: s.Type("x"); break;
                    case 20: s.Enter(); break;
                    case 21: s.ToggleList("bullet"); break;
                    case 22: s.ToggleList("decimal"); break;
                    case 23: s.ToggleList("multilevel"); break;
                    case 24: s.ChangeIndent(36); break;
                    case 25: s.ChangeIndent(-36); break;
                    case 26: s.SetParaBorders((BorderEdge)rnd.Next(6)); break;
                    case 27: { var f = s.CopyFragment(); if (f != null) s.PasteFragment(f, true); break; }
                    case 28: s.Undo(); break;
                    case 29: s.Backspace(); break;
                }
            }
            catch (InvalidOperationException e) when (!e.Message.Contains("Sequence")) { /* rifiuto dichiarato */ }
            catch (Exception e) { throw new Exception($"seed {seed} passo {i} ({string.Join(",", log)}): {e}", e); }
            if (i % 20 == 19) { _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout()); TableCommandTests.AssertValid(d); }
        }
        var path = Path.Combine(Path.GetTempPath(), "pn-fzt-" + Guid.NewGuid().ToString("N") + ".docx");
        try { d.Save(path); using var r = WordDoc.Open(path); _ = r.Layout(); Assert.Equal(d.Paragraphs().Count, r.Paragraphs().Count); }
        finally { File.Delete(path); }
        TableCommandTests.AssertValid(d);
    }
}
