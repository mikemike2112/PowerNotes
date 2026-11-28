using System.Diagnostics;
using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;
using Xunit.Abstractions;

namespace PowerNotes.Tests;

/// <summary>Documento grande (circa 300 pagine con paragrafi, tabelle, elenchi): tempi di layout, digitazione a metà documento, salvataggio. Categoria Load.</summary>
[Trait("Category", "Load")]
public class LoadPerfTests(ITestOutputHelper log)
{
    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    static WordDoc Build(int paras)
    {
        var d = WordDoc.CreateNew();
        var sb = new System.Text.StringBuilder($"<w:body {W}>");
        for (int i = 0; i < paras; i++)
        {
            sb.Append($"<w:p><w:r><w:t>Paragrafo {i}: testo di prova abbastanza lungo da andare a capo e occupare qualche riga nella pagina, per misurare il tempo di impaginazione di un documento molto grande con molte parole diverse.</w:t></w:r></w:p>");
            if (i % 25 == 10) sb.Append("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>" + string.Concat(Enumerable.Range(0, 4).Select(r => $"<w:tr><w:tc><w:p><w:r><w:t>a{r}</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>b{r}</w:t></w:r></w:p></w:tc></w:tr>")) + "</w:tbl><w:p/>");
        }
        sb.Append("</w:body>");
        var body = new Body(sb.ToString());
        var sect = d.Body.Elements<SectionProperties>().Last();
        d.Body.RemoveAllChildren();
        foreach (var c in body.ChildElements.ToList()) d.Body.AppendChild(c.CloneNode(true));
        d.Body.AppendChild(sect);
        d.Touched();
        return d;
    }

    [Fact]
    public void LargeDocument_Timings()
    {
        var sw = Stopwatch.StartNew();
        using var d = Build(3000);
        log.WriteLine($"costruzione: {sw.ElapsedMilliseconds} ms"); sw.Restart();
        var lay = d.Layout();
        log.WriteLine($"layout completo: {sw.ElapsedMilliseconds} ms, pagine {lay.Pages.Count}"); sw.Restart();
        var s = new EditorSession(d);
        var mid = s.Paragraphs()[1500];
        s.SetCaret(mid, 20);
        log.WriteLine($"SetCaret: {sw.ElapsedMilliseconds} ms"); sw.Restart();
        s.Type("x");
        log.WriteLine($"Type: {sw.ElapsedMilliseconds} ms"); sw.Restart();
        _ = s.Layout;
        log.WriteLine($"relayout dopo un carattere: {sw.ElapsedMilliseconds} ms"); sw.Restart();
        for (int i = 0; i < 5; i++) { s.Type("y"); _ = s.Layout; }
        log.WriteLine($"5 caratteri con layout: {sw.ElapsedMilliseconds} ms"); sw.Restart();
        s.MoveVertical(1, false); s.MoveHorizontal(1, false);
        log.WriteLine($"frecce: {sw.ElapsedMilliseconds} ms"); sw.Restart();
        var __t = Stopwatch.StartNew(); int __n = 0; foreach (var q in s.Paragraphs()) __n += q.OuterXml.Length; log.WriteLine($"OuterXml di tutti i paragrafi: {__t.ElapsedMilliseconds} ms ({__n})"); __t.Restart(); _ = s.Paragraphs(); log.WriteLine($"Paragraphs(): {__t.ElapsedMilliseconds} ms"); __t.Restart(); foreach (var q in s.Paragraphs()) _ = PowerNotes.Core.Model.ParaText.Leaves(q); log.WriteLine($"Leaves di tutti: {__t.ElapsedMilliseconds} ms"); sw.Restart();
        s.Stats(); log.WriteLine($"conteggio parole: {sw.ElapsedMilliseconds} ms"); sw.Restart();
        s.ReplaceAll("Paragrafo", "Par", false); log.WriteLine($"Sostituisci tutto: {sw.ElapsedMilliseconds} ms"); sw.Restart();
        var path = Path.Combine(Path.GetTempPath(), "pn-load-" + Guid.NewGuid().ToString("N") + ".docx");
        try { d.Save(path); log.WriteLine($"salvataggio: {sw.ElapsedMilliseconds} ms"); sw.Restart(); using var r = WordDoc.Open(path); log.WriteLine($"apertura: {sw.ElapsedMilliseconds} ms"); sw.Restart(); _ = r.Layout(); log.WriteLine($"layout dopo apertura: {sw.ElapsedMilliseconds} ms"); }
        finally { File.Delete(path); }
        sw.Restart();
        var pdf = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout()); log.WriteLine($"PDF: {sw.ElapsedMilliseconds} ms, {pdf.Length / 1024} KB");
    }

    internal static string Sig(PowerNotes.Core.Layout.LayoutResult l) => string.Join("", l.Pages.Select(p => p.Index + ":" + string.Join(";", p.Prims.Select(x => x switch { PowerNotes.Core.Layout.TextPrim t => $"{t.Text}@{t.X:0.0},{t.Baseline:0.0}", PowerNotes.Core.Layout.RectPrim r => $"R{r.X:0.0},{r.Y:0.0},{r.W:0.0},{r.H:0.0}{r.Fill}", PowerNotes.Core.Layout.LinePrim ln => $"L{ln.X1:0.0},{ln.Y1:0.0},{ln.X2:0.0},{ln.Y2:0.0}", _ => x.GetType().Name })) + "|" + p.Lines.Count + "|" + p.Cells.Count + "|" + string.Join(",", p.Lines.Select(q => q.PageIndex + ":" + q.Start + "-" + q.End + "@" + q.Y.ToString("0.0")))));

    [Fact]
    public void ParagraphCache_GivesSameLayoutAsFreshLoad_AfterEdits()
    {
        using var d = Build(400);
        var s = new EditorSession(d); var ps = s.Paragraphs();
        s.SetCaret(ps[5], 0); s.ToggleList("decimal");
        s.SetCaret(ps[7], 10); s.InsertFootnote("nota");
        _ = d.Layout();                                                         // riempie la cache
        s.SetCaret(ps[200], 20); s.Type("EDIT"); s.Enter(); s.Type("nuovo");
        s.SetCaret(ps[100], 0); s.SetCaret(ps[102], 5, true); s.ToggleBold();
        s.SetCaret(ps[300], 3); s.SetCaret(ps[300], 9, true); s.DeleteSelection();
        s.SetPageSetup(new EditorSession.PageInfo(500, 700, false, 60, 60, 60, 60));   // larghezza diversa: la cache non deve servire righe vecchie
        s.InsertPageNumber();
        var cached = Sig(d.Layout());
        var path = Path.Combine(Path.GetTempPath(), "pn-pc-" + Guid.NewGuid().ToString("N") + ".docx");
        try { d.Save(path); using var fresh = WordDoc.Open(path); Assert.Equal(Sig(fresh.Layout()), cached); }
        finally { File.Delete(path); }
        s.Undo(); s.Undo();
        var path2 = Path.Combine(Path.GetTempPath(), "pn-pc2-" + Guid.NewGuid().ToString("N") + ".docx");
        try { var cached2 = Sig(d.Layout()); d.Save(path2); using var fresh2 = WordDoc.Open(path2); Assert.Equal(Sig(fresh2.Layout()), cached2); }
        finally { File.Delete(path2); }
    }

    [Fact]
    public void PageReuse_GivesSameLayoutAsFreshLoad_AfterLineMovingEdits()
    {
        using var d = Build(500);
        var s = new EditorSession(d); string Fresh()
        {
            var path = Path.Combine(Path.GetTempPath(), "pn-pr-" + Guid.NewGuid().ToString("N") + ".docx");
            try { d.Save(path); using var fr = WordDoc.Open(path); return Sig(fr.Layout()); } finally { File.Delete(path); }
        }
        void Check(string what) { var inc = Sig(d.Layout()); Assert.True(inc == Fresh(), "layout incrementale diverso da quello da zero dopo: " + what); }
        _ = d.Layout();
        Check("nessuna modifica");
        s.SetCaret(s.Paragraphs()[100], 30); s.Type("x"); Check("un carattere");
        s.Type(" testo aggiunto abbastanza lungo da far andare a capo la riga e spostare tutto quello che segue nelle pagine successive"); Check("riga in più");
        s.Enter(); Check("Invio");
        s.SetCaret(s.Paragraphs()[200], 0); s.InsertPageBreak(); Check("interruzione di pagina");
        var ps = s.Paragraphs(); s.SetCaret(ps[50], 5); s.SetCaret(ps[80], 5, true); s.DeleteSelection(); Check("cancellazione di 30 paragrafi");
        s.Undo(); Check("annulla"); s.Redo(); Check("ripeti");
        s.SetCaret(s.Paragraphs()[300], 0); s.InsertTable(2, 2); Check("tabella nuova");
        s.SetCaret(s.Paragraphs()[10], 0); s.SetCaret(s.Paragraphs()[12], 3, true); s.ToggleBold(); Check("grassetto su tre paragrafi");
        s.SetCaret(s.Paragraphs()[20], 0); s.ToggleList("decimal"); Check("elenco numerato");
        s.SetCaret(s.Paragraphs()[400], 3); s.InsertFootnote("nota"); Check("nota a piè di pagina");
        s.SetCaret(s.Paragraphs()[60], 3); s.SetCaret(s.Paragraphs()[60], 9, true); s.SetFont("Arial"); s.SetSize(14); Check("font e dimensione");
        s.InsertPageNumber(); Check("numero di pagina");
        s.SetPageSetup(new EditorSession.PageInfo(500, 700, false, 60, 60, 60, 60)); Check("cambio pagina");
        s.SetColumns(2); Check("colonne");
        s.SetColumns(1); Check("colonne tolte");
    }
}
