using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using Paragraph = DocumentFormat.OpenXml.Wordprocessing.Paragraph;
using Control = System.Windows.Controls.Control;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Layout;
using PowerNotes.Core.Model;
using static PowerNotes.App.SelfTest;

namespace PowerNotes.App;

/// <summary>Seconda serie di autotest dell'interfaccia reale (`PowerNotes.exe --selftest2 cartella`): Revisione, commenti, colore e bordi di pagina, Data e ora, Simbolo,
/// Imposta pagina (Personalizzato), Freccia giù con piè di pagina, Trova dopo Nuovo/Apri. Le finestre modali (FormDialog) sono compilate da un timer che le trova e preme OK.</summary>
static class SelfTestFeatures
{
    /// <summary>Compila e conferma la prossima FormDialog che compare (il comando che la apre blocca finché non si chiude).</summary>
    static void Drive(Action<List<Control>> fill)
    {
        var t = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(80) };
        int tries = 0;
        t.Tick += (_, _) =>
        {
            var d = Application.Current.Windows.OfType<FormDialog>().FirstOrDefault(x => x.IsVisible);
            if (d == null) { if (++tries > 150) t.Stop(); return; }
            t.Stop();
            var inputs = ((Grid)d.Content).Children.OfType<Control>().Where(c => c is TextBox or ComboBox).ToList();
            fill(inputs);
            Find<ButtonBase>(d, b => b.Content is string c && c == "OK")!.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
        };
        t.Start();
    }

    static void Set(Control c, string v) { if (c is TextBox t) t.Text = v; else ((ComboBox)c).SelectedItem = v; }

    static string Doc(MainWindow w) => string.Join("|", w.Session.Paragraphs().Select(ParaText.Text));

    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    const string At = "w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"";
    static Paragraph RevPara(int id) => new($"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:ins w:id=\"{id}\" {At}><w:r><w:t>NEW</w:t></w:r></w:ins><w:del w:id=\"{id + 1}\" {At}><w:r><w:delText>OLD</w:delText></w:r></w:del></w:p>");

    static string _step = "avvio", _dir = "";
    static void Step(string name) { _step = name; Flush(); }
    static void Flush()
    {
        try { File.WriteAllLines(Path.Combine(_dir, "selftest.txt"), Log.Append("PASSO IN CORSO: " + _step)); } catch (IOException) { }
    }

    /// <summary>Guardiano: una finestra modale rimasta aperta oltre 6 s (messaggio, FormDialog senza comando che la chiuda) viene fotografata, chiusa e segnata FALLITO; scaduti i 150 s totali si esce con screenshot.</summary>
    static void StartWatchdog(MainWindow w)
    {
        var seen = new Dictionary<Window, DateTime>(); var start = DateTime.UtcNow; int shots = 0;
        var t = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
        t.Tick += (_, _) =>
        {
            foreach (var d in Application.Current.Windows.OfType<Window>().Where(x => x.IsVisible && x != w && x is not FindDialog).ToList())
            {
                if (!seen.TryGetValue(d, out var since)) { seen[d] = DateTime.UtcNow; continue; }
                if (DateTime.UtcNow - since < TimeSpan.FromSeconds(6)) continue;
                var texts = new List<string>(); void Walk(DependencyObject o) { for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(o); i++) { var c = System.Windows.Media.VisualTreeHelper.GetChild(o, i); if (c is TextBlock tb) texts.Add(tb.Text); Walk(c); } }
                try { Walk(d); } catch (InvalidOperationException) { }
                Log.Add($"FALLITO finestra modale bloccata al passo '{_step}': '{d.Title}' {string.Join(" / ", texts)}"); _fail++;
                try { DialogShot.Capture(d, Path.Combine(_dir, $"modale-{++shots}.png")); } catch (Exception) { }
                try { d.DialogResult = false; } catch (InvalidOperationException) { }
                try { d.Close(); } catch (InvalidOperationException) { }
                seen.Remove(d); Flush();
            }
            if (DateTime.UtcNow - start > TimeSpan.FromSeconds(150))
            {
                Log.Add($"FALLITO tempo scaduto al passo '{_step}'"); _fail++;
                try { Shot(w, Path.Combine(_dir, "scaduto.png")); } catch (Exception) { }
                Flush(); Environment.Exit(98);
            }
            Flush();
        };
        t.Start();
    }

    public static async Task<int> Run(MainWindow w, string dir)
    {
        Directory.CreateDirectory(dir);
        _dir = dir; StartWatchdog(w);
        var v = w.View; v.Focus(); await Idle();

        Step("Trova dopo Nuovo e dopo Apri");
        var before = w.Session;
        w.NewDocument(); await Idle();
        Check(!ReferenceEquals(before, w.Session), "Nuovo: sessione nuova");
        TextIn(v, "alfa beta gamma"); await Idle();
        w.SelectTab("Home"); await Idle(); ClickButton(w, "Trova"); await Idle();
        var fd = Application.Current.Windows.OfType<FindDialog>().FirstOrDefault();
        Check(fd != null && fd.IsVisible, "Trova dopo Nuovo: finestra aperta");
        if (fd != null)
        {
            var boxes = new List<TextBox>(); void Collect(DependencyObject o) { for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(o); i++) { var c = System.Windows.Media.VisualTreeHelper.GetChild(o, i); if (c is TextBox t) boxes.Add(t); Collect(c); } }
            Collect(fd); boxes[0].Text = "beta";
            w.Session.SetCaret(w.Session.Paragraphs()[0], 0);
            Find<ButtonBase>(fd, x => x.Content is string c && c == "Trova successivo")!.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent)); await Idle();
            Check(w.Session.SelectedText() == "beta", $"Trova dopo Nuovo trova nel documento nuovo ('{w.Session.SelectedText()}')");
        }
        var tmp = Path.Combine(dir, "apri.docx");
        using (var d0 = WordDoc.CreateNew()) { new EditorSession(d0).Type("uno due tre"); d0.Save(tmp); }
        w.OpenPath(tmp); await Idle();
        Check(!Application.Current.Windows.OfType<FindDialog>().Any(x => x.IsVisible), "Apri chiude la finestra Trova del documento precedente");
        ClickButton(w, "Trova"); await Idle();
        fd = Application.Current.Windows.OfType<FindDialog>().FirstOrDefault();
        Check(fd != null && fd.IsVisible, "Trova dopo Apri: finestra aperta");
        if (fd != null)
        {
            var boxes = new List<TextBox>(); void Collect(DependencyObject o) { for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(o); i++) { var c = System.Windows.Media.VisualTreeHelper.GetChild(o, i); if (c is TextBox t) boxes.Add(t); Collect(c); } }
            Collect(fd); boxes[0].Text = "due";
            w.Session.SetCaret(w.Session.Paragraphs()[0], 0);
            Find<ButtonBase>(fd, x => x.Content is string c && c == "Trova successivo")!.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent)); await Idle();
            Check(w.Session.SelectedText() == "due", $"Trova dopo Apri trova nel documento aperto ('{w.Session.SelectedText()}')");
            fd.Close();
        }
        File.Delete(tmp);

        var s = w.Session;
        Step("Data e ora, Simbolo");
        s.SetCaret(s.Paragraphs()[^1], ParaText.Length(s.Paragraphs()[^1])); await Idle();
        w.SelectTab("Inserisci"); await Idle();
        Drive(i => ((ComboBox)i[0]).SelectedIndex = 1);   // data estesa (contiene l'anno)
        ClickButton(w, "Data e ora"); await Idle();
        Check(Doc(w).Contains(DateTime.Now.Year.ToString()), $"Data e ora inserita ('{Doc(w)}')");
        Drive(i => Set(i[0], "€"));
        ClickButton(w, "Simbolo"); await Idle();
        Check(Doc(w).Contains("€"), "Simbolo € inserito");
        s.Undo(); await Idle();
        Check(!Doc(w).Contains("€") && Doc(w).Contains(DateTime.Now.Year.ToString()), "Annulla toglie solo il simbolo");

        Step("Imposta pagina: voce Personalizzato");
        w.SelectTab("Layout"); await Idle();
        s.SetPageSetup(new EditorSession.PageInfo(500, 700, false, 56, 56, 56, 56)); v.Refresh(); await Idle();
        Drive(i => Check(i[0] is ComboBox cb && cb.SelectedItem is string t && t.StartsWith("Personalizzato"), "Imposta pagina propone la voce Personalizzato"));
        ClickButton(w, "Dimensioni"); await Idle();
        var pg = s.GetPageSetup();
        Check(Math.Abs(pg.Width - 500) < 1 && Math.Abs(pg.Height - 700) < 1, $"OK su Personalizzato non cambia le dimensioni ({pg.Width}x{pg.Height})");
        Drive(i => Set(i[0], "A4"));
        ClickButton(w, "Dimensioni"); await Idle();
        pg = s.GetPageSetup();
        Check(Math.Abs(pg.Width - 595.3) < 1 && Math.Abs(pg.Height - 841.9) < 1, $"A4 scelto dall'elenco ({pg.Width}x{pg.Height})");

        Step("Freccia giù con piè di pagina");
        w.SelectTab("Inserisci"); await Idle(); ClickButton(w, "Numero di pagina"); await Idle();
        var last = s.Paragraphs()[^1]; s.SetCaret(last, ParaText.Length(last)); v.Refresh(); await Idle();
        for (int k = 0; k < 3; k++) { KeyDown(v, Key.Down); await Idle(); }
        KeyDown(v, Key.Next); await Idle();
        Check(!s.EditingHF && s.Paragraphs().Contains(s.Caret.P), "Freccia giù e PagGiù in fondo non entrano nel piè di pagina");
        KeyDown(v, Key.Up); await Idle();
        Check(!s.EditingHF, "Freccia su resta nel corpo");

        Step("Revisione: Accetta/Rifiuta, Precedente/Successiva");
        w.SelectTab("Revisione"); await Idle();
        w.Doc.Body.PrependChild(RevPara(701)); w.Doc.Touched(); v.Refresh(); await Idle();
        var rp = s.Paragraphs()[0]; s.SetCaret(rp, 0); await Idle();
        Check(s.RevisionCount() == 2, $"documento con 2 revisioni ({s.RevisionCount()})");
        ClickButton(w, "Successiva"); await Idle();
        Check(s.SelectedText() == "NEW", $"Successiva seleziona il testo inserito ('{s.SelectedText()}')");
        ClickButton(w, "Successiva"); await Idle();
        Check(s.Caret.Off == 5 && !s.HasSelection, $"Successiva va alla cancellazione (offset {s.Caret.Off})");
        ClickButton(w, "Precedente"); await Idle();
        Check(s.SelectedText() == "NEW", "Precedente torna al testo inserito");
        ClickButton(w, "Rifiuta"); await Idle();
        Check(ParaText.Text(s.Paragraphs()[0]) == "ab" && s.RevisionCount() == 1, $"Rifiuta toglie il testo inserito ('{ParaText.Text(s.Paragraphs()[0])}', {s.RevisionCount()})");
        s.SetCaret(s.Paragraphs()[0], 2); await Idle();
        ClickButton(w, "Accetta"); await Idle();
        Check(s.RevisionCount() == 0 && !w.Doc.Body.OuterXml.Contains("OLD"), "Accetta sul cursore elimina il testo cancellato");
        w.Doc.Body.PrependChild(RevPara(711)); w.Doc.Touched(); v.Refresh(); await Idle();
        ClickButton(w, "Accetta tutte le modifiche"); await Idle();
        Check(s.RevisionCount() == 0 && ParaText.Text(s.Paragraphs()[0]) == "abNEW", $"Accetta tutte ('{ParaText.Text(s.Paragraphs()[0])}')");
        s.Undo(); await Idle();
        Check(s.RevisionCount() == 2, "Annulla ripristina le revisioni");
        ClickButton(w, "Rifiuta tutte le modifiche"); await Idle();
        Check(s.RevisionCount() == 0 && ParaText.Text(s.Paragraphs()[0]) == "abOLD", "Rifiuta tutte");

        Step("Nuovo commento con autore");
        var p0 = s.Paragraphs()[0]; s.SetCaret(p0, 0); s.SetCaret(p0, 2, true); await Idle();
        Drive(i => { Set(i[0], "Controlla qui"); Set(i[1], "Tester"); });
        ClickButton(w, "Nuovo commento"); await Idle();
        var cs = s.Comments();
        Check(cs.Count == 1 && cs[0].Author == "Tester" && cs[0].Text == "Controlla qui" && cs[0].Anchor == "ab", $"Nuovo commento con autore ({cs.Count})");
        Check(s.Layout.Pages[0].Prims.OfType<RectPrim>().Any(r => r.Fill == "FFE9A8"), "il testo commentato è evidenziato sul foglio");
        s.SetCaret(s.Paragraphs()[0], 1); await Idle();
        Drive(i => Set(i[0], "Modificato"));
        ClickButton(w, "Modifica commento"); await Idle();
        Check(s.Comments().Count == 1 && s.Comments()[0].Text == "Modificato" && s.Comments()[0].Author == "Tester", "Modifica commento cambia il testo e conserva l'autore");
        Drive(i => { Set(i[0], "Risposta"); Set(i[1], "Luisa"); });
        ClickButton(w, "Rispondi al commento"); await Idle();
        Check(s.Comments().Count == 2 && s.Comments().Count(c => c.ParentId != null && c.Author == "Luisa") == 1, "Rispondi al commento crea una risposta collegata");
        s.SetCaret(s.Paragraphs()[0], 1); await Idle();
        ClickButton(w, "Elimina commento"); await Idle();
        Check(s.Comments().Count == 0 && !s.Layout.Pages[0].Prims.OfType<RectPrim>().Any(r => r.Fill == "FFE9A8"), "Elimina commento (evidenziazione tolta)");

        Step("Colore e Bordi di pagina + screenshot");
        w.SelectTab("Layout"); await Idle();
        foreach (var nm in new[] { "Colore pagina", "Bordi pagina", "Filigrana" })
        {
            var bb = Find<ButtonBase>(w, x => System.Windows.Automation.AutomationProperties.GetName(x) == nm);
            Check(bb is Button && bb is not ToggleButton, $"'{nm}' è un pulsante normale (non una casella)");
        }
        Drive(i => Set(i[0], "FFF2CC"));
        ClickButton(w, "Colore pagina"); await Idle();
        Check(s.PageColor() == "FFF2CC" && s.Layout.Pages[0].Prims.OfType<RectPrim>().Any(r => r.Fill == "FFF2CC"), "Colore pagina applicato e disegnato");
        Drive(i => { Set(i[0], "2F5496"); Set(i[1], "1,5"); Set(i[2], "24"); Set(i[3], "Bordo della pagina"); });
        ClickButton(w, "Bordi pagina"); await Idle();
        Check(s.Layout.Pages[0].Prims.OfType<LinePrim>().Count(l => l.Color == "2F5496" && l.Width == 1.5) == 4, "Bordi pagina: quattro lati disegnati");
        v.Refresh(); await Idle();
        Shot(w, Path.Combine(dir, "colore-bordi-pagina.png"));
        Drive(i => { Set(i[0], "2F5496"); Set(i[1], "1,5"); Set(i[2], "24"); Set(i[3], "Bordo della pagina"); Set(i[4], "Doppio"); });
        ClickButton(w, "Bordi pagina"); await Idle();
        Check(s.Layout.Pages[0].Prims.OfType<LinePrim>().Count(l => l.Color == "2F5496") == 8, "Bordi pagina doppi: otto linee");
        Shot(w, Path.Combine(dir, "bordi-doppi.png"));
        Step("Filigrana");
        Drive(i => { Set(i[0], "BOZZA"); Set(i[1], "Diagonale"); });
        ClickButton(w, "Filigrana"); await Idle();
        var wmp = s.Layout.Pages[0].Prims.OfType<TextPrim>().FirstOrDefault(t => t.Text == "BOZZA");
        Check(wmp != null && wmp.Rotation == 315, "Filigrana diagonale disegnata");
        v.Refresh(); await Idle();
        Shot(w, Path.Combine(dir, "filigrana.png"));
        Drive(i => Set(i[0], ""));
        ClickButton(w, "Filigrana"); await Idle();
        Check(!s.Layout.Pages[0].Prims.OfType<TextPrim>().Any(t => t.Text == "BOZZA") && s.WatermarkText() == null, "Filigrana rimossa");
        Check(new FileInfo(Path.Combine(dir, "colore-bordi-pagina.png")).Length > 5000, "screenshot colore e bordi di pagina salvato");
        var docx = Path.Combine(dir, "colore-bordi-pagina.docx"); w.Doc.Save(docx);
        using (var re = WordDoc.Open(docx)) Check(new EditorSession(re).PageColor() == "FFF2CC" && new EditorSession(re).PageBorderColor() == "2F5496", "colore e bordi (doppi) sopravvivono al salvataggio");

        Step("fine");
        return _fail;
    }
}
