using System.Diagnostics;

namespace PowerNotes.Tests;

/// <summary>Avvia la vera applicazione in modalità --selftest2: scheda Revisione, commenti, colore/bordi di pagina (screenshot in docs/features-ui), Data e ora, Simbolo,
/// Imposta pagina (Personalizzato), Freccia giù con piè di pagina, Trova dopo Nuovo/Apri. Impostazioni su un file temporaneo (autore del commento non finisce in quelle reali).</summary>
[Collection("OfficeCom"), Trait("Category", "Ui")]
public class UiFeaturesSelfTest
{
    [Fact]
    public void RealApp_FeaturesSelfTest_Passes()
    {
        using var lk = UiLock.Acquire();
        var exe = Directory.GetFiles(Path.Combine(TestPaths.Root, "src", "PowerNotes.App", "bin"), "PowerNotes.exe", SearchOption.AllDirectories).OrderByDescending(File.GetLastWriteTimeUtc).First();
        var newest = Directory.GetFiles(Path.Combine(TestPaths.Root, "src"), "*.cs", SearchOption.AllDirectories).Where(f => !f.Contains(@"obj\") && !f.Contains(@"bin\")).Max(File.GetLastWriteTimeUtc);
        Assert.True(File.GetLastWriteTimeUtc(exe) >= newest, "PowerNotes.exe più vecchio dei sorgenti: ricompila src/PowerNotes.App (-c Release) prima di lanciare il test UI.");
        var dir = Path.Combine(TestPaths.Root, "docs", "features-ui");
        if (Directory.Exists(dir)) Directory.Delete(dir, true);
        var settings = Path.Combine(Path.GetTempPath(), "pn-uifeat-" + Guid.NewGuid().ToString("N") + ".json");
        try
        {
            var psi = new ProcessStartInfo(exe, $"--selftest2 \"{dir}\"") { UseShellExecute = false };
            psi.Environment["POWERNOTES_SETTINGS"] = settings;
            using var p = Process.Start(psi)!;
            if (!p.WaitForExit(180_000)) { p.Kill(true); Assert.Fail("autotest UI (funzioni) oltre il tempo limite"); }
            var log = File.Exists(Path.Combine(dir, "selftest.txt")) ? File.ReadAllText(Path.Combine(dir, "selftest.txt")) : File.ReadAllText(Path.Combine(dir, "selftest-errore.txt"));
            Assert.True(p.ExitCode == 0, log);
            Assert.DoesNotContain("FALLITO", log);
            Assert.True(new FileInfo(Path.Combine(dir, "colore-bordi-pagina.png")).Length > 5000);
        }
        finally { if (File.Exists(settings)) File.Delete(settings); }
    }
}
