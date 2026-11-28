using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace PowerNotes.Core.Edit;

/// <summary>Scheda Layout > Sfondo pagina: colore di pagina e bordi di pagina.</summary>
public sealed partial class EditorSession
{
    static void CheckHex(string? hex) { if (hex != null && !Regex.IsMatch(hex, "^[0-9A-Fa-f]{6}$")) throw new ArgumentException("Colore non valido.", nameof(hex)); }

    /// <summary>Colore di pagina (RRGGBB) o null per toglierlo. Attiva displayBackgroundShape come fa Word.</summary>
    public void SetPageColor(string? hex)
    {
        CheckHex(hex);
        Begin();
        var doc = Doc.Pkg.MainDocumentPart!.Document!;
        doc.GetFirstChild<DocumentBackground>()?.Remove();
        if (hex != null) doc.InsertAt(new DocumentBackground { Color = hex.ToUpperInvariant() }, 0);
        var main = Doc.Pkg.MainDocumentPart!;
        var st = (main.DocumentSettingsPart ?? main.AddNewPart<DocumentSettingsPart>()).Settings ??= new DocumentFormat.OpenXml.Wordprocessing.Settings();
        st.GetFirstChild<DisplayBackgroundShape>()?.Remove();
        if (hex != null)
        {
            string[] before = ["writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime", "doNotDisplayPageBoundaries"];
            var after = st.ChildElements.FirstOrDefault(e => !before.Contains(e.LocalName));
            var el = new DisplayBackgroundShape();
            if (after != null) st.InsertBefore(el, after); else st.Append(el);
        }
        Changed();
    }

    public string? PageColor() => Doc.Pkg.MainDocumentPart?.Document?.GetFirstChild<DocumentBackground>()?.Color?.Value;

    /// <summary>Bordo a riquadro attorno alle pagine di tutte le sezioni (tratto singolo). hex null = nessun bordo.
    /// ponytail: stessi lati e stile (singolo o doppio) per tutti → scelta per lato, stili punteggiati/artistici.</summary>
    public void SetPageBorders(string? hex, double widthPt = 0.5, double spacePt = 24, bool fromText = false, bool doubleLine = false)
    {
        CheckHex(hex);
        if (double.IsNaN(widthPt) || double.IsNaN(spacePt)) throw new ArgumentException("Valore non valido.");
        uint sz = (uint)Math.Clamp(Math.Round(widthPt * 8), 2, 96), sp = (uint)Math.Clamp(Math.Round(spacePt), 0, 31);
        Begin();
        foreach (var s in AllSections())
        {
            s.GetFirstChild<PageBorders>()?.Remove();
            if (hex == null) continue;
            BorderType B<T>() where T : BorderType, new() => new T { Val = doubleLine ? BorderValues.Double : BorderValues.Single, Size = sz, Space = sp, Color = hex.ToUpperInvariant() };
            var pb = new PageBorders(B<TopBorder>(), B<LeftBorder>(), B<BottomBorder>(), B<RightBorder>()) { OffsetFrom = fromText ? PageBorderOffsetValues.Text : PageBorderOffsetValues.Page };
            var after = s.Elements().LastOrDefault(e => e is PageMargin or PaperSource or PageSize or HeaderReference or FooterReference or FootnoteProperties or EndnoteProperties or SectionType);
            if (after != null) after.InsertAfterSelf(pb); else s.InsertAt(pb, 0);
        }
        Changed();
    }

    public string? PageBorderColor() => AllSections().FirstOrDefault()?.GetFirstChild<PageBorders>()?.TopBorder?.Color?.Value;
}
