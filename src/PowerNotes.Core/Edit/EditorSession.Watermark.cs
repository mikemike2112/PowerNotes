using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Layout;
using PowerNotes.Core.Model;

namespace PowerNotes.Core.Edit;

/// <summary>Filigrana testuale: forma VML con textpath nell'intestazione (come la crea Word, nome PowerPlusWaterMarkObject).</summary>
public sealed partial class EditorSession
{
    const string WmPrefix = "PowerPlusWaterMarkObject";

    static IEnumerable<Run> WatermarkRuns(OpenXmlElement root) =>
        root.Descendants<Run>().Where(r => r.Descendants().Any(e => e.LocalName == "shape" && (e.GetAttributes().FirstOrDefault(a => a.LocalName == "id").Value ?? "").StartsWith(WmPrefix, StringComparison.Ordinal)));

    IEnumerable<HeaderPart> HeaderParts() => Doc.Pkg.MainDocumentPart!.HeaderParts.Where(h => h.Header != null);

    /// <summary>Testo della filigrana (della prima intestazione che ne ha una) o null.</summary>
    public string? WatermarkText()
    {
        foreach (var h in HeaderParts())
            foreach (var r in WatermarkRuns(h.Header!))
                foreach (var tp in r.Descendants().Where(e => e.LocalName == "textpath")) if (tp.GetAttributes().FirstOrDefault(a => a.LocalName == "string").Value is { Length: > 0 } t) return t;
        return null;
    }

    /// <summary>Imposta (o con text null/vuoto toglie) la filigrana in tutte le intestazioni; crea l'intestazione predefinita se una sezione non ne ha.
    /// ponytail: testo grigio chiaro in Calibri, diagonale oppure orizzontale; niente scelta di font, colore, dimensione → finestra Filigrana personalizzata.</summary>
    public void SetWatermark(string? text, bool diagonal = true)
    {
        text = XmlOps.Clean(text ?? "").Trim();
        if (text.Length > 60) throw new ArgumentException("Filigrana troppo lunga (massimo 60 caratteri).");
        var main = Doc.Pkg.MainDocumentPart!;
        if (text.Length > 0)
        {
            var hfStyle = BuiltIns.EnsureStyle(Doc.Pkg, "Header");
            foreach (var sp in AllSections())
                if (!sp.Elements<HeaderReference>().Any())
                {
                    var hp = main.AddNewPart<HeaderPart>(); hp.Header = new Header(new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = hfStyle })));
                    sp.PrependChild(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(hp) });
                }
        }
        Begin();
        foreach (var h in HeaderParts().ToList())
        {
            foreach (var r in WatermarkRuns(h.Header!).ToList()) r.Remove();
            if (text.Length == 0) continue;
            var para = h.Header!.Elements<Paragraph>().FirstOrDefault() ?? h.Header.AppendChild(new Paragraph());
            para.Append(new Run(new RunProperties(new NoProof()), new Picture(WatermarkXml(text, diagonal, h))));
        }
        Changed();
    }

    string WatermarkXml(string text, bool diagonal, HeaderPart h)
    {
        var sp = AllSections().FirstOrDefault();
        double usable = ((sp?.GetFirstChild<PageSize>()?.Width?.Value ?? 11906) - (sp?.GetFirstChild<PageMargin>()?.Left?.Value ?? 1134) - (sp?.GetFirstChild<PageMargin>()?.Right?.Value ?? 1134)) / 20.0;
        double w100 = Metrics.Width(text, new RunFmt { Font = "Calibri", Size = 100 });
        double w = Math.Clamp(usable, 100, 700), size = w / Math.Max(1, w100) * 100;
        double hgt = Math.Round(size * 0.72, 2);
        string css(double d) => d.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
        string id = WmPrefix + Random.Shared.Next(100000000, 999999999);
        int spid = Random.Shared.Next(2049, 9000);
        return "<w:pict xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:w10=\"urn:schemas-microsoft-com:office:word\">" +
            "<v:shapetype id=\"_x0000_t136\" coordsize=\"21600,21600\" o:spt=\"136\" adj=\"10800\" path=\"m@7,l@8,m@5,21600l@6,21600e\"><v:formulas><v:f eqn=\"sum #0 0 10800\"/><v:f eqn=\"prod #0 2 1\"/><v:f eqn=\"sum 21600 0 @1\"/><v:f eqn=\"sum 0 0 @2\"/><v:f eqn=\"sum 21600 0 @3\"/><v:f eqn=\"if @0 @3 0\"/><v:f eqn=\"if @0 21600 @1\"/><v:f eqn=\"if @0 0 @2\"/><v:f eqn=\"if @0 @4 21600\"/><v:f eqn=\"mid @5 @6\"/><v:f eqn=\"mid @8 @5\"/><v:f eqn=\"mid @7 @8\"/><v:f eqn=\"mid @6 @7\"/><v:f eqn=\"sum @6 0 @5\"/></v:formulas><v:path textpathok=\"t\" o:connecttype=\"custom\" o:connectlocs=\"@9,0;@10,10800;@11,21600;@12,10800\" o:connectangles=\"270,180,90,0\"/><v:textpath on=\"t\" fitshape=\"t\"/><v:handles><v:h position=\"#0,bottomRight\" xrange=\"6629,14971\"/></v:handles><o:lock v:ext=\"edit\" text=\"t\" shapetype=\"t\"/></v:shapetype>" +
            $"<v:shape id=\"{id}\" o:spid=\"_x0000_s{spid}\" type=\"#_x0000_t136\" style=\"position:absolute;margin-left:0;margin-top:0;width:{css(w)}pt;height:{css(hgt)}pt;{(diagonal ? "rotation:315;" : "")}z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\" o:allowincell=\"f\" fillcolor=\"silver\" stroked=\"f\">" +
            $"<v:fill opacity=\".5\"/><v:textpath style=\"font-family:&quot;Calibri&quot;;font-size:1pt\" string=\"{System.Security.SecurityElement.Escape(text)}\"/><w10:wrap anchorx=\"margin\" anchory=\"margin\"/></v:shape></w:pict>";
    }
}
