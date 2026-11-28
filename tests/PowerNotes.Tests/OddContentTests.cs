using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

/// <summary>Contenuti come li producono LibreOffice, Google Docs o strumenti poco ortodossi: stili circolari, numerazioni rotte, tabelle irregolari, wrapper insoliti.
/// Layout, PDF, modifica e salvataggio non devono lanciare eccezioni né perdere il testo.</summary>
public class OddContentTests
{
    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    static string P(string t, string ppr = "") => $"<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t>{t}</w:t></w:r></w:p>";
    static string Cell(string inner, string tcpr = "") => $"<w:tc><w:tcPr>{tcpr}</w:tcPr>{inner}</w:tc>";
    static string Tbl(string grid, string rows, string tblpr = "") => $"<w:tbl><w:tblPr>{tblpr}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl>";

    const string Grid3 = "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>";

    public static IEnumerable<object?[]> Cases()
    {
        yield return ["stili circolari", P("uno", "<w:pStyle w:val=\"A\"/>") + P("due"), "<w:style w:type=\"paragraph\" w:styleId=\"A\"><w:name w:val=\"A\"/><w:basedOn w:val=\"B\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"B\"><w:name w:val=\"B\"/><w:basedOn w:val=\"A\"/><w:rPr><w:sz w:val=\"40\"/></w:rPr></w:style>", null];
        yield return ["stile con basedOn inesistente", P("uno", "<w:pStyle w:val=\"A\"/>"), "<w:style w:type=\"paragraph\" w:styleId=\"A\"><w:name w:val=\"A\"/><w:basedOn w:val=\"Zzz\"/><w:next w:val=\"Yyy\"/></w:style>", null];
        yield return ["stile autoreferente", P("uno", "<w:pStyle w:val=\"A\"/>"), "<w:style w:type=\"paragraph\" w:styleId=\"A\"><w:name w:val=\"A\"/><w:basedOn w:val=\"A\"/><w:link w:val=\"A\"/></w:style>", null];
        yield return ["numerazione senza astratto", P("uno", "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"5\"/></w:numPr>") + P("due", "<w:numPr><w:ilvl w:val=\"30\"/><w:numId w:val=\"0\"/></w:numPr>"), null, "<w:num w:numId=\"5\"><w:abstractNumId w:val=\"77\"/></w:num>"];
        yield return ["numerazione con override e livelli mancanti", P("uno", "<w:numPr><w:ilvl w:val=\"3\"/><w:numId w:val=\"1\"/></w:numPr>") + P("due", "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>"),
            null, "<w:abstractNum w:abstractNumId=\"0\"><w:multiLevelType w:val=\"hybridMultilevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"0\"/><w:numFmt w:val=\"upperRoman\"/><w:lvlText w:val=\"%1.%9\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"999999\"/></w:lvlOverride></w:num>"];
        yield return ["gridSpan oltre la griglia", Tbl(Grid3, "<w:tr>" + Cell(P("a"), "<w:gridSpan w:val=\"9\"/>") + Cell(P("b")) + "</w:tr><w:tr>" + Cell(P("c")) + "</w:tr>"), null, null];
        yield return ["vMerge continue senza restart", Tbl(Grid3, "<w:tr>" + Cell(P("a"), "<w:vMerge w:val=\"continue\"/>") + Cell(P("b")) + Cell(P("c")) + "</w:tr><w:tr>" + Cell(P("d"), "<w:vMerge/>") + Cell(P("e"), "<w:vMerge w:val=\"restart\"/>") + Cell(P("f")) + "</w:tr>"), null, null];
        yield return ["più celle della griglia, riga vuota, gridSpan 0", Tbl("<w:gridCol w:w=\"3000\"/>", "<w:tr>" + Cell(P("a")) + Cell(P("b")) + Cell(P("c"), "<w:gridSpan w:val=\"0\"/>") + "</w:tr><w:tr/><w:tr>" + Cell(P("z")) + "</w:tr>"), null, null];
        yield return ["gridBefore/gridAfter", Tbl(Grid3, "<w:tr><w:trPr><w:gridBefore w:val=\"2\"/><w:gridAfter w:val=\"5\"/></w:trPr>" + Cell(P("a")) + "</w:tr>"), null, null];
        yield return ["tabella senza griglia, larghezze zero e negative", Tbl("", "<w:tr>" + Cell(P("a"), "<w:tcW w:w=\"0\" w:type=\"dxa\"/>") + Cell(P("b"), "<w:tcW w:w=\"-500\" w:type=\"dxa\"/>") + "</w:tr>", "<w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblInd w:w=\"-99999\" w:type=\"dxa\"/>"), null, null];
        yield return ["cella senza paragrafo e tabella annidata senza coda", Tbl(Grid3, "<w:tr>" + "<w:tc/>" + Cell(Tbl(Grid3, "<w:tr>" + Cell(P("n")) + "</w:tr>")) + "</w:tr>"), null, null];
        yield return ["wrapper sdt, customXml, smartTag, segnalibri nel corpo", "<w:sdt><w:sdtContent>" + P("sdt") + "</w:sdtContent></w:sdt><w:customXml w:element=\"x\">" + P("cx") + "</w:customXml><w:bookmarkStart w:id=\"1\" w:name=\"b\"/>" + P("dopo") + "<w:bookmarkEnd w:id=\"1\"/><w:p><w:smartTag w:uri=\"u\" w:element=\"e\"><w:r><w:t>st</w:t></w:r></w:smartTag></w:p>", null, null];
        yield return ["rientri, spaziature e dimensioni estremi", P("uno", "<w:spacing w:before=\"-5\" w:after=\"99999999\" w:line=\"0\" w:lineRule=\"exact\"/><w:ind w:left=\"-99999\" w:right=\"9999999\" w:firstLine=\"-9999999\"/><w:jc w:val=\"start\"/>") + "<w:p><w:r><w:rPr><w:sz w:val=\"0\"/><w:szCs w:val=\"99999\"/></w:rPr><w:t>sz</w:t></w:r></w:p><w:p><w:r><w:rPr><w:sz w:val=\"9999\"/></w:rPr><w:t>grande</w:t></w:r></w:p>", null, null];
        yield return ["tab, br e campi insoliti", "<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"-5\"/><w:tab w:val=\"decimal\" w:pos=\"99999999\"/><w:tab w:val=\"clear\" w:pos=\"0\"/></w:tabs></w:pPr><w:r><w:tab/><w:t>a</w:t><w:br w:type=\"textWrapping\" w:clear=\"all\"/><w:t>b</w:t></w:r><w:fldSimple w:instr=\"PAGE \\* ROMAN\"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>NUMPAGES</w:instrText></w:r></w:p>", null, null];
        yield return ["sezione degenerata", P("uno") + "<w:sectPr><w:pgSz w:w=\"0\" w:h=\"0\"/><w:pgMar w:top=\"-1\" w:left=\"99999\" w:right=\"99999\" w:bottom=\"0\"/><w:cols w:num=\"0\" w:space=\"-3\"/></w:sectPr>", null, null];
    }

    [Theory, MemberData(nameof(Cases))]
    public void LayoutPdfEditSave_DoNotThrow_AndKeepText(string name, string body, string? styles, string? numbering)
    {
        var path = Path.Combine(Path.GetTempPath(), "pn-odd2-" + Guid.NewGuid().ToString("N") + ".docx");
        try
        {
            using (var d0 = WordDoc.CreateNew())
            {
                var main = d0.Pkg.MainDocumentPart!;
                var doc = main.Document!; var keepSect = doc.Body!.Elements<SectionProperties>().LastOrDefault();
                var tmp = new Document($"<w:document {W}><w:body>{body}</w:body></w:document>");
                bool ownSect = tmp.Body!.Elements<SectionProperties>().Any();
                doc.Body.RemoveAllChildren();
                foreach (var c in tmp.Body.ChildElements.ToList()) doc.Body.AppendChild(c.CloneNode(true));
                if (!ownSect && keepSect != null) doc.Body.AppendChild(keepSect);
                if (styles != null) { var st = main.StyleDefinitionsPart!.Styles!; foreach (var s in new Styles($"<w:styles {W}>{styles}</w:styles>").Elements<Style>().ToList()) st.AppendChild(s.CloneNode(true)); }
                if (numbering != null) { var np = main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>(); np.Numbering = new Numbering($"<w:numbering {W}>{numbering}</w:numbering>"); }
                d0.Save(path);
            }
            string Plain(WordDoc d) => string.Join("|", d.Paragraphs().Select(ParaText.Text));
            string before;
            using (var d = WordDoc.Open(path))
            {
                before = Plain(d); Assert.NotEmpty(before.Replace("|", ""));
                _ = d.Layout(); _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout());
                var s = new EditorSession(d); var ps = s.Paragraphs();
                if (ps.Count > 0)
                {
                    s.SetCaret(ps[0], 0); s.Type("X"); s.Enter(); s.Backspace(); s.Backspace();
                    s.SelectAll(); s.ToggleBold(); s.ToggleList("decimal"); s.ChangeIndent(36); s.Undo(); s.Undo(); s.Redo();
                    s.SetCaret(ps[0], 0); s.SetCaret(ps[^1], 1, true); s.CopyFragment();
                    foreach (var q in s.Paragraphs()) { s.SetCaret(q, 0); s.MoveVertical(1, false); s.MoveHorizontal(1, true, true); }
                }
                _ = d.Layout(); _ = PowerNotes.Core.Pdf.PdfExporter.Export(d.Layout());
                d.Save(path);
            }
            using var r = WordDoc.Open(path); _ = r.Layout();
            // il testo originale (tolta la X digitata) è ancora tutto presente
            var after = Plain(r);
            foreach (var part in before.Split('|', StringSplitOptions.RemoveEmptyEntries)) Assert.Contains(part.Replace("X", ""), after.Replace("X", ""));
        }
        finally { File.Delete(path); }
    }
}
