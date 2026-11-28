using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Edit;
using PowerNotes.Core.Model;

namespace PowerNotes.Tests;

/// <summary>Modifiche a ogni offset di paragrafi con costrutti insoliti: nessuna eccezione, XML valido, contenuto sconosciuto conservato.</summary>
public class FuzzEditTests
{
    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    static readonly string[] Paras =
    [
        $"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:ins w:id=\"1\" w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"><w:r><w:t>cd</w:t></w:r></w:ins><w:del w:id=\"2\" w:author=\"x\" w:date=\"2020-01-01T00:00:00Z\"><w:r><w:delText>ZZ</w:delText></w:r></w:del><w:r><w:t>ef</w:t></w:r></w:p>",
        $"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:sdt><w:sdtPr><w:alias w:val=\"q\"/></w:sdtPr><w:sdtContent><w:r><w:t>cd</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t>ef</w:t></w:r></w:p>",
        $"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:fldSimple w:instr=\"DATE\"><w:r><w:t>cd</w:t></w:r></w:fldSimple><w:r><w:t>ef</w:t></w:r></w:p>",
        $"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t>ef</w:t></w:r></w:p>",
        $"<w:p {W}><w:r><w:t>ab</w:t><w:tab/><w:t>cd</w:t><w:br/><w:t>ef</w:t><w:noBreakHyphen/><w:sym w:font=\"Symbol\" w:char=\"F0B7\"/></w:r></w:p>",
        $"<w:p {W}><w:bookmarkStart w:id=\"9\" w:name=\"bk\"/><w:r><w:t>ab</w:t></w:r><w:bookmarkEnd w:id=\"9\"/><w:proofErr w:type=\"spellStart\"/><w:r><w:t>cd</w:t></w:r><w:proofErr w:type=\"spellEnd\"/></w:p>",
    ];

    [Theory]
    [InlineData(0)] [InlineData(1)] [InlineData(2)] [InlineData(3)] [InlineData(4)] [InlineData(5)]
    public void EditAtEveryOffset_DoesNotThrow_AndStaysValid(int idx)
    {
        for (int op = 0; op < 6; op++)
            for (int off = 0; off <= 8; off++)
            {
                var (d, s) = TableCommandTests.NewDoc();
                var p0 = d.Body.Elements<Paragraph>().First();
                var p = new Paragraph(Paras[idx]);
                p0.InsertBeforeSelf(p);
                d.Touched();
                var ps = s.Paragraphs();
                var para = ps.First(x => x == p);
                s.SetCaret(para, off);
                string ctx = $"par {idx} op {op} off {off}";
                try
                {
                    switch (op)
                    {
                        case 0: s.Type("Q"); break;
                        case 1: s.Backspace(); break;
                        case 2: s.DeleteForward(); break;
                        case 3: s.Enter(); break;
                        case 4: s.SetCaret(para, Math.Max(0, off - 2), false); s.SetCaret(para, off, true); s.ToggleBold(); break;
                        case 5: s.SetCaret(para, 0); s.SetCaret(para, ParaText.Length(para), true); s.DeleteSelection(); break;
                    }
                    if (idx == 0 && op != 5) Assert.Contains("ZZ", d.Body.OuterXml);   // testo cancellato (revisione) conservato
                    s.Undo();
                }
                catch (Exception e) when (e is not Xunit.Sdk.XunitException) { throw new Exception(ctx + ": " + e.Message, e); }
                TableCommandTests.AssertValid(d);
                d.Dispose();
            }
    }
}
