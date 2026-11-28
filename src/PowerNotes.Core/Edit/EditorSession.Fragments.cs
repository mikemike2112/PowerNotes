using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2013.Word;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PowerNotes.Core.Model;

namespace PowerNotes.Core.Edit;

/// <summary>Copia/incolla: note a piè di pagina, di chiusura, commenti e segnalibri viaggiano nel frammento e si reinseriscono con nuovi id.</summary>
public sealed partial class EditorSession
{
    const string Wns = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    const string WNsUri = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>Crea la parte se manca; dopo la chiamata Footnotes non è mai null.</summary>
    FootnotesPart EnsureFootnotesPart()
    {
        var main = Doc.Pkg.MainDocumentPart!;
        var fp = main.FootnotesPart ?? main.AddNewPart<FootnotesPart>();
        fp.Footnotes ??= new Footnotes(
            new Footnote($"<w:footnote {Wns} w:type=\"separator\" w:id=\"-1\"><w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>"),
            new Footnote($"<w:footnote {Wns} w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>"));
        // settings: riferimento ai separatori (come fa Word); inserito prima degli elementi che nello schema lo seguono
        if (main.DocumentSettingsPart?.Settings is { } st && st.GetFirstChild<FootnoteDocumentWideProperties>() == null)
        {
            var after = st.ChildElements.FirstOrDefault(e => e.LocalName is "endnotePr" or "compat" or "docVars" or "rsids" or "mathPr" or "attachedSchema" or "themeFontLang" or "clrSchemeMapping" or "doNotIncludeSubdocsInStats" or "doNotAutoCompressPictures" or "forceUpgrade" or "captions" or "readModeInkLockDown" or "smartTagType" or "schemaLibrary" or "shapeDefaults" or "doNotEmbedSmartTags" or "decimalSymbol" or "listSeparator");
            var fpr = new FootnoteDocumentWideProperties(new FootnoteSpecialReference { Id = -1 }, new FootnoteSpecialReference { Id = 0 });
            if (after != null) st.InsertBefore(fpr, after); else st.Append(fpr);
        }
        return fp;
    }

    /// <summary>Crea la parte se manca; dopo la chiamata Endnotes non è mai null.</summary>
    EndnotesPart EnsureEndnotesPart()
    {
        var main = Doc.Pkg.MainDocumentPart!;
        var ep = main.EndnotesPart ?? main.AddNewPart<EndnotesPart>();
        ep.Endnotes ??= new Endnotes(
            new Endnote($"<w:endnote {Wns} w:type=\"separator\" w:id=\"-1\"><w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:separator/></w:r></w:p></w:endnote>"),
            new Endnote($"<w:endnote {Wns} w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>"));
        if (main.DocumentSettingsPart?.Settings is { } st && st.GetFirstChild<EndnoteDocumentWideProperties>() == null)
        {
            var after = st.ChildElements.FirstOrDefault(x => x.LocalName is "compat" or "docVars" or "rsids" or "mathPr" or "attachedSchema" or "themeFontLang" or "clrSchemeMapping" or "doNotIncludeSubdocsInStats" or "doNotAutoCompressPictures" or "forceUpgrade" or "captions" or "readModeInkLockDown" or "smartTagType" or "schemaLibrary" or "shapeDefaults" or "doNotEmbedSmartTags" or "decimalSymbol" or "listSeparator");
            var epr = new EndnoteDocumentWideProperties(new EndnoteSpecialReference { Id = -1 }, new EndnoteSpecialReference { Id = 0 });
            if (after != null) st.InsertBefore(epr, after); else st.Append(epr);
        }
        return ep;
    }

    /// <summary>Frammento + contenuto di note e commenti richiamati: pn(body, footnote, endnote, comment).</summary>
    string Envelope(Body body)
    {
        var main = Doc.Pkg.MainDocumentPart!;
        var sb = new System.Text.StringBuilder("<pn>").Append(body.OuterXml);
        foreach (var r in body.Descendants<FootnoteReference>())
            if (main.FootnotesPart?.Footnotes?.Elements<Footnote>().FirstOrDefault(f => f.Id?.Value == r.Id?.Value) is { } fn) sb.Append(fn.OuterXml);
        foreach (var r in body.Descendants<EndnoteReference>())
            if (main.EndnotesPart?.Endnotes?.Elements<Endnote>().FirstOrDefault(f => f.Id?.Value == r.Id?.Value) is { } en) sb.Append(en.OuterXml);
        foreach (var r in body.Descendants<CommentReference>())
            if (main.WordprocessingCommentsPart?.Comments?.Elements<Comment>().FirstOrDefault(c => c.Id?.Value == r.Id?.Value) is { } cm) sb.Append(cm.OuterXml);
        return sb.Append("</pn>").ToString();
    }

    void EnsureNoteParts(List<Paragraph> paras)
    {
        var main = Doc.Pkg.MainDocumentPart!;
        if (paras.Any(p => p.Descendants<FootnoteReference>().Any())) EnsureFootnotesPart();
        if (paras.Any(p => p.Descendants<EndnoteReference>().Any())) EnsureEndnotesPart();
        if (paras.Any(p => p.Descendants<CommentReference>().Any()))
            (main.WordprocessingCommentsPart ?? main.AddNewPart<WordprocessingCommentsPart>()).Comments ??= new Comments();
    }

    static void DropRef(OpenXmlElement m) { if (m.Parent is Run r && r.ChildElements.All(c => c is RunProperties || c == m)) r.Remove(); else m.Remove(); }

    static XElement? Find(List<XElement> extra, string name, string? id) => extra.FirstOrDefault(x => x.Name.LocalName == name && (string?)x.Attribute(XName.Get("id", WNsUri)) == id);

    /// <summary>Dà ai richiami, ai commenti e ai segnalibri del frammento id nuovi e ne copia il contenuto nel documento; richiami senza contenuto e marcatori spaiati si scartano.</summary>
    void RemapFragment(List<Paragraph> paras, List<XElement> extra)
    {
        var main = Doc.Pkg.MainDocumentPart!;
        var all = paras.SelectMany(p => p.Descendants()).ToList();
        // revisioni copiate: id unici (due w:ins con lo stesso id rendono il file non valido)
        long nextR = XmlOps.NextTrackId(Doc.Body);
        foreach (var tc in paras.SelectMany(XmlOps.TrackEls).ToList()) XmlOps.SetTrackId(tc, nextR++);
        // immagini e forme: docPr id unico nel documento
        uint nextD = Doc.Body.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>().Select(x => x.Id?.Value ?? 0).DefaultIfEmpty(0u).Max() + 1;
        foreach (var dp in all.Where(x => x.LocalName == "docPr")) dp.SetAttribute(new OpenXmlAttribute("id", "", (nextD++).ToString()));
        // note a piè di pagina e di chiusura
        foreach (var r in all.OfType<FootnoteReference>().ToList())
        {
            var src = Find(extra, "footnote", r.Id?.Value.ToString());
            var fp = main.FootnotesPart?.Footnotes;
            if (src == null || fp == null) { DropRef(r); continue; }
            var fn = new Footnote(src.ToString());
            long id = fp.Elements<Footnote>().Select(f => f.Id?.Value ?? 0).DefaultIfEmpty(0).Max() + 1;
            fn.Id = id; fn.Type = null; fp.Append(fn); r.Id = id;
            BuiltIns.EnsureStyle(Doc.Pkg, "FootnoteText"); BuiltIns.EnsureStyle(Doc.Pkg, "FootnoteReference");
        }
        foreach (var r in all.OfType<EndnoteReference>().ToList())
        {
            var src = Find(extra, "endnote", r.Id?.Value.ToString());
            var ep = main.EndnotesPart?.Endnotes;
            if (src == null || ep == null) { DropRef(r); continue; }
            var en = new Endnote(src.ToString());
            long id = ep.Elements<Endnote>().Select(f => f.Id?.Value ?? 0).DefaultIfEmpty(0).Max() + 1;
            en.Id = id; en.Type = null; ep.Append(en); r.Id = id;
            BuiltIns.EnsureStyle(Doc.Pkg, "EndnoteText"); BuiltIns.EnsureStyle(Doc.Pkg, "EndnoteReference");
        }
        // commenti: richiamo + intervallo con lo stesso nuovo id
        var cps = main.WordprocessingCommentsPart?.Comments;
        var starts = all.OfType<CommentRangeStart>().ToList(); var ends = all.OfType<CommentRangeEnd>().ToList();
        var mapC = new Dictionary<string, string>();
        foreach (var r in all.OfType<CommentReference>().ToList())
        {
            var src = Find(extra, "comment", r.Id?.Value);
            if (src == null || cps == null || r.Id?.Value is not { } old) { DropRef(r); continue; }
            var c = new Comment(src.ToString());
            foreach (var cpar in c.Descendants<Paragraph>()) cpar.ParagraphId = null;   // paraId nuovi: quelli copiati duplicherebbero i commenti originali (le risposte diventano commenti autonomi)
            LastPara(c).ParagraphId = NewParaId();
            long id = Math.Max(cps.Elements<Comment>().Select(x => long.TryParse(x.Id?.Value, out var n) ? n : 0).DefaultIfEmpty(-1).Max(),
                Doc.Body.Descendants<CommentReference>().Select(x => long.TryParse(x.Id?.Value, out var n) ? n : 0).DefaultIfEmpty(-1).Max()) + 1;
            c.Id = id.ToString(); cps.Append(c); mapC[old] = c.Id.Value!; r.Id = c.Id.Value;
        }
        foreach (var s in starts) { if (s.Id?.Value is { } i && mapC.TryGetValue(i, out var n) && ends.Any(e => e.Id?.Value == i)) s.Id = n; else s.Remove(); }
        foreach (var e in ends) { if (e.Parent != null && e.Id?.Value is { } i && mapC.TryGetValue(i, out var n) && starts.Any(s => s.Parent != null && s.Id?.Value == n)) e.Id = n; else e.Remove(); }
        // segnalibri: nuovo id; nuovo nome se esiste già
        var bEnds = all.OfType<BookmarkEnd>().ToList();
        var names = Doc.Body.Descendants<BookmarkStart>().Select(b => b.Name?.Value ?? "").ToHashSet(StringComparer.OrdinalIgnoreCase);
        int nextB = Doc.Body.Descendants().Where(x => x is BookmarkStart or BookmarkEnd).Select(b => int.TryParse(b is BookmarkStart bs ? bs.Id?.Value : ((BookmarkEnd)b).Id?.Value, out var n) ? n : 0).DefaultIfEmpty(0).Max() + 1;
        var mapB = new Dictionary<string, string>();
        foreach (var s in all.OfType<BookmarkStart>().ToList())
        {
            if (s.Id?.Value is not { } oid || s.Name?.Value is not { Length: > 0 } nm || !bEnds.Any(e => e.Id?.Value == oid)) { s.Remove(); continue; }
            string cand = nm; for (int k = 2; names.Contains(cand); k++) cand = (nm.Length > 36 ? nm[..36] : nm) + "_" + k;
            names.Add(cand); s.Name = cand; s.Id = nextB.ToString(); mapB[oid] = s.Id.Value!; nextB++;
        }
        foreach (var e in bEnds) { if (e.Id?.Value is { } i && mapB.TryGetValue(i, out var n)) e.Id = n; else e.Remove(); }
    }

    /// <summary>Dopo un taglio: toglie da note e commenti ciò che non è più richiamato nel corpo.</summary>
    void PurgeOrphanNotes()
    {
        var main = Doc.Pkg.MainDocumentPart!;
        var fr = Doc.Body.Descendants<FootnoteReference>().Select(r => r.Id?.Value).ToHashSet();
        foreach (var f in (main.FootnotesPart?.Footnotes?.Elements<Footnote>() ?? Enumerable.Empty<Footnote>()).Where(f => f.Type == null && !fr.Contains(f.Id?.Value)).ToList()) f.Remove();
        var er = Doc.Body.Descendants<EndnoteReference>().Select(r => r.Id?.Value).ToHashSet();
        foreach (var f in (main.EndnotesPart?.Endnotes?.Elements<Endnote>() ?? Enumerable.Empty<Endnote>()).Where(f => f.Type == null && !er.Contains(f.Id?.Value)).ToList()) f.Remove();
        var cr = Doc.Body.Descendants<CommentReference>().Select(r => r.Id?.Value).ToHashSet();
        foreach (var c in (main.WordprocessingCommentsPart?.Comments?.Elements<Comment>() ?? Enumerable.Empty<Comment>()).Where(c => !cr.Contains(c.Id?.Value)).ToList()) c.Remove();
        foreach (var s in Doc.Body.Descendants<CommentRangeStart>().Where(s => !cr.Contains(s.Id?.Value)).ToList()) s.Remove();
        if (CommentsExRoot(false) is { } cex)
        {
            var pids = (main.WordprocessingCommentsPart?.Comments?.Elements<Comment>() ?? Enumerable.Empty<Comment>()).Select(c => LastPara(c).ParagraphId?.Value).ToHashSet();
            foreach (var x in cex.Elements<CommentEx>().Where(x => !pids.Contains(x.ParaId?.Value)).ToList()) x.Remove();
        }
        foreach (var e in Doc.Body.Descendants<CommentRangeEnd>().Where(s => !cr.Contains(s.Id?.Value)).ToList()) e.Remove();
        // segnalibri rimasti con un solo estremo (l'altro era in un paragrafo eliminato)
        var bsIds = Doc.Body.Descendants<BookmarkStart>().Select(b => b.Id?.Value).ToHashSet(); var beIds = Doc.Body.Descendants<BookmarkEnd>().Select(b => b.Id?.Value).ToHashSet();
        foreach (var b in Doc.Body.Descendants<BookmarkEnd>().Where(b => !bsIds.Contains(b.Id?.Value)).ToList()) b.Remove();
        foreach (var b in Doc.Body.Descendants<BookmarkStart>().Where(b => !beIds.Contains(b.Id?.Value)).ToList()) b.Remove();
    }
}
