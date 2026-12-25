using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Word.Writing;

/// <summary>Writes changed, new and removed styles into styles.xml; every style nobody touched stays as it is.</summary>
internal sealed class StylesWriter(PartEdit edit, bool strict)
{
    private static readonly string[] Order =
    [
        "w:name", "w:aliases", "w:basedOn", "w:next", "w:link", "w:autoRedefine", "w:hidden", "w:uiPriority", "w:semiHidden", "w:unhideWhenUsed", "w:qFormat", "w:locked", "w:personal",
        "w:personalCompose", "w:personalReply", "w:rsid", "w:pPr", "w:rPr", "w:tblPr", "w:trPr", "w:tcPr", "w:tblStylePr",
    ];

    private readonly PropsWriter _props = new(strict);

    public void Write(StyleSheet now, StyleSheet was)
    {
        var root = XmlParser.Parse(edit.Part.Text);
        var read = new PropsReader(edit.Part, new PropPool());
        if (now.DefaultPara != was.DefaultPara || now.DefaultRun != was.DefaultRun)
        {
            var xml = edit.Made("<w:docDefaults><w:rPrDefault>" + _props.Run(now.DefaultRun) + "</w:rPrDefault><w:pPrDefault>" + _props.Para(now.DefaultPara) + "</w:pPrDefault></w:docDefaults>");
            if (root.Child("w:docDefaults") is { } d) edit.Replace(d.Start, d.End, xml);
            else edit.Insert(edit.Part.RootTagEnd, xml);
        }
        var done = new HashSet<string>(StringComparer.Ordinal);
        foreach (var e in root.ChildrenNamed("w:style"))
        {
            if (e["w:styleId"] is not { } id || !done.Add(id)) continue;
            if (now.Get(id) is not { } s) edit.Remove(e);
            else if (s.Raw is null) edit.Replace(e.Start, e.End, Style(s, e, WordReader.ReadStyle(e, read)));
        }
        foreach (var s in now.All)
            if (done.Add(s.Id)) edit.Append(Style(s, null, null));
    }

    private string Style(Style s, XElem? e, Style? was)
    {
        var parts = new List<(int Place, string Xml)>();
        if (e is not null)
            foreach (var c in e.Children)
                if (!Known(c.Name)) parts.Add((Array.IndexOf(Order, c.Name) is >= 0 and var i ? i : Order.Length, edit.Part.Text[c.Start..c.End]));
        Put("w:name", was is not null && was.Name == s.Name, () => Val("name", s.Name));
        Put("w:basedOn", was is not null && was.BasedOn == s.BasedOn, () => Val("basedOn", s.BasedOn));
        Put("w:next", was is not null && was.Next == s.Next, () => Val("next", s.Next));
        Put("w:link", was is not null && was.Link == s.Link, () => Val("link", s.Link));
        Put("w:hidden", was is not null && was.Hidden == s.Hidden, () => s.Hidden ? "<w:hidden/>" : "");
        Put("w:uiPriority", was is not null && was.Priority == s.Priority, () => s.Priority == 99 && was is null ? "" : string.Create(CultureInfo.InvariantCulture,
            $"<w:uiPriority w:val=\"{s.Priority}\"/>"));
        Put("w:semiHidden", was is not null && was.SemiHidden == s.SemiHidden, () => s.SemiHidden ? "<w:semiHidden/>" : "");
        Put("w:qFormat", was is not null && was.Quick == s.Quick, () => s.Quick ? "<w:qFormat/>" : "");
        Put("w:pPr", was is not null && was.Para == s.Para, () => _props.Para(s.Para));
        Put("w:rPr", was is not null && was.Run == s.Run, () => _props.Run(s.Run));
        if (s.TableParts is { } tp)
        {
            var whole = tp.GetValueOrDefault(TablePart.WholeTable);
            var wasWhole = was?.TableParts?.GetValueOrDefault(TablePart.WholeTable);
            Put("w:tblPr", wasWhole is not null && wasWhole.Table == whole?.Table, () => whole is null || whole.Table == TableProps.Empty ? "" : _props.Table(whole.Table));
            Put("w:trPr", wasWhole is not null && wasWhole.Row == whole?.Row, () => whole is null ? "" : _props.Row(whole.Row));
            Put("w:tcPr", wasWhole is not null && wasWhole.Cell == whole?.Cell, () => whole is null ? "" : _props.Cell(whole.Cell));
            var same = was?.TableParts is { } wp && wp.Count == tp.Count && tp.All(p => p.Key == TablePart.WholeTable || (wp.TryGetValue(p.Key, out var o) && o == p.Value));
            if (same) foreach (var c in e!.ChildrenNamed("w:tblStylePr")) parts.Add((Array.IndexOf(Order, c.Name), edit.Part.Text[c.Start..c.End]));
            else
                foreach (var (which, f) in tp.OrderBy(p => p.Key))
                    if (which != TablePart.WholeTable) parts.Add((Array.IndexOf(Order, "w:tblStylePr"), Part(which, f)));
        }
        var sb = new StringBuilder();
        if (e is not null) sb.Append(edit.Part.Text, e.Start, e.ContentStart - e.Start);
        else
        {
            sb.Append("<w:style w:type=\"").Append(s.Kind switch { StyleKind.Character => "character", StyleKind.Table => "table", StyleKind.Numbering => "numbering", _ => "paragraph" }).Append('"');
            if (s.IsDefault) sb.Append(" w:default=\"1\"");
            if (s.Custom) sb.Append(" w:customStyle=\"1\"");
            sb.Append(" w:styleId=\"").Append(XmlText.Attr(s.Id)).Append("\">");
        }
        foreach (var p in parts.OrderBy(p => p.Place)) sb.Append(p.Xml);
        if (e is not null && e.ContentEnd < e.End) sb.Append(edit.Part.Text, e.ContentEnd, e.End - e.ContentEnd);
        else sb.Append("</w:style>");
        return e is null ? edit.Made(sb.ToString()) : sb.ToString();

        void Put(string name, bool same, Func<string> make)
        {
            var old = e?.Child(name);
            var xml = same ? old is null ? "" : edit.Part.Text[old.Start..old.End] : edit.Made(make());
            if (xml.Length > 0) parts.Add((Array.IndexOf(Order, name), xml));
        }
    }

    private static bool Known(string name) =>
        name is "w:name" or "w:basedOn" or "w:next" or "w:link" or "w:hidden" or "w:uiPriority" or "w:semiHidden" or "w:qFormat" or "w:pPr" or "w:rPr" or "w:tblPr"
        or "w:trPr" or "w:tcPr" or "w:tblStylePr";

    private static string Val(string name, string? v) => v is null ? "" : "<w:" + name + " w:val=\"" + XmlText.Attr(v) + "\"/>";

    private string Part(TablePart which, TablePartFormat f)
    {
        var type = which switch
        {
            TablePart.Band1Columns => "band1Vert", TablePart.Band2Columns => "band2Vert", TablePart.Band1Rows => "band1Horz", TablePart.Band2Rows => "band2Horz", TablePart.FirstColumn => "firstCol",
            TablePart.LastColumn => "lastCol", TablePart.FirstRow => "firstRow", TablePart.LastRow => "lastRow", TablePart.TopLeft => "nwCell", TablePart.TopRight => "neCell",
            TablePart.BottomLeft => "swCell", TablePart.BottomRight => "seCell", _ => "wholeTable",
        };
        return edit.Made("<w:tblStylePr w:type=\"" + type + "\">" + _props.Para(f.Para) + _props.Run(f.Run) + (f.Table == TableProps.Empty ? "" : _props.Table(f.Table)) + _props.Row(f.Row)
            + _props.Cell(f.Cell)
            + "</w:tblStylePr>");
    }
}

/// <summary>Writes new lists and definitions into numbering.xml, in the order Word insists on (definitions before lists).</summary>
internal sealed class NumberingWriter(PartEdit edit, bool strict)
{
    private readonly PropsWriter _props = new(strict);

    public void Write(Numbering now, IReadOnlySet<int> usedLists)
    {
        var root = XmlParser.Parse(edit.Part.Text);
        // lists made here that nothing uses (tried out and undone) do not go into the file
        var lists = now.Lists.Values.Where(l => l.Raw is not null || usedLists.Contains(l.Id)).OrderBy(l => l.Id).ToList();
        var usedDefinitions = lists.Select(l => l.AbstractId).ToHashSet();
        var definitions = now.Definitions.Values.Where(a => a.Raw is not null || usedDefinitions.Contains(a.Id)).OrderBy(a => a.Id).ToDictionary(a => a.Id);
        var firstNum = root.Child("w:num")?.Start ?? root.Child("w:numIdMacAtCleanup")?.Start ?? edit.Part.RootContentEnd;
        var lastNum = root.Child("w:numIdMacAtCleanup")?.Start ?? edit.Part.RootContentEnd;
        foreach (var e in root.ChildrenNamed("w:abstractNum"))
        {
            var id = e.Int("w:abstractNumId") ?? 0;
            if (!definitions.Remove(id, out var a)) edit.Remove(e);
            else if (a.Raw is null) edit.Replace(e.Start, e.End, edit.Made(Definition(a)));
        }
        foreach (var a in definitions.Values) edit.Insert(firstNum, edit.Made(Definition(a)));
        var have = lists.ToDictionary(l => l.Id);
        foreach (var e in root.ChildrenNamed("w:num"))
        {
            var id = e.Int("w:numId") ?? 0;
            if (!have.Remove(id, out var l)) edit.Remove(e);
            else if (l.Raw is null) edit.Replace(e.Start, e.End, edit.Made(List(l)));
        }
        foreach (var l in have.Values) edit.Insert(lastNum, edit.Made(List(l)));
    }

    private string Definition(AbstractList a)
    {
        var sb = new StringBuilder();
        // two definitions must not share this number: Word would take them for one list when pasting
        var id = unchecked((uint)(a.Id + 1) * 2654435761u) & 0x7FFFFFFF;
        sb.Append(CultureInfo.InvariantCulture,
            $"<w:abstractNum w:abstractNumId=\"{a.Id}\"><w:nsid w:val=\"{id:X8}\"/><w:multiLevelType w:val=\"{a.MultiLevel ?? "hybridMultilevel"}\"/><w:tmpl w:val=\"{id ^ 0x5A5A5A5A:X8}\"/>");
        if (a.StyleLink is not null) sb.Append("<w:styleLink w:val=\"").Append(XmlText.Attr(a.StyleLink)).Append("\"/>");
        if (a.NumStyleLink is not null) sb.Append("<w:numStyleLink w:val=\"").Append(XmlText.Attr(a.NumStyleLink)).Append("\"/>");
        foreach (var l in a.Levels.OrderBy(l => l.Index)) sb.Append(Level(l));
        return sb.Append("</w:abstractNum>").ToString();
    }

    private string Level(NumberLevel l)
    {
        if (l.Raw is not null) return l.Raw;
        var sb = new StringBuilder();
        sb.Append(CultureInfo.InvariantCulture, $"<w:lvl w:ilvl=\"{l.Index}\"><w:start w:val=\"{l.Start}\"/><w:numFmt w:val=\"{XmlText.Attr(l.Format)}\"/>");
        if (l.Restart is { } r) sb.Append(CultureInfo.InvariantCulture, $"<w:lvlRestart w:val=\"{r}\"/>");
        if (l.ParagraphStyle is not null) sb.Append("<w:pStyle w:val=\"").Append(XmlText.Attr(l.ParagraphStyle)).Append("\"/>");
        if (l.Legal) sb.Append("<w:isLgl/>");
        if (l.Suffix != "tab") sb.Append("<w:suff w:val=\"").Append(XmlText.Attr(l.Suffix)).Append("\"/>");
        sb.Append("<w:lvlText w:val=\"").Append(XmlText.Attr(l.Text)).Append("\"/>");
        if (l.PictureBullet is { } pb) sb.Append(CultureInfo.InvariantCulture, $"<w:lvlPicBulletId w:val=\"{pb}\"/>");
        sb.Append("<w:lvlJc w:val=\"").Append(l.Align switch { ParaAlign.Center => "center", ParaAlign.Right => strict ? "end" : "right", _ => strict ? "start" : "left" }).Append("\"/>");
        return sb.Append(_props.Para(l.Para)).Append(_props.Run(l.Run)).Append("</w:lvl>").ToString();
    }

    private string List(ListInstance l)
    {
        var sb = new StringBuilder();
        sb.Append(CultureInfo.InvariantCulture, $"<w:num w:numId=\"{l.Id}\"><w:abstractNumId w:val=\"{l.AbstractId}\"/>");
        foreach (var i in l.StartOverrides.Keys.Union(l.LevelOverrides.Keys).Order())
        {
            sb.Append(CultureInfo.InvariantCulture, $"<w:lvlOverride w:ilvl=\"{i}\">");
            if (l.StartOverrides.TryGetValue(i, out var s)) sb.Append(CultureInfo.InvariantCulture, $"<w:startOverride w:val=\"{s}\"/>");
            if (l.LevelOverrides.TryGetValue(i, out var o)) sb.Append(Level(o));
            sb.Append("</w:lvlOverride>");
        }
        return sb.Append("</w:num>").ToString();
    }
}

/// <summary>Writes the settings this app changes into settings.xml, each at its place in the schema's order.</summary>
internal static class SettingsWriter
{
    private static readonly string[] Order =
    [
        "writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime", "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
        "printFractionalCharacterWidth", "printFormsData", "embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts", "saveFormsData", "mirrorMargins", "alignBordersAndEdges",
        "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter", "gutterAtTop", "hideSpellingErrors", "hideGrammaticalErrors", "activeWritingStyle", "proofState", "formsDesign",
        "attachedTemplate", "linkStyles", "stylePaneFormatFilter", "stylePaneSortMethod", "documentType", "mailMerge", "revisionView", "trackRevisions", "doNotTrackMoves",
        "doNotTrackFormatting", "documentProtection", "autoFormatOverride", "styleLockTheme", "styleLockQFSet", "defaultTabStop", "autoHyphenation", "consecutiveHyphenLimit",
        "hyphenationZone", "doNotHyphenateCaps", "showEnvelope", "summaryLength", "clickAndTypeStyle", "defaultTableStyle", "evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting",
        "bookFoldPrintingSheets", "drawingGridHorizontalSpacing", "drawingGridVerticalSpacing", "displayHorizontalDrawingGridEvery", "displayVerticalDrawingGridEvery",
        "doNotUseMarginsForDrawingGridOrigin", "drawingGridHorizontalOrigin", "drawingGridVerticalOrigin", "doNotShadeFormData", "noPunctuationKerning", "characterSpacingControl",
        "printTwoOnOne", "strictFirstAndLastChars", "noLineBreaksAfter", "noLineBreaksBefore", "savePreviewPicture", "doNotValidateAgainstSchema", "saveInvalidXml", "ignoreMixedContent",
        "alwaysShowPlaceholderText", "doNotDemarcateInvalidXml", "saveXmlDataOnly", "useXSLTWhenSaving", "saveThroughXslt", "showXMLTags", "alwaysMergeEmptyNamespace", "updateFields",
        "hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids",
    ];

    public static void Write(PartEdit edit, DocSettings now, DocSettings was, bool pageColor)
    {
        var root = XmlParser.Parse(edit.Part.Text);
        Flag("evenAndOddHeaders", now.EvenAndOddHeaders, was.EvenAndOddHeaders);
        Flag("mirrorMargins", now.MirrorMargins, was.MirrorMargins);
        Flag("gutterAtTop", now.GutterAtTop, was.GutterAtTop);
        Flag("autoHyphenation", now.AutoHyphenation, was.AutoHyphenation);
        // new ones land in front of the same neighbor: in the order of the schema
        if (now.ConsecutiveHyphenLimit != was.ConsecutiveHyphenLimit) Put("consecutiveHyphenLimit", now.ConsecutiveHyphenLimit == 0 ? "" : string.Create(CultureInfo.InvariantCulture, $"<w:consecutiveHyphenLimit w:val=\"{now.ConsecutiveHyphenLimit}\"/>"));
        if (now.HyphenationZone != was.HyphenationZone) Put("hyphenationZone", string.Create(CultureInfo.InvariantCulture, $"<w:hyphenationZone w:val=\"{now.HyphenationZone}\"/>"));
        Flag("doNotHyphenateCaps", now.DoNotHyphenateCaps, was.DoNotHyphenateCaps);
        Flag("trackRevisions", now.TrackChanges, was.TrackChanges);
        if (pageColor && root.OnOff("w:displayBackgroundShape") != true) Put("displayBackgroundShape", "<w:displayBackgroundShape/>");
        if (now.DefaultTab != was.DefaultTab) Put("defaultTabStop", string.Create(CultureInfo.InvariantCulture, $"<w:defaultTabStop w:val=\"{now.DefaultTab}\"/>"));
        if (now.FootnotePr != was.FootnotePr) Put("footnotePr", now.FootnotePr ?? "");
        if (now.EndnotePr != was.EndnotePr) Put("endnotePr", now.EndnotePr ?? "");

        void Flag(string name, bool v, bool old)
        {
            if (v != old) Put(name, v ? "<w:" + name + "/>" : "");
        }

        void Put(string name, string xml)
        {
            xml = edit.Made(xml);
            if (root.Child("w:" + name) is { } e)
            {
                edit.Replace(e.Start, e.End, xml);
                return;
            }
            var place = Array.IndexOf(Order, name);
            var next = root.Children.FirstOrDefault(c => Array.IndexOf(Order, c.Local) is var i && (i < 0 || i > place));
            if (xml.Length > 0) edit.Insert(next?.Start ?? edit.Part.RootContentEnd, xml);
        }
    }
}
