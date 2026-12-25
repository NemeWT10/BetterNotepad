using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Reading;

/// <summary>Reads a docx package into a <see cref="WordDocument"/>. No layout, no pictures decoded: fast enough to do before the first page shows.</summary>
public static class WordReader
{
    public static WordDocument Read(OfficePackage package)
    {
        var main = package.MainPart;
        if (!main.StartsWith("word/", StringComparison.OrdinalIgnoreCase) && !package.ContentTypeOf(main).Contains("wordprocessingml", StringComparison.Ordinal))
            throw new InvalidDataException("This is not a Word document.");
        var pool = new PropPool();
        var theme = Theme.Load(package, main);
        var numbering = package.PartByKind(main, "numbering") is { } np ? ReadNumbering(new PartText(package.ReadText(np)), pool, np) : Numbering.Empty;
        var styles = ReadStyles(package.PartByKind(main, "styles") is { } sp ? new PartText(package.ReadText(sp)) : null, pool, numbering, theme);
        var settings = package.PartByKind(main, "settings") is { } st ? ReadSettings(new PartText(package.ReadText(st))) : DocSettings.Default;

        var text = package.ReadText(main);
        var parser = new XmlParser(text);
        parser.EnterRoot();
        var reader = new StoryReader(text, pool);
        SourceSpan bodySpan = default, sectionSpan = default, backgroundSpan = default;
        var blocks = ImmutableArray.CreateBuilder<Block>();
        var last = new SectionProps();
        WColor? background = null;
        while (parser.PeekChild() is { } name)
        {
            if (name != "w:body")
            {
                var other = parser.NextChild()!;
                if (other.Name == "w:background")
                {
                    background = PropsReader.Color(other, "w:color");
                    backgroundSpan = new SourceSpan(other.Start, other.End);
                }
                continue;
            }
            parser.EnterChild(out var empty);
            if (empty) continue;
            var inside = parser.Position;
            var some = new List<Block>();
            while (parser.NextChild() is { } e)
            {
                if (e.Name == "w:sectPr")
                {
                    last = reader.Props.Section(e);
                    sectionSpan = new SourceSpan(e.Start, e.End);
                    continue;
                }
                some.Clear();
                reader.Read(e, some);
                blocks.AddRange(some);
            }
            bodySpan = new SourceSpan(inside, text.LastIndexOf("</", parser.Position - 1, StringComparison.Ordinal));
        }
        if (blocks.Count == 0 || blocks[^1] is not Paragraph) blocks.Add(new Paragraph { Text = "", Runs = [], Implied = true });

        var stories = ImmutableDictionary.CreateBuilder<StoryId, Story>();
        foreach (var rel in package.RelsOf(main))
        {
            if (rel.External || !package.Exists(rel.Target)) continue;
            switch (rel.Kind)
            {
                case "header" or "footer":
                    var id = new StoryId(rel.Kind == "header" ? StoryKind.Header : StoryKind.Footer, rel.Id);
                    stories[id] = ReadWhole(package, rel.Target, id, pool);
                    break;
                case "footnotes": ReadNotes(package, rel.Target, StoryKind.Footnote, "w:footnote", stories, pool); break;
                case "endnotes": ReadNotes(package, rel.Target, StoryKind.Endnote, "w:endnote", stories, pool); break;
            }
        }
        var comments = package.PartByKind(main, "comments") is { } cp ? ReadComments(package, main, cp, stories, pool) : ImmutableDictionary<int, CommentInfo>.Empty;

        var origin = new DocumentOrigin { Body = bodySpan, LastSection = sectionSpan, Background = backgroundSpan };
        return origin.Document = new WordDocument
        {
            Origin = origin,
            Body = new Story { Id = StoryId.Body, Part = main, Blocks = blocks.ToImmutable() }, LastSection = last, Stories = stories.ToImmutable(), Comments = comments,
            Styles = styles, Numbering = numbering, Settings = settings, Theme = theme, Background = background, Part = main,
        };
    }

    private static Story ReadWhole(OfficePackage package, string part, StoryId id, PropPool pool)
    {
        var text = package.ReadText(part);
        var blocks = new StoryReader(text, pool).ReadAll(XmlParser.Parse(text));
        if (blocks.Count == 0 || blocks[^1] is not Paragraph) blocks.Add(new Paragraph { Text = "", Runs = [], Implied = true });
        return new Story { Id = id, Part = part, Blocks = [.. blocks] };
    }

    private static void ReadNotes(OfficePackage package, string part, StoryKind kind, string element, ImmutableDictionary<StoryId, Story>.Builder into, PropPool pool)
    {
        var text = package.ReadText(part);
        var reader = new StoryReader(text, pool);
        foreach (var n in XmlParser.Parse(text).ChildrenNamed(element))
        {
            var blocks = reader.ReadAll(n);
            if (blocks.Count == 0 || blocks[^1] is not Paragraph) blocks.Add(new Paragraph { Text = "", Runs = [], Implied = true });
            var id = new StoryId(kind, n["w:id"] ?? "0");
            into[id] = new Story { Id = id, Part = part, Blocks = [.. blocks], Source = new SourceSpan(n.Start, n.End), NoteType = n["w:type"] is "normal" ? null : n["w:type"] };
        }
    }

    private static ImmutableDictionary<int, CommentInfo> ReadComments(OfficePackage package, string main, string part, ImmutableDictionary<StoryId, Story>.Builder into, PropPool pool)
    {
        var text = package.ReadText(part);
        var reader = new StoryReader(text, pool);
        // commentsExtended.xml: which comment answers which and which are resolved, by the id of the comment's last paragraph
        var extended = new Dictionary<string, (string? Parent, bool Done)>(StringComparer.OrdinalIgnoreCase);
        if (package.PartByKind(main, "commentsExtended") is { } xp && package.ReadXml(xp) is { } xr)
            foreach (var x in xr.ChildrenNamed("w15:commentEx"))
                if (x["w15:paraId"] is { } pid) extended[pid] = (x["w15:paraIdParent"], x.Bool("w15:done") ?? false);
        var byPara = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var list = new List<(CommentInfo Info, string? Para)>();
        foreach (var c in XmlParser.Parse(text).ChildrenNamed("w:comment"))
        {
            var blocks = reader.ReadAll(c);
            if (blocks.Count == 0 || blocks[^1] is not Paragraph) blocks.Add(new Paragraph { Text = "", Runs = [], Implied = true });
            var id = c.Int("w:id") ?? 0;
            into[StoryId.Comment(id)] = new Story { Id = StoryId.Comment(id), Part = part, Blocks = [.. blocks], Source = new SourceSpan(c.Start, c.End) };
            var para = c.ChildrenNamed("w:p").LastOrDefault()?["w14:paraId"];
            if (para is not null) byPara[para] = id;
            DateTime? date = DateTime.TryParse(c["w:date"], CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out var d) ? d : null;
            list.Add((new CommentInfo(id, c["w:author"] ?? "", c["w:initials"] ?? "", date), para));
        }
        return list.Select(x => x.Para is not null && extended.TryGetValue(x.Para, out var ex)
            ? x.Info with { Resolved = ex.Done, ReplyTo = ex.Parent is not null && byPara.TryGetValue(ex.Parent, out var parent) ? parent : null }
            : x.Info).GroupBy(i => i.Id).ToImmutableDictionary(g => g.Key, g => g.First());
    }

    // ───────────── styles ─────────────

    internal static StyleSheet ReadStyles(PartText? part, PropPool pool, Numbering numbering, Theme theme)
    {
        if (part is null) return new StyleSheet([], ParaProps.Empty, RunProps.Empty, numbering, theme);
        var props = new PropsReader(part, pool);
        var root = XmlParser.Parse(part.Text);
        var defaults = root.Child("w:docDefaults");
        return new StyleSheet(root.ChildrenNamed("w:style").Select(s => ReadStyle(s, props)).OfType<Style>(), props.Para(defaults?.Path("w:pPrDefault", "w:pPr")),
            props.Run(defaults?.Path("w:rPrDefault", "w:rPr")), numbering, theme);
    }

    /// <summary>One w:style; null when it has no id.</summary>
    internal static Style? ReadStyle(XElem s, PropsReader props)
    {
        if (s["w:styleId"] is not { } id) return null;
        var kind = s["w:type"] switch { "character" => StyleKind.Character, "table" => StyleKind.Table, "numbering" => StyleKind.Numbering, _ => StyleKind.Paragraph };
        Dictionary<TablePart, TablePartFormat>? parts = null;
        if (kind == StyleKind.Table)
        {
            parts = new Dictionary<TablePart, TablePartFormat> { [TablePart.WholeTable] = Part(s) with { Para = ParaProps.Empty, Run = RunProps.Empty } };
            foreach (var t in s.ChildrenNamed("w:tblStylePr"))
                if (PartOf(t["w:type"]) is { } which) parts[which] = Part(t);
        }
        return new Style
        {
            Id = id, Kind = kind, Name = s.Val("w:name") ?? id, BasedOn = s.Val("w:basedOn"), Next = s.Val("w:next"), Link = s.Val("w:link"), IsDefault = s.Bool("w:default") ?? false,
            Para = props.Para(s.Child("w:pPr")), Run = props.Run(s.Child("w:rPr")), TableParts = parts, Priority = s.IntVal("w:uiPriority") ?? 99,
            Hidden = s.OnOff("w:hidden") ?? false, SemiHidden = s.OnOff("w:semiHidden") ?? false, Quick = s.OnOff("w:qFormat") ?? false, Custom = s.Bool("w:customStyle") ?? false,
            Raw = props.Raw(s),
        };

        TablePartFormat Part(XElem e) => new(props.Para(e.Child("w:pPr")), props.Run(e.Child("w:rPr")), props.Table(e.Child("w:tblPr")), props.Row(e.Child("w:trPr")), props.Cell(e.Child("w:tcPr")));

        static TablePart? PartOf(string? v) => v switch
        {
            "wholeTable" => TablePart.WholeTable, "band1Vert" => TablePart.Band1Columns, "band2Vert" => TablePart.Band2Columns, "band1Horz" => TablePart.Band1Rows, "band2Horz" => TablePart.Band2Rows,
            "firstCol" => TablePart.FirstColumn, "lastCol" => TablePart.LastColumn, "firstRow" => TablePart.FirstRow, "lastRow" => TablePart.LastRow,
            "nwCell" => TablePart.TopLeft, "neCell" => TablePart.TopRight, "swCell" => TablePart.BottomLeft, "seCell" => TablePart.BottomRight, _ => null,
        };
    }

    // ───────────── lists ─────────────

    internal static Numbering ReadNumbering(PartText part, PropPool pool, string name = "word/numbering.xml")
    {
        var props = new PropsReader(part, pool);
        var root = XmlParser.Parse(part.Text);
        var definitions = new List<AbstractList>();
        var lists = new List<ListInstance>();
        foreach (var a in root.ChildrenNamed("w:abstractNum"))
            definitions.Add(new AbstractList(a.Int("w:abstractNumId") ?? 0, [.. a.ChildrenNamed("w:lvl").Select(Level)], a.Val("w:multiLevelType"), a.Val("w:styleLink"), a.Val("w:numStyleLink"), props.Raw(a)));
        foreach (var n in root.ChildrenNamed("w:num"))
        {
            var starts = new Dictionary<int, int>();
            var levels = new Dictionary<int, NumberLevel>();
            foreach (var o in n.ChildrenNamed("w:lvlOverride"))
            {
                var i = o.Int("w:ilvl") ?? 0;
                if (o.IntVal("w:startOverride") is { } s) starts[i] = s;
                if (o.Child("w:lvl") is { } l) levels[i] = Level(l);
            }
            lists.Add(new ListInstance(n.Int("w:numId") ?? 0, n.IntVal("w:abstractNumId") ?? 0, starts, levels, props.Raw(n)));
        }
        var pictures = new Dictionary<int, DrawingObject>();
        foreach (var b in root.ChildrenNamed("w:numPicBullet"))
            if (b.Int("w:numPicBulletId") is { } id && b.Children.FirstOrDefault(c => c.Name is "w:pict" or "w:drawing") is { } picture) pictures[id] = new DrawingObject { Raw = props.Raw(picture) };
        return new Numbering(definitions, lists) { Pictures = pictures, Part = name };

        NumberLevel Level(XElem l) => new()
        {
            Index = l.Int("w:ilvl") ?? 0, Start = l.IntVal("w:start") ?? 0, Format = (l.Child("w:numFmt") ?? l.Path("mc:AlternateContent", "mc:Fallback", "w:numFmt"))?["w:val"] ?? "decimal",
            Text = l.Val("w:lvlText") ?? "", Align = PropsReader.Align(l.Val("w:lvlJc")), Suffix = l.Val("w:suff") ?? "tab", Legal = l.OnOff("w:isLgl") ?? false, Restart = l.IntVal("w:lvlRestart"),
            ParagraphStyle = l.Val("w:pStyle"), Para = props.Para(l.Child("w:pPr")), Run = props.Run(l.Child("w:rPr")), PictureBullet = l.IntVal("w:lvlPicBulletId"), Raw = props.Raw(l),
        };
    }

    // ───────────── settings ─────────────

    internal static DocSettings ReadSettings(PartText part)
    {
        var r = XmlParser.Parse(part.Text);
        var compat = r.Child("w:compat");
        var mode = Compat("compatibilityMode")?.Int("w:val") ?? 12;
        return new DocSettings
        {
            EvenAndOddHeaders = r.OnOff("w:evenAndOddHeaders") ?? false, MirrorMargins = r.OnOff("w:mirrorMargins") ?? false, GutterAtTop = r.OnOff("w:gutterAtTop") ?? false,
            DefaultTab = r.IntVal("w:defaultTabStop") is > 0 and var t ? t : 720, AutoHyphenation = r.OnOff("w:autoHyphenation") ?? false, HyphenationZone = r.IntVal("w:hyphenationZone") ?? 425,
            ConsecutiveHyphenLimit = Math.Max(0, r.IntVal("w:consecutiveHyphenLimit") ?? 0), DoNotHyphenateCaps = r.OnOff("w:doNotHyphenateCaps") ?? false,
            Compatibility = mode,
            PageEndHyphens = mode < 15 || Compat("allowHyphenationAtTrackBottom")?.Bool("w:val") == true ? PageEndHyphens.Stay
                : Compat("useWord2013TrackBottomHyphenation")?.Bool("w:val") == false ? PageEndHyphens.WordMoves : PageEndHyphens.LineMoves,
            CompatFlags = compat is null ? [] : [.. compat.Children.Where(c => c.Name != "w:compatSetting" && (c.Bool("w:val") ?? true)).Select(c => c.Local),
                .. compat.ChildrenNamed("w:compatSetting").Where(c => c.Bool("w:val") == true && c["w:name"] is not null).Select(c => c["w:name"]!)],
            DecimalSymbol = r.Val("w:decimalSymbol") ?? ".", ListSeparator = r.Val("w:listSeparator") ?? ",",
            FootnotePr = Raw(r.Child("w:footnotePr")), EndnotePr = Raw(r.Child("w:endnotePr")), TrackChanges = r.OnOff("w:trackRevisions") ?? false,
            Protection = r.Child("w:documentProtection") is { } p && p.Bool("w:enforcement") == true ? p["w:edit"] : null,
        };

        string? Raw(XElem? e) => e is null ? null : part.Cut(e);

        XElem? Compat(string name) => compat?.ChildrenNamed("w:compatSetting").FirstOrDefault(c => c["w:name"] == name);
    }
}
