using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>A placeholder of a layout or master. Without a box it takes the place of the one it follows.</summary>
public sealed record Holder(string Type, uint? Idx, string Pl, string En, (double X, double Y, double W, double H)? Box = null)
{
    public string? Size { get; init; }

    public bool Vertical { get; init; }

    public string BodyPr { get; init; } = "<a:bodyPr/>";

    public string List { get; init; } = "<a:lstStyle/>";

    /// <summary>Own prompt text ("Click to add …"); null = the usual one.</summary>
    public string? Prompt { get; init; }

    public string Look { get; init; } = "";

    public string Ph => $"<p:ph{(Type is "" ? "" : $" type=\"{Type}\"")}{(Vertical ? " orient=\"vert\"" : "")}{(Size is null ? "" : $" sz=\"{Size}\"")}{(Idx is null ? "" : $" idx=\"{Idx}\"")}{(Prompt is null ? "" : " hasCustomPrompt=\"1\"")}/>";
}

/// <summary>One slide layout.</summary>
public sealed record LayoutSpec(string? Type, string Pl, string En, params Holder[] Holders)
{
    /// <summary>Shapes only this layout has, drawn under its placeholders.</summary>
    public Action<ShapeTree>? Decor { get; init; }

    public Func<ShapeTree, string>? Background { get; init; }

    public bool HideMasterShapes { get; init; }

    /// <summary>a:overrideClrMapping for this layout.</summary>
    public string? ColorMap { get; init; }

    public string Transition { get; init; } = "";

    /// <summary>Leaves out the date, footer and number.</summary>
    public bool NoFooter { get; init; }
}

/// <summary>A slide master with its theme, text styles and layouts.</summary>
public sealed record MasterSpec
{
    public ThemeSpec Theme { get; init; } = ThemeSpec.Office2013;

    public string Background { get; init; } = "<p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg>";

    /// <summary>Background that needs a picture of the master part.</summary>
    public Func<ShapeTree, string>? BackgroundWith { get; init; }

    public string ColorMap { get; init; } = Light;

    public Action<ShapeTree>? Decor { get; init; }

    public double TitleSize { get; init; } = 44;

    public string TitleAttrs { get; init; } = "algn=\"l\"";

    public string TitleRun { get; init; } = "";

    public string TitleColor { get; init; } = "tx1";

    public string TitleAnchor { get; init; } = "ctr";

    public double[] BodySizes { get; init; } = [28, 24, 20, 18, 18];

    public string BodyColor { get; init; } = "tx1";

    /// <summary>Bullets of the five levels: "Arial|•"; a third part is the color.</summary>
    public string[] Bullets { get; init; } = ["Arial|•", "Arial|•", "Arial|•", "Arial|•", "Arial|•"];

    public double LineSpacing { get; init; } = 90;

    /// <summary>The place of the title and the body on the slide, null = the usual one.</summary>
    public (double X, double Y, double W, double H)? TitleBox { get; init; }

    public (double X, double Y, double W, double H)? BodyBox { get; init; }

    public LayoutSpec[]? Layouts { get; init; }

    public bool Preserve { get; init; }

    /// <summary>Text styles of 2007: percent spacing before, dashes as bullets, a centered title.</summary>
    public bool Old { get; init; }

    public const string Light = "bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"";
    public const string Dark = "bg1=\"dk1\" tx1=\"lt1\" bg2=\"dk2\" tx2=\"lt2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"";
}

/// <summary>Writes masters and layouts, with the placeholders in the places PowerPoint gives them (scaled to the slide size).</summary>
public static class MasterXml
{
    public const string TreeHead = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>";

    private static string FiveLevels(bool pl) => Txt.P(pl ? "Kliknij, aby edytować style wzorca tekstu" : "Click to edit Master text styles") + Txt.P(pl ? "Drugi poziom" : "Second level", 1) + Txt.P(pl ? "Trzeci poziom" : "Third level", 2) + Txt.P(pl ? "Czwarty poziom" : "Fourth level", 3) + Txt.P(pl ? "Piąty poziom" : "Fifth level", 4);

    private static string NoBullets(params double[] sizes) => "<a:lstStyle>" + string.Concat(Enumerable.Range(1, 9).Select(i => $"<a:lvl{i}pPr marL=\"{(i - 1) * 457200}\" indent=\"0\"><a:buNone/><a:defRPr sz=\"{(int)(sizes[Math.Min(i, sizes.Length) - 1] * 100)}\"/></a:lvl{i}pPr>")) + "</a:lstStyle>";

    /// <summary>The eleven layouts of a new presentation. Boxes are those of a 960 × 540 pt slide, scaled to other sizes.</summary>
    public static LayoutSpec[] Usual(double width, double height)
    {
        double sx = width / 960, sy = height / 540;
        (double, double, double, double) B(long x, long y, long w, long h) => (x / 12700.0 * sx, y / 12700.0 * sy, w / 12700.0 * sx, h / 12700.0 * sy);
        Holder Title(string bodyPr = "<a:bodyPr/>") => new("title", null, "Tytuł", "Title") { BodyPr = bodyPr };
        var centered = "<a:lstStyle>" + string.Concat(Enumerable.Range(1, 9).Select(i => $"<a:lvl{i}pPr marL=\"{(i - 1) * 457200}\" indent=\"0\" algn=\"ctr\"><a:buNone/><a:defRPr sz=\"{(i == 1 ? 2400 : i == 2 ? 2000 : i == 3 ? 1800 : 1600)}\"/></a:lvl{i}pPr>")) + "</a:lstStyle>";
        var bold = "<a:lstStyle>" + string.Concat(Enumerable.Range(1, 9).Select(i => $"<a:lvl{i}pPr marL=\"{(i - 1) * 457200}\" indent=\"0\"><a:buNone/><a:defRPr sz=\"{(i == 1 ? 2400 : i == 2 ? 2000 : i == 3 ? 1800 : 1600)}\" b=\"1\"/></a:lvl{i}pPr>")) + "</a:lstStyle>";
        var gray = "<a:lstStyle>" + string.Concat(Enumerable.Range(1, 9).Select(i => $"<a:lvl{i}pPr marL=\"{(i - 1) * 457200}\" indent=\"0\"><a:buNone/><a:defRPr sz=\"{(i == 1 ? 2400 : i == 2 ? 2000 : i == 3 ? 1800 : 1600)}\"><a:solidFill><a:schemeClr val=\"tx1\"><a:tint val=\"75000\"/></a:schemeClr></a:solidFill></a:defRPr></a:lvl{i}pPr>")) + "</a:lstStyle>";
        const string sixty = "<a:lstStyle><a:lvl1pPr><a:defRPr sz=\"6000\"/></a:lvl1pPr></a:lstStyle>", big = "<a:lstStyle><a:lvl1pPr algn=\"ctr\"><a:defRPr sz=\"6000\"/></a:lvl1pPr></a:lstStyle>", small = "<a:lstStyle><a:lvl1pPr><a:defRPr sz=\"3200\"/></a:lvl1pPr></a:lstStyle>";
        var larger = "<a:lstStyle>" + string.Concat(Enumerable.Range(1, 9).Select(i => $"<a:lvl{i}pPr><a:defRPr sz=\"{(i == 1 ? 3200 : i == 2 ? 2800 : i == 3 ? 2400 : 2000)}\"/></a:lvl{i}pPr>")) + "</a:lstStyle>";
        return
        [
            new("title", "Slajd tytułowy", "Title Slide",
                new Holder("ctrTitle", null, "Tytuł", "Title", B(1524000, 1122363, 9144000, 2387600)) { BodyPr = "<a:bodyPr anchor=\"b\"/>", List = big },
                new Holder("subTitle", 1, "Podtytuł", "Subtitle", B(1524000, 3602038, 9144000, 1655762)) { List = centered }),
            new("obj", "Tytuł i zawartość", "Title and Content", Title(), new Holder("", 1, "Symbol zastępczy zawartości", "Content Placeholder")),
            new("secHead", "Nagłówek sekcji", "Section Header",
                new Holder("title", null, "Tytuł", "Title", B(831850, 1709738, 10515600, 2852737)) { BodyPr = "<a:bodyPr anchor=\"b\"/>", List = sixty },
                new Holder("body", 1, "Symbol zastępczy tekstu", "Text Placeholder", B(831850, 4589463, 10515600, 1500187)) { List = gray }),
            new("twoObj", "Dwa elementy zawartości", "Two Content", Title(),
                new Holder("", 1, "Symbol zastępczy zawartości", "Content Placeholder", B(838200, 1825625, 5181600, 4351338)) { Size = "half" },
                new Holder("", 2, "Symbol zastępczy zawartości", "Content Placeholder", B(6172200, 1825625, 5181600, 4351338)) { Size = "half" }),
            new("twoTxTwoObj", "Porównanie", "Comparison",
                new Holder("title", null, "Tytuł", "Title", B(839788, 365125, 10515600, 1325563)),
                new Holder("body", 1, "Symbol zastępczy tekstu", "Text Placeholder", B(839788, 1681163, 5157787, 823912)) { BodyPr = "<a:bodyPr anchor=\"b\"/>", List = bold },
                new Holder("", 2, "Symbol zastępczy zawartości", "Content Placeholder", B(839788, 2505075, 5157787, 3684588)) { Size = "half" },
                new Holder("body", 3, "Symbol zastępczy tekstu", "Text Placeholder", B(6172200, 1681163, 5183188, 823912)) { Size = "quarter", BodyPr = "<a:bodyPr anchor=\"b\"/>", List = bold },
                new Holder("", 4, "Symbol zastępczy zawartości", "Content Placeholder", B(6172200, 2505075, 5183188, 3684588)) { Size = "quarter" }),
            new("titleOnly", "Tylko tytuł", "Title Only", Title()),
            new("blank", "Pusty", "Blank"),
            new("objTx", "Zawartość z podpisem", "Content with Caption",
                new Holder("title", null, "Tytuł", "Title", B(839788, 457200, 3932237, 1600200)) { BodyPr = "<a:bodyPr anchor=\"b\"/>", List = small },
                new Holder("", 1, "Symbol zastępczy zawartości", "Content Placeholder", B(5183188, 987425, 6172200, 4873625)) { List = larger },
                new Holder("body", 2, "Symbol zastępczy tekstu", "Text Placeholder", B(839788, 2057400, 3932237, 3811588)) { Size = "half", List = NoBullets(16, 14, 12, 10) }),
            new("picTx", "Obraz z podpisem", "Picture with Caption",
                new Holder("title", null, "Tytuł", "Title", B(839788, 457200, 3932237, 1600200)) { BodyPr = "<a:bodyPr anchor=\"b\"/>", List = small },
                new Holder("pic", 1, "Symbol zastępczy obrazu", "Picture Placeholder", B(5183188, 987425, 6172200, 4873625)) { List = NoBullets(32, 28, 24, 20) },
                new Holder("body", 2, "Symbol zastępczy tekstu", "Text Placeholder", B(839788, 2057400, 3932237, 3811588)) { Size = "half", List = NoBullets(16, 14, 12, 10) }),
            new("vertTx", "Tytuł i tekst pionowy", "Title and Vertical Text", Title(), new Holder("body", 1, "Symbol zastępczy tekstu pionowego", "Vertical Text Placeholder") { Vertical = true, BodyPr = "<a:bodyPr vert=\"eaVert\"/>" }),
            new("vertTitleAndTx", "Tytuł pionowy i tekst", "Vertical Title and Text",
                new Holder("title", null, "Tytuł pionowy", "Vertical Title", B(8724900, 365125, 2628900, 5811838)) { Vertical = true, BodyPr = "<a:bodyPr vert=\"eaVert\"/>" },
                new Holder("body", 1, "Symbol zastępczy tekstu pionowego", "Vertical Text Placeholder", B(838200, 365125, 7734300, 5811838)) { Vertical = true, BodyPr = "<a:bodyPr vert=\"eaVert\"/>" }),
        ];
    }

    private static string HolderXml(ShapeTree tree, Holder h, string text) => $"<p:sp><p:nvSpPr>{{0}}<p:cNvSpPr>{"<a:spLocks noGrp=\"1\"/>"}</p:cNvSpPr><p:nvPr>{h.Ph}</p:nvPr></p:nvSpPr><p:spPr>{(h.Box is { } b ? Xt.Xfrm(b.X, b.Y, b.W, b.H) : "")}{h.Look}</p:spPr><p:txBody>{h.BodyPr}{h.List}{text}</p:txBody></p:sp>";

    public static void AddHolder(ShapeTree tree, Holder h, bool pl, string text) =>
        tree.Add(id => HolderXml(tree, h, text).Replace("{0}", tree.CNvPr(id, $"{(pl ? h.Pl : h.En)} {id - 1}")));

    private static string DateField(Deck deck) => $"<a:p><a:fld id=\"{deck.NewGuid()}\" type=\"datetimeFigureOut\"><a:rPr lang=\"{Txt.Lang}\"/><a:t>23.12.2026</a:t></a:fld><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>";

    private static string NumberField(Deck deck) => $"<a:p><a:fld id=\"{deck.NewGuid()}\" type=\"slidenum\"><a:rPr lang=\"{Txt.Lang}\"/><a:t>‹#›</a:t></a:fld><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>";

    public static string Layout(Deck deck, LayoutSpec spec, Links links)
    {
        var pl = deck.Lang.StartsWith("pl", StringComparison.Ordinal);
        var tree = new ShapeTree(deck, links);
        spec.Decor?.Invoke(tree);
        foreach (var h in spec.Holders)
        {
            var text = h.Prompt is { } own ? Txt.P(own) : h.Type switch
            {
                "title" or "ctrTitle" => Txt.P(pl ? "Kliknij, aby edytować styl" : "Click to edit Master title style"),
                "subTitle" => Txt.P(pl ? "Kliknij, aby edytować styl wzorca podtytułu" : "Click to edit Master subtitle style"),
                "pic" => Txt.P(""),
                "body" when !h.Vertical => Txt.P(pl ? "Kliknij, aby edytować style wzorca tekstu" : "Click to edit Master text styles"),
                _ => FiveLevels(pl),
            };
            AddHolder(tree, h, pl, text);
        }
        if (!spec.NoFooter)
        {
            AddHolder(tree, new Holder("dt", 10, "Symbol zastępczy daty", "Date Placeholder") { Size = "half" }, pl, DateField(deck));
            AddHolder(tree, new Holder("ftr", 11, "Symbol zastępczy stopki", "Footer Placeholder") { Size = "quarter" }, pl, $"<a:p><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>");
            AddHolder(tree, new Holder("sldNum", 12, "Symbol zastępczy numeru slajdu", "Slide Number Placeholder") { Size = "quarter" }, pl, NumberField(deck));
        }
        var map = spec.ColorMap is null ? "<a:masterClrMapping/>" : $"<a:overrideClrMapping {spec.ColorMap}/>";
        return $"{Ns.Head}<p:sldLayout {Ns.Apr}{(spec.HideMasterShapes ? " showMasterSp=\"0\"" : "")}{(spec.Type is null ? "" : $" type=\"{spec.Type}\"")} preserve=\"1\"{(spec.Type is null ? " userDrawn=\"1\"" : "")}><p:cSld name=\"{(pl ? spec.Pl : spec.En)}\">{spec.Background?.Invoke(tree)}<p:spTree>{TreeHead}{tree.Content}</p:spTree>{deck.CreationId()}</p:cSld><p:clrMapOvr>{map}</p:clrMapOvr>{spec.Transition}</p:sldLayout>";
    }

    /// <summary>The text styles for "everything else": nine equal levels of 18 pt.</summary>
    public static string PlainLevels(string attrs = " algn=\"l\" defTabSz=\"914400\" rtl=\"0\" eaLnBrk=\"1\" latinLnBrk=\"0\" hangingPunct=\"1\"") => $"<a:defPPr><a:defRPr lang=\"{Txt.Lang}\"/></a:defPPr>" + string.Concat(Enumerable.Range(1, 9).Select(i =>
        $"<a:lvl{i}pPr marL=\"{(i - 1) * 457200}\"{attrs}><a:defRPr sz=\"1800\" kern=\"1200\"><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr></a:lvl{i}pPr>"));

    private static string TextStyles(MasterSpec m)
    {
        const string common = "defTabSz=\"914400\" rtl=\"0\" eaLnBrk=\"1\" latinLnBrk=\"0\" hangingPunct=\"1\"";
        var spacing = m.Old ? "" : $"<a:lnSpc><a:spcPct val=\"{(int)(m.LineSpacing * 1000)}\"/></a:lnSpc>";
        var sb = new StringBuilder($"<p:txStyles><p:titleStyle><a:lvl1pPr {m.TitleAttrs} {common}>{spacing}<a:spcBef><a:spcPct val=\"0\"/></a:spcBef><a:buNone/><a:defRPr sz=\"{(int)(m.TitleSize * 100)}\"{(m.TitleRun.Length > 0 ? " " + m.TitleRun : "")} kern=\"1200\">{Dml.Solid(m.TitleColor)}<a:latin typeface=\"+mj-lt\"/><a:ea typeface=\"+mj-ea\"/><a:cs typeface=\"+mj-cs\"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle>");
        int[] oldLeft = [342900, 742950, 1143000, 1600200, 2057400], oldIndent = [342900, 285750, 228600, 228600, 228600];
        for (var i = 1; i <= 9; i++)
        {
            var at = Math.Min(i, 5) - 1;
            var left = m.Old && i <= 5 ? oldLeft[at] : 228600 + (i - 1) * 457200;
            var bullet = m.Bullets[at].Split('|');
            sb.Append($"<a:lvl{i}pPr marL=\"{left}\" indent=\"-{(m.Old ? oldIndent[at] : 228600)}\" algn=\"l\" {common}>{spacing}")
                .Append(m.Old ? "<a:spcBef><a:spcPct val=\"20000\"/></a:spcBef>" : $"<a:spcBef><a:spcPts val=\"{(i == 1 ? 1000 : 500)}\"/></a:spcBef>")
                .Append(bullet.Length > 2 ? $"<a:buClr>{Dml.Clr(bullet[2])}</a:buClr>" : "")
                .Append($"<a:buFont typeface=\"{bullet[0]}\"{(bullet[0].StartsWith("Wingdings", StringComparison.Ordinal) ? " pitchFamily=\"2\" charset=\"2\"" : " panose=\"020B0604020202020204\" pitchFamily=\"34\" charset=\"0\"")}/><a:buChar char=\"{Xt.Esc(bullet[1])}\"/>")
                .Append($"<a:defRPr sz=\"{(int)(m.BodySizes[at] * 100)}\" kern=\"1200\">{Dml.Solid(m.BodyColor)}<a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr></a:lvl{i}pPr>");
        }
        return sb.Append("</p:bodyStyle><p:otherStyle>").Append(PlainLevels()).Append("</p:otherStyle></p:txStyles>").ToString();
    }

    public static string Master(Deck deck, MasterSpec m, Links links, IEnumerable<(uint Id, string Rid)> layouts)
    {
        var pl = deck.Lang.StartsWith("pl", StringComparison.Ordinal);
        double sx = deck.Width / 960, sy = deck.Height / 540;
        (double, double, double, double) B(long x, long y, long w, long h) => (x / 12700.0 * sx, y / 12700.0 * sy, w / 12700.0 * sx, h / 12700.0 * sy);
        var tree = new ShapeTree(deck, links);
        m.Decor?.Invoke(tree);
        var rect = Dml.Prst("rect");
        AddHolder(tree, new Holder("title", null, "Symbol zastępczy tytułu", "Title Placeholder", m.TitleBox ?? B(838200, 365125, 10515600, 1325563)) { Look = rect, BodyPr = $"<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\" anchor=\"{m.TitleAnchor}\"><a:normAutofit/></a:bodyPr>" }, pl, Txt.P(pl ? "Kliknij, aby edytować styl" : "Click to edit Master title style"));
        AddHolder(tree, new Holder("body", 1, "Symbol zastępczy tekstu", "Text Placeholder", m.BodyBox ?? B(838200, 1825625, 10515600, 4351338)) { Look = rect, BodyPr = "<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\"><a:normAutofit/></a:bodyPr>" }, pl, FiveLevels(pl));
        Holder Foot(string type, uint idx, string plName, string enName, (double, double, double, double) box, string align, string size) => new(type, idx, plName, enName, box)
        {
            Size = size, Look = rect, BodyPr = "<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\" anchor=\"ctr\"/>",
            List = $"<a:lstStyle><a:lvl1pPr algn=\"{align}\"><a:defRPr sz=\"1200\"><a:solidFill><a:schemeClr val=\"{m.BodyColor.Split(' ')[0]}\"><a:tint val=\"75000\"/></a:schemeClr></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>",
        };
        AddHolder(tree, Foot("dt", 2, "Symbol zastępczy daty", "Date Placeholder", B(838200, 6356350, 2743200, 365125), "l", "half"), pl, DateField(deck));
        AddHolder(tree, Foot("ftr", 3, "Symbol zastępczy stopki", "Footer Placeholder", B(4038600, 6356350, 4114800, 365125), "ctr", "quarter"), pl, $"<a:p><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>");
        AddHolder(tree, Foot("sldNum", 4, "Symbol zastępczy numeru slajdu", "Slide Number Placeholder", B(8610600, 6356350, 2743200, 365125), "r", "quarter"), pl, NumberField(deck));
        var ids = string.Concat(layouts.Select(l => $"<p:sldLayoutId id=\"{l.Id}\" r:id=\"{l.Rid}\"/>"));
        return $"{Ns.Head}<p:sldMaster {Ns.Apr}{(m.Preserve ? " preserve=\"1\"" : "")}><p:cSld>{m.BackgroundWith?.Invoke(tree) ?? m.Background}<p:spTree>{TreeHead}{tree.Content}</p:spTree>{deck.CreationId()}</p:cSld><p:clrMap {m.ColorMap}/><p:sldLayoutIdLst>{ids}</p:sldLayoutIdLst>{TextStyles(m)}</p:sldMaster>";
    }

    /// <summary>The notes master (or handout master) in the layout of a new presentation.</summary>
    public static string Notes(Deck deck)
    {
        var pl = deck.Lang.StartsWith("pl", StringComparison.Ordinal);
        var tree = new ShapeTree(deck, new Links());
        var rect = Dml.Prst("rect");
        static (double, double, double, double) B(long x, long y, long w, long h) => (x / 12700.0, y / 12700.0, w / 12700.0, h / 12700.0);
        Holder Edge(string type, uint? idx, string plName, string enName, (double, double, double, double) box, string align, string anchor) => new(type, idx, plName, enName, box)
        {
            Size = "quarter", Look = rect, BodyPr = $"<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\"{anchor}/>", List = $"<a:lstStyle><a:lvl1pPr algn=\"{align}\"><a:defRPr sz=\"1200\"/></a:lvl1pPr></a:lstStyle>",
        };
        AddHolder(tree, Edge("hdr", null, "Symbol zastępczy nagłówka", "Header Placeholder", B(0, 0, 2971800, 458788), "l", ""), pl, $"<a:p><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>");
        AddHolder(tree, Edge("dt", 1, "Symbol zastępczy daty", "Date Placeholder", B(3884613, 0, 2971800, 458788), "r", "") with { Size = null }, pl, DateField(deck));
        var ratio = deck.Width / deck.Height;
        var (iw, ih) = ratio >= 1 ? (3086100 * ratio, 3086100.0) : (3086100.0 * ratio, 3086100.0);
        tree.Add(id => $"<p:sp><p:nvSpPr>{tree.CNvPr(id, $"{(pl ? "Symbol zastępczy obrazu slajdu" : "Slide Image Placeholder")} {id - 1}")}<p:cNvSpPr><a:spLocks noGrp=\"1\" noRot=\"1\" noChangeAspect=\"1\"/></p:cNvSpPr><p:nvPr><p:ph type=\"sldImg\" idx=\"2\"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"{(long)((6858000 - iw) / 2)}\" y=\"1143000\"/><a:ext cx=\"{(long)iw}\" cy=\"{(long)ih}\"/></a:xfrm>{rect}<a:noFill/><a:ln w=\"12700\"><a:solidFill><a:prstClr val=\"black\"/></a:solidFill></a:ln></p:spPr></p:sp>");
        AddHolder(tree, new Holder("body", 3, "Symbol zastępczy notatek", "Notes Placeholder", B(685800, 4400550, 5486400, 3600450)) { Size = "quarter", Look = rect, BodyPr = "<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\"/>" }, pl, FiveLevels(pl));
        AddHolder(tree, Edge("ftr", 4, "Symbol zastępczy stopki", "Footer Placeholder", B(0, 8685213, 2971800, 458787), "l", " anchor=\"b\""), pl, $"<a:p><a:endParaRPr lang=\"{Txt.Lang}\"/></a:p>");
        AddHolder(tree, Edge("sldNum", 5, "Symbol zastępczy numeru slajdu", "Slide Number Placeholder", B(3884613, 8685213, 2971800, 458787), "r", " anchor=\"b\""), pl, NumberField(deck));
        var style = PlainLevels().Replace("sz=\"1800\"", "sz=\"1200\"");
        style = style[(style.IndexOf("</a:defPPr>", StringComparison.Ordinal) + 11)..];
        return $"{Ns.Head}<p:notesMaster {Ns.Apr}><p:cSld><p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg><p:spTree>{TreeHead}{tree.Content}</p:spTree>{deck.CreationId()}</p:cSld><p:clrMap {MasterSpec.Light}/><p:notesStyle>{style}</p:notesStyle></p:notesMaster>";
    }

    public static string Handout(Deck deck)
    {
        var pl = deck.Lang.StartsWith("pl", StringComparison.Ordinal);
        var tree = new ShapeTree(deck, new Links());
        var rect = Dml.Prst("rect");
        foreach (var (type, idx, plName, enName, x, y, align, anchor) in new (string, uint?, string, string, long, long, string, string)[]
        {
            ("hdr", null, "Symbol zastępczy nagłówka", "Header Placeholder", 0, 0, "l", ""), ("dt", 1, "Symbol zastępczy daty", "Date Placeholder", 3884613, 0, "r", ""),
            ("ftr", 2, "Symbol zastępczy stopki", "Footer Placeholder", 0, 8685213, "l", " anchor=\"b\""), ("sldNum", 3, "Symbol zastępczy numeru slajdu", "Slide Number Placeholder", 3884613, 8685213, "r", " anchor=\"b\""),
        })
        {
            AddHolder(tree, new Holder(type, idx, plName, enName, (x / 12700.0, y / 12700.0, 234, 36.125)) { Size = "quarter", Look = rect, BodyPr = $"<a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\"{anchor}/>", List = $"<a:lstStyle><a:lvl1pPr algn=\"{align}\"><a:defRPr sz=\"1200\"/></a:lvl1pPr></a:lstStyle>" }, pl,
                type == "dt" ? DateField(deck) : type == "sldNum" ? NumberField(deck) : type == "hdr" ? Txt.P(pl ? "Materiały dla uczestników" : "Handouts") : Txt.P(pl ? "Do użytku wewnętrznego" : "Internal use"));
        }
        return $"{Ns.Head}<p:handoutMaster {Ns.Apr}><p:cSld><p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg><p:spTree>{TreeHead}{tree.Content}</p:spTree>{deck.CreationId()}</p:cSld><p:clrMap {MasterSpec.Light}/></p:handoutMaster>";
    }
}
