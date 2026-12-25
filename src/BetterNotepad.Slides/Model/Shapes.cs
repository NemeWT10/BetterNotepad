using System.Collections.Immutable;
using System.Diagnostics.CodeAnalysis;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>
/// Where a shape is: its box before turning, in EMU (914400 per inch), turned by degrees clockwise around its middle. Inside a group the
/// measures are the group's own (<see cref="GroupShape.ChildBox"/>).
/// </summary>
public readonly record struct ShapeBox(long X, long Y, long Width, long Height, double Rotation = 0, bool FlipH = false, bool FlipV = false)
{
    public long Right => X + Width;
    public long Bottom => Y + Height;
    public double CenterX => X + Width / 2.0;
    public double CenterY => Y + Height / 2.0;

    /// <summary>Lies on its side: what is seen is as wide as the box is high.</summary>
    public bool IsSideways => ObjectState.IsQuarter(Rotation);

    /// <summary>The upright box around the turned shape.</summary>
    public ShapeBox Bounds
    {
        get
        {
            if (Rotation == 0) return new ShapeBox(X, Y, Width, Height);
            var a = Rotation * Math.PI / 180;
            double sin = Math.Abs(Math.Sin(a)), cos = Math.Abs(Math.Cos(a)), w = Width * cos + Height * sin, h = Width * sin + Height * cos;
            return new ShapeBox((long)Math.Round(CenterX - w / 2), (long)Math.Round(CenterY - h / 2), (long)Math.Round(w), (long)Math.Round(h));
        }
    }

    public override string ToString() => string.Create(System.Globalization.CultureInfo.InvariantCulture, $"({X}, {Y}) {Width}×{Height}{(Rotation == 0 ? "" : $" {Rotation}°")}{(FlipH ? " flipH" : "")}{(FlipV ? " flipV" : "")}");

    /// <summary>a:xfrm or p:xfrm; null when there is none (a placeholder takes its place from the layout).</summary>
    internal static ShapeBox? Read(XElem? x)
    {
        if (x is null || (x.Child("a:off") is null && x.Child("a:ext") is null)) return null;
        XElem? off = x.Child("a:off"), ext = x.Child("a:ext");
        return new ShapeBox(Emu(off, "x"), Emu(off, "y"), Math.Max(Emu(ext, "cx"), 0), Math.Max(Emu(ext, "cy"), 0), ((x.Double("rot") ?? 0) / 60000 % 360 + 360) % 360, x.Bool("flipH") == true, x.Bool("flipV") == true);
    }

    internal static long Emu(XElem? e, string name) => e?.Double(name) is { } v && Math.Abs(v) < 1e15 ? (long)Math.Round(v) : 0;
}

/// <summary>What a placeholder says about itself (p:ph).</summary>
/// <param name="Type">"title", "ctrTitle", "subTitle", "body", "obj", "pic", "chart", "tbl", "dgm", "media", "clipArt", "dt", "ftr", "sldNum", "hdr", "sldImg"; "obj" when the file says nothing.</param>
/// <param name="Index">Ties the placeholder of a slide to that of its layout.</param>
public sealed record Placeholder(string Type, uint Index)
{
    /// <summary>The number of a placeholder that has none in its layout (any more).</summary>
    public const uint NoIndex = uint.MaxValue;

    /// <summary>"full", "half", "quarter" as in the file.</summary>
    public string? Size { get; init; }
    public bool Vertical { get; init; }
    /// <summary>The layout's text is a prompt of its own.</summary>
    public bool HasOwnPrompt { get; init; }

    public bool IsTitle => Type is "title" or "ctrTitle";
    /// <summary>Date, footer, slide number, header.</summary>
    public bool IsFooter => Type is "dt" or "ftr" or "sldNum" or "hdr";
    /// <summary>Takes the body text styles of the master.</summary>
    public bool IsBody => !IsTitle && !IsFooter && Type != "sldImg";

    internal static Placeholder? Read(XElem? ph) => ph is null ? null : new Placeholder(ph["type"] ?? "obj", uint.TryParse(ph["idx"], out var i) ? i : 0)
    {
        Size = ph["sz"], Vertical = ph["orient"] == "vert", HasOwnPrompt = ph.Bool("hasCustomPrompt") == true,
    };
}

/// <summary>What the user must not do with a shape (a:spLocks and its relatives).</summary>
[Flags]
public enum ShapeLocks
{
    None = 0, Group = 1, Select = 2, Rotate = 4, Aspect = 8, Move = 16, Resize = 32, Points = 64, Adjust = 128, Arrows = 256, Type = 512, Text = 1024, Ungroup = 2048, Crop = 4096,
}

/// <summary>
/// Something on a slide. Immutable; it keeps its XML word for word (<see cref="Xml"/>) and typed views of it. An edit makes a new shape
/// from the changed XML, so what this app does not know survives. <see cref="Id"/> is unique on its page.
/// </summary>
public abstract class Shape
{
    private string? _xml;
    private bool _namesRead;
    private XElem? _names, _nature, _application;

    private protected Shape(ShapeSource source)
    {
        Source = source;
        Id = source.Id ?? Names?.Int("id") ?? 0;
    }

    internal ShapeSource Source { get; }

    /// <summary>
    /// The shape's own element (p:sp, p:pic, p:graphicFrame…), inside mc:AlternateContent the one this app shows. Its look, place and
    /// names are current; its text, table and group members are not after an edit: they are in <c>Text</c>, <c>Table</c>, <c>Children</c>.
    /// </summary>
    public XElem Element => Source.Drawn;

    /// <summary>Everything as it is saved.</summary>
    public string Xml => _xml ??= Compose();

    private protected virtual string Compose() => Source.Compose(Region);

    /// <summary>The text of the part that is kept as objects (text, table, members), null = as in the source.</summary>
    private protected virtual string? Region => null;

    /// <summary>p:cNvPr id: animations and connectors refer to it.</summary>
    public int Id { get; }

    /// <summary>p:cNvPr.</summary>
    private protected XElem? Names { get { ReadNames(); return _names; } }

    /// <summary>p:cNvSpPr, p:cNvPicPr…</summary>
    private protected XElem? Nature { get { ReadNames(); return _nature; } }

    /// <summary>p:nvPr.</summary>
    internal XElem? Application { get { ReadNames(); return _application; } }

    private void ReadNames()
    {
        if (_namesRead) return;
        if (Element.Children.FirstOrDefault(static c => c.Local.StartsWith("nv", StringComparison.Ordinal)) is { } nv)
            foreach (var c in nv.Children)
                if (c.Local == "cNvPr") _names = c;
                else if (c.Local == "nvPr") _application = c;
                else if (c.Local.StartsWith("cNv", StringComparison.Ordinal)) _nature = c;
        _namesRead = true;
    }

    public string Name => Names?["name"] ?? "";

    /// <summary>Alternative text.</summary>
    public string Description => Names?["descr"] ?? "";

    /// <summary>The title of the alternative text.</summary>
    public string Title => Names?["title"] ?? "";

    public bool Hidden => Names?.Bool("hidden") == true;

    /// <summary>Marked as ornament: readers skip it.</summary>
    public bool Decorative => Names?.Child("a:extLst")?.Descendant("adec:decorative")?.Bool("val") == true;

    public LinkTarget? Click => LinkTarget.Read(Names?.Child("a:hlinkClick"));

    public LinkTarget? Hover => LinkTarget.Read(Names?.Child("a:hlinkHover"));

    public Placeholder? Placeholder => Placeholder.Read(Application?.Child("p:ph"));

    /// <summary>p:spPr or p:grpSpPr; null for tables, charts and the like.</summary>
    public XElem? Properties => Element.Child("p:spPr") ?? Element.Child("p:grpSpPr");

    /// <summary>p:style.</summary>
    public XElem? Style => Element.Child("p:style");

    /// <summary>The place as this shape states it; null = it is a placeholder that takes it from the layout (see the resolver).</summary>
    public ShapeBox? OwnBox => ShapeBox.Read(Transform);

    internal XElem? Transform => Properties?.Child("a:xfrm") ?? Element.Child("p:xfrm");

    /// <summary>Stands in mc:AlternateContent: newer content with a stand-in for older programs.</summary>
    public bool HasFallback => Source.Whole.Element.Name == "mc:AlternateContent";

    public ShapeLocks Locks
    {
        get
        {
            var locks = ShapeLocks.None;
            if (Nature?.Children.FirstOrDefault(static c => c.Local.EndsWith("Locks", StringComparison.Ordinal)) is not { } e) return locks;
            foreach (var a in e.Attrs)
                if (XElem.ParseBool(a.Value) == true)
                    locks |= a.Name switch
                    {
                        "noGrp" => ShapeLocks.Group, "noSelect" => ShapeLocks.Select, "noRot" => ShapeLocks.Rotate, "noChangeAspect" => ShapeLocks.Aspect, "noMove" => ShapeLocks.Move, "noResize" => ShapeLocks.Resize,
                        "noEditPoints" => ShapeLocks.Points, "noAdjustHandles" => ShapeLocks.Adjust, "noChangeArrowheads" => ShapeLocks.Arrows, "noChangeShapeType" => ShapeLocks.Type, "noTextEdit" => ShapeLocks.Text,
                        "noUngrp" => ShapeLocks.Ungroup, "noCrop" => ShapeLocks.Crop, _ => ShapeLocks.None,
                    };
            return locks;
        }
    }

    /// <summary>This shape and everything inside it.</summary>
    public virtual IEnumerable<Shape> Descendants() => [this];

    /// <summary>The same shape after a change of its element; text, table and members are carried over.</summary>
    internal abstract Shape With(ShapeSource source);

    /// <summary>Changes the shape's XML; the parts kept as objects stay as they are.</summary>
    /// <param name="fallback">Do the same to the stand-in for older programs (place, name, id).</param>
    internal Shape Change(Action<XmlEdit, XElem> change, bool fallback = false)
    {
        var edit = new XmlEdit(Source.Whole);
        change(edit, Element);
        if (fallback && HasFallback)
            foreach (var branch in Source.Whole.Element.Children)
                if (branch.Children.Count > 0 && branch.Children[0] is var other && !ReferenceEquals(other, Element) && other.Name.StartsWith("p:", StringComparison.Ordinal)) change(edit, other);
        if (!edit.Any) return this;
        if (Region is { } region) edit.Replace(Source.From, Source.To, region);
        return With(ShapeSource.Read(Fragment.Parse(edit.Apply())) with { Lead = Source.Lead });
    }

    /// <summary>The same shape under another id.</summary>
    internal Shape WithId(int id) => id == Id && Names?.Int("id") == id ? this : Change((e, s) =>
    {
        if (NamesOf(s) is { } n) e.SetAttribute(n, "id", id.ToString(System.Globalization.CultureInfo.InvariantCulture));
    }, true);

    /// <summary>p:cNvPr of a shape's element.</summary>
    internal static XElem? NamesOf(XElem shape) => shape.Children.FirstOrDefault(static c => c.Local.StartsWith("nv", StringComparison.Ordinal))?.Children.FirstOrDefault(static c => c.Local == "cNvPr");

    public override string ToString() => $"{GetType().Name} {Id} {Name}";
}

/// <summary>A shape's XML: the whole element (maybe mc:AlternateContent), the one drawn, and the stretch that is kept as objects.</summary>
internal sealed record ShapeSource(Fragment Whole, XElem Drawn)
{
    /// <summary>Where the text body, table or members stand in the source.</summary>
    public int From { get; init; }
    public int To { get; init; }

    /// <summary>White space in front of the element in the file.</summary>
    public string Lead { get; init; } = "";

    /// <summary>An id given on reading because the file uses its own twice.</summary>
    public int? Id { get; init; }

    public string Compose(string? region)
    {
        if (region is null) return Whole.Xml;
        var e = Whole.Element;
        return string.Concat(Whole.Source.AsSpan(e.Start, From - e.Start), region, Whole.Source.AsSpan(To, e.End - To));
    }

    public static ShapeSource Read(Fragment f)
    {
        var drawn = ShapeReader.Drawn(f.Element);
        var s = new ShapeSource(f, drawn);
        if (drawn.Name is "p:sp" && drawn.Child("p:txBody") is { } text) return s with { From = text.Start, To = text.End };
        if (drawn.Name == "p:graphicFrame" && drawn.Path("a:graphic", "a:graphicData", "a:tbl") is { } table) return s with { From = table.Start, To = table.End };
        if (drawn.Name == "p:grpSp")
        {
            var (from, to) = ShapeReader.Members(drawn);
            return s with { From = from, To = to };
        }
        return s;
    }
}

/// <summary>A box, circle, arrow, text box, freeform (p:sp): geometry, look and usually text.</summary>
public sealed class AutoShape : Shape
{
    private readonly bool _changed;
    private TextBody? _text;

    internal AutoShape(ShapeSource source, TextBody? text = null, bool changed = false) : base(source) => (_text, _changed) = (text, changed);

    /// <summary>Null only for a shape without a text body; typing makes one.</summary>
    public TextBody? Text => _text ??= Element.Child("p:txBody") is { } e ? TextBody.Read(new Fragment(Source.Whole.Source, e)) : null;

    private protected override string? Region => _changed ? _text!.Xml : null;

    private protected override string Compose() => !_changed || !(_text!.HasEquation || Source.Whole.Element.Name == "mc:AlternateContent") ? base.Compose() : EquationStandIn.Compose(Source, _text);

    /// <summary>Made as a text box.</summary>
    public bool IsTextBox => Nature?.Bool("txBox") == true;

    /// <summary>"rect", "roundRect"…; null for a freeform or when the place says nothing (a placeholder).</summary>
    public string? Preset => Properties?.Child("a:prstGeom")?["prst"];

    internal AutoShape With(TextBody text)
    {
        if (ReferenceEquals(text, _text)) return this;
        if (Element.Child("p:txBody") is not null) return new AutoShape(Source, text, true);
        return new AutoShape(Change((e, s) => e.Set(s, "p:txBody", text.Xml, Orders.ShapeParts)).Source, text, true);
    }

    internal override Shape With(ShapeSource source) => source.To > source.From ? new AutoShape(source, _text, _changed) : new AutoShape(source);
}

/// <summary>One end of a connector that sticks to a shape: the shape's id and the number of its connection point.</summary>
public readonly record struct Glue(int Shape, int Site);

/// <summary>A line or connector (p:cxnSp).</summary>
public sealed class ConnectorShape : Shape
{
    internal ConnectorShape(ShapeSource source) : base(source)
    {
    }

    public Glue? Start => Read("a:stCxn");
    public Glue? End => Read("a:endCxn");

    public string Preset => Properties?.Child("a:prstGeom")?["prst"] ?? "line";

    private Glue? Read(string name) => Nature?.Child(name) is { } e && e.Int("id") is { } id ? new Glue(id, e.Int("idx") ?? 0) : null;

    internal override Shape With(ShapeSource source) => new ConnectorShape(source);
}

/// <summary>Sound or film in a picture's frame.</summary>
/// <param name="RelId">The media itself (an embedded part or a link to the outside).</param>
/// <param name="IsVideo">Else sound.</param>
public sealed record MediaInfo(string RelId, bool IsVideo)
{
    /// <summary>The embedded copy newer files keep besides the link (p14:media).</summary>
    public string? EmbedRelId { get; init; }
    /// <summary>Cut off at the start and the end, in milliseconds.</summary>
    public double TrimStart { get; init; }
    public double TrimEnd { get; init; }
    public double FadeIn { get; init; }
    public double FadeOut { get; init; }
}

/// <summary>A picture (p:pic), also the frame of a video or sound.</summary>
public sealed class PictureShape : Shape
{
    internal PictureShape(ShapeSource source) : base(source)
    {
    }

    /// <summary>p:blipFill.</summary>
    public XElem? BlipFill => Element.Child("p:blipFill");

    private XElem? Blip => BlipFill?.Child("a:blip");

    /// <summary>The embedded picture's relationship.</summary>
    public string? ImageRelId => Blip?["r:embed"] is { Length: > 0 } id ? id : null;

    /// <summary>A picture that stays outside the file.</summary>
    public string? LinkedRelId => Blip?["r:link"] is { Length: > 0 } id ? id : null;

    /// <summary>The sharp SVG version; the ordinary one is its stand-in.</summary>
    public string? SvgRelId => Blip?.Child("a:extLst")?.Descendant("asvg:svgBlip")?["r:embed"];

    /// <summary>What is cut off, as parts of the whole picture (negative = empty space added).</summary>
    public (double Left, double Top, double Right, double Bottom) Crop
    {
        get
        {
            var c = BlipFill?.Child("a:srcRect");
            return (Part("l"), Part("t"), Part("r"), Part("b"));

            double Part(string side) => (c?.Double(side) ?? 0) / 100000;
        }
    }

    public MediaInfo? Media
    {
        get
        {
            var e = Application?.Children.FirstOrDefault(static c => c.Name is "a:videoFile" or "a:audioFile" or "a:wavAudioFile" or "a:quickTimeFile");
            var media = Application?.Child("p:extLst")?.Descendant("p14:media");
            if (e is null && media is null) return null;
            var trim = media?.Child("p14:trim");
            var fade = media?.Child("p14:fade");
            return new MediaInfo(e?["r:link"] ?? e?["r:embed"] ?? media?["r:embed"] ?? "", e?.Name is "a:videoFile" or "a:quickTimeFile")
            {
                EmbedRelId = media?["r:embed"], TrimStart = trim?.Double("st") ?? 0, TrimEnd = trim?.Double("end") ?? 0, FadeIn = fade?.Double("in") ?? 0, FadeOut = fade?.Double("out") ?? 0,
            };
        }
    }

    internal override Shape With(ShapeSource source) => new PictureShape(source);
}

/// <summary>Shapes that move together (p:grpSp). Members are placed in the group's own measures.</summary>
public sealed class GroupShape : Shape
{
    private readonly bool _changed;
    private ImmutableArray<Shape> _children;

    internal GroupShape(ShapeSource source, ImmutableArray<Shape> children = default) : base(source) => (_children, _changed) = (children, !children.IsDefault);

    /// <summary>From back to front.</summary>
    public ImmutableArray<Shape> Children
    {
        get
        {
            if (_children.IsDefault) ImmutableInterlocked.InterlockedInitialize(ref _children, ShapeReader.ReadMembers(Source.Whole, Element));
            return _children;
        }
    }

    private protected override string? Region => _changed ? ShapeReader.Join(_children) : null;

    /// <summary>The box in the members' measures that is stretched to the group's box.</summary>
    public ShapeBox ChildBox
    {
        get
        {
            var x = Transform;
            if (x?.Child("a:chExt") is not { } ext) return OwnBox is { } own ? own with { Rotation = 0, FlipH = false, FlipV = false } : default;
            var off = x.Child("a:chOff");
            return new ShapeBox(ShapeBox.Emu(off, "x"), ShapeBox.Emu(off, "y"), ShapeBox.Emu(ext, "cx"), ShapeBox.Emu(ext, "cy"));
        }
    }

    public override IEnumerable<Shape> Descendants() => Children.SelectMany(static c => c.Descendants()).Prepend(this);

    internal GroupShape With(ImmutableArray<Shape> children) => new(Source, children);

    internal override Shape With(ShapeSource source) => new GroupShape(source, Children);
}

/// <summary>A table (a p:graphicFrame with a:tbl).</summary>
public sealed class TableShape : Shape
{
    private readonly bool _changed;
    private Table? _table;

    internal TableShape(ShapeSource source, Table? table = null, bool changed = false) : base(source) => (_table, _changed) = (table, changed);

    public Table Table => _table ??= Table.Read(new Fragment(Source.Whole.Source, Element.Path("a:graphic", "a:graphicData", "a:tbl")!));

    private protected override string? Region => _changed ? _table!.Xml : null;

    internal TableShape With(Table table) => ReferenceEquals(table, _table) ? this : new TableShape(Source, table, true);

    internal override Shape With(ShapeSource source) => new TableShape(source, _table, _changed);
}

/// <summary>A chart; its data and look are in a part of its own.</summary>
public sealed class ChartShape : Shape
{
    internal ChartShape(ShapeSource source) : base(source)
    {
    }

    /// <summary>c:chart or cx:chart.</summary>
    public XElem Chart => Element.Path("a:graphic", "a:graphicData")!.Children[0];

    public string RelId => Chart["r:id"] ?? "";

    /// <summary>A chart type of 2016 and later (cx:chart): only its title can be shown.</summary>
    public bool IsExtended => Chart.Name != "c:chart";

    internal override Shape With(ShapeSource source) => new ChartShape(source);
}

/// <summary>SmartArt: shown from the drawing Office keeps next to its data.</summary>
public sealed class DiagramShape : Shape
{
    internal DiagramShape(ShapeSource source) : base(source)
    {
    }

    /// <summary>dgm:relIds.</summary>
    public XElem Relations => Element.Path("a:graphic", "a:graphicData")!.Children[0];

    internal override Shape With(ShapeSource source) => new DiagramShape(source);
}

/// <summary>An embedded or linked object of another program, shown by its picture.</summary>
public sealed class OleShape : Shape
{
    internal OleShape(ShapeSource source) : base(source)
    {
    }

    /// <summary>p:oleObj.</summary>
    public XElem Object => Element.Path("a:graphic", "a:graphicData")!.Descendant("p:oleObj")!;

    public string ProgId => Object["progId"] ?? "";
    public string? RelId => Object["r:id"];

    /// <summary>The p:pic that shows it; null in old files, where it is a VML drawing.</summary>
    public XElem? Picture => Object.Child("p:pic");

    internal override Shape With(ShapeSource source) => new OleShape(source);
}

/// <summary>Something this app cannot show (ink without a stand-in, a new kind of frame). It can be moved and deleted.</summary>
public sealed class UnknownShape : Shape
{
    internal UnknownShape(ShapeSource source) : base(source)
    {
    }

    internal override Shape With(ShapeSource source) => new UnknownShape(source);
}

/// <summary>Turns elements of a shape tree into shapes.</summary>
internal static class ShapeReader
{
    /// <summary>The element drawn for mc:AlternateContent: the first choice this app understands, else the fallback.</summary>
    public static XElem Drawn(XElem e)
    {
        for (var depth = 0; e.Name == "mc:AlternateContent" && depth < 8; depth++)
        {
            var choice = e.ChildrenNamed("mc:Choice").FirstOrDefault(static c => c.Children.Count > 0 && IsShape(c.Children[0]) && Understood(c));
            if ((choice ?? e.Child("mc:Fallback")) is { Children.Count: > 0 } next) e = next.Children[0];
            else if (e.Child("mc:Choice") is { Children.Count: > 0 } any) e = any.Children[0];
            else break;
        }
        return e;

        static bool Understood(XElem choice) => (choice["Requires"] ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .All(static p => Namespaces.Understands(p) || p is "p14" or "p15" or "p16" or "cx1" or "cx2" or "cx4" or "cx" || p.StartsWith("cx", StringComparison.Ordinal));
    }

    private static bool IsShape(XElem e) => e.Name is "p:sp" or "p:pic" or "p:cxnSp" or "p:grpSp" or "p:graphicFrame" or "mc:AlternateContent";

    public static Shape Read(ShapeSource s)
    {
        switch (s.Drawn.Name)
        {
            case "p:sp": return new AutoShape(s);
            case "p:pic": return new PictureShape(s);
            case "p:cxnSp": return new ConnectorShape(s);
            case "p:grpSp": return new GroupShape(s);
            case "p:graphicFrame":
                if (s.Drawn.Path("a:graphic", "a:graphicData") is not { Children.Count: > 0 } data) return new UnknownShape(s);
                return data.Children[0].Name switch
                {
                    "a:tbl" => new TableShape(s), "c:chart" or "cx:chart" => new ChartShape(s), "dgm:relIds" => new DiagramShape(s), _ => data.Descendant("p:oleObj") is not null ? new OleShape(s) : new UnknownShape(s),
                };
            default: return new UnknownShape(s);
        }
    }

    public static Shape Read(string xml) => Read(ShapeSource.Read(Fragment.Parse(xml)));

    private static bool IsHead(XElem e) => e.Name is "p:nvGrpSpPr" or "p:grpSpPr";

    /// <summary>The stretch of the source in which the members of p:spTree or p:grpSp stand; empty (behind the head) without any.</summary>
    public static (int From, int To) Members(XElem tree)
    {
        var from = tree.ContentStart;
        int to = -1;
        foreach (var c in tree.Children)
            if (IsHead(c)) from = c.End;
            else if (c.Name != "p:extLst") to = c.End;
        return (from, Math.Max(from, to));
    }

    public static ImmutableArray<Shape> ReadMembers(Fragment whole, XElem tree)
    {
        var at = Members(tree).From;
        var list = ImmutableArray.CreateBuilder<Shape>(tree.Children.Count);
        foreach (var c in tree.Children)
        {
            if (IsHead(c) || c.Name == "p:extLst") continue;
            var s = ShapeSource.Read(new Fragment(whole.Source, c));
            list.Add(Read(at < c.Start ? s with { Lead = whole.Source[at..c.Start] } : s));
            at = c.End;
        }
        return list.ToImmutable();
    }

    public static string Join(ImmutableArray<Shape> shapes)
    {
        if (shapes.IsEmpty) return "";
        if (shapes.Length == 1) return shapes[0].Source.Lead + shapes[0].Xml;
        var sb = new StringBuilder();
        foreach (var s in shapes) sb.Append(s.Source.Lead).Append(s.Xml);
        return sb.ToString();
    }

    [return: NotNullIfNotNull(nameof(xml))]
    public static Shape? ReadOrNull(string? xml) => xml is null ? null : Read(xml);
}
