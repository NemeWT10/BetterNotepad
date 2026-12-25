using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>How text stands in its box. Distances in points.</summary>
public sealed record BoxTextOptions
{
    /// <summary>"horz", "vert" (turned clockwise) or "vert270" (from bottom to top).</summary>
    public string Direction { get; init; } = "horz";

    /// <summary>"t", "ctr" or "b".</summary>
    public string Anchor { get; init; } = "t";

    public double Left { get; init; } = 7.2;
    public double Top { get; init; } = 3.6;
    public double Right { get; init; } = 7.2;
    public double Bottom { get; init; } = 3.6;

    /// <summary>The box is always as high as its text.</summary>
    public bool Fits { get; init; }

    public bool Vertical => Direction != "horz";
}

/// <summary>Reads and rewrites how the text of a box stands in it: wps:bodyPr, or the attributes of an old v:textbox.</summary>
internal static partial class DrawingBody
{
    private static readonly string[] Fits = ["a:noAutofit", "a:normAutofit", "a:spAutoFit"];

    [GeneratedRegex("(?<=[\";]\\s*)(width|height):[^;\"]*")]
    private static partial Regex SizeInStyle();

    public static BoxTextOptions Read(DrawingObject d, int box)
    {
        var slot = d.Template.Slots[box];
        if (slot.Shape.Name == "v:textbox")
        {
            var own = Vml.Style(slot.Shape["style"]);
            var inset = (slot.Shape["inset"] ?? "").Split(',');
            double Inset(int i, double usual) => i < inset.Length && inset[i].Length > 0 ? Vml.Length(inset[i]) ?? usual : usual;
            var anchor = Vml.Style(slot.Outer?["style"]).GetValueOrDefault("v-text-anchor") ?? "";
            return new BoxTextOptions
            {
                Direction = own.GetValueOrDefault("layout-flow")?.StartsWith("vertical", StringComparison.Ordinal) != true ? "horz" : own.GetValueOrDefault("mso-layout-flow-alt") == "bottom-to-top" ? "vert270" : "vert",
                Anchor = anchor.StartsWith("middle", StringComparison.Ordinal) ? "ctr" : anchor.StartsWith("bottom", StringComparison.Ordinal) ? "b" : "t",
                Left = Inset(0, 7.2), Top = Inset(1, 3.6), Right = Inset(2, 7.2), Bottom = Inset(3, 3.6), Fits = own.GetValueOrDefault("mso-fit-shape-to-text") is "t" or "true",
            };
        }
        var body = slot.Shape.Child("wps:bodyPr");
        double Ins(string name, double usual) => body?.Double(name) is { } v ? Units.EmuToPt(v) : usual;
        return new BoxTextOptions
        {
            Direction = body?["vert"] switch { null or "horz" => "horz", "vert270" => "vert270", _ => "vert" }, Anchor = body?["anchor"] is "ctr" or "b" ? body["anchor"]! : "t",
            Left = Ins("lIns", 7.2), Top = Ins("tIns", 3.6), Right = Ins("rIns", 7.2), Bottom = Ins("bIns", 3.6), Fits = body?.Child("a:spAutoFit") is not null,
        };
    }

    /// <summary>The raw drawing with other options for one of its boxes. The copy for older programs does not know them and goes.</summary>
    public static string Write(DrawingObject d, int box, BoxTextOptions o)
    {
        var t = new DrawingTemplate(d.Raw);
        var slot = t.Slots[box];
        var was = Read(d, box);
        var edits = new List<(int Start, int End, string With)>();
        if (slot.Shape.Name == "v:textbox")
        {
            var style = Styled(slot.Shape["style"], ("layout-flow", o.Vertical ? "vertical" : null), ("mso-layout-flow-alt", o.Direction == "vert270" ? "bottom-to-top" : null), ("mso-fit-shape-to-text", o.Fits ? "t" : null));
            edits.Add(Tag(slot.Shape, ("style", style.Length > 0 ? style : null), ("inset", string.Join(',', new[] { o.Left, o.Top, o.Right, o.Bottom }.Select(static v => Math.Round(v, 2).ToString(CultureInfo.InvariantCulture) + "pt")))));
            if (slot.Outer is { } shape && was.Anchor != o.Anchor) edits.Add(Tag(shape, ("style", Styled(shape["style"], ("v-text-anchor", o.Anchor switch { "ctr" => "middle", "b" => "bottom", _ => "top" })))));
        }
        else if (slot.Shape.Child("wps:bodyPr") is { } body)
        {
            static string Emu(double points) => Units.PtToEmu(points).ToString(CultureInfo.InvariantCulture);
            // a kind of vertical text this app does not offer stays unless another direction was chosen
            var tag = Tag(body, ("vert", was.Direction == o.Direction ? body["vert"] : o.Direction), ("lIns", Emu(o.Left)), ("tIns", Emu(o.Top)), ("rIns", Emu(o.Right)), ("bIns", Emu(o.Bottom)), ("anchor", o.Anchor));
            if (was.Fits == o.Fits) edits.Add(tag);
            else
            {
                var fit = $"<a:{(o.Fits ? "spAutoFit" : "noAutofit")} xmlns:a=\"{Namespaces.A}\"/>";
                if (body.ContentStart == body.End) edits.Add((tag.Start, tag.End, tag.With[..^2] + ">" + fit + "</" + body.Name + ">"));
                else
                {
                    edits.Add(tag);
                    var old = body.Children.FirstOrDefault(static c => Fits.Contains(c.Name));
                    var after = body.Child("a:prstTxWarp")?.End ?? body.ContentStart;
                    edits.Add(old is null ? (after, after, fit) : (old.Start, old.End, fit));
                }
            }
        }
        foreach (var f in t.Fallbacks) edits.Add((f.Start, f.End, ""));
        return Spliced(t, edits);

        (int Start, int End, string With) Tag(XElem e, params ReadOnlySpan<(string Name, string? Value)> set)
        {
            var sb = new StringBuilder("<").Append(e.Name);
            var done = new HashSet<string>();
            foreach (var a in XmlScan.Attributes(t.Text.Text.AsMemory(e.Start, e.ContentStart - e.Start)))
            {
                string? value = null;
                var found = false;
                foreach (var (name, v) in set)
                    if (name == a.Name) (value, found) = (v, done.Add(name));
                if (!found) sb.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(XmlText.Decode(a.Value.Span))).Append('"');
                else if (value is not null) sb.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(value)).Append('"');
            }
            foreach (var (name, v) in set)
                if (v is not null && done.Add(name)) sb.Append(' ').Append(name).Append("=\"").Append(XmlText.Attr(v)).Append('"');
            return (e.Start, e.ContentStart, sb.Append(e.ContentStart == e.End ? "/>" : ">").ToString());
        }
    }

    private static string Spliced(DrawingTemplate t, List<(int Start, int End, string With)> edits)
    {
        var sb = new StringBuilder();
        var at = t.Shell.Start;
        foreach (var (start, end, with) in edits.OrderBy(static e => e.Start).ThenBy(static e => e.End))
        {
            sb.Append(t.Text.Text, at, start - at).Append(with);
            at = end;
        }
        return sb.Append(t.Text.Text, at, t.Shell.End - at).ToString();
    }

    /// <summary>A style attribute with some of its values set (null = taken out); the others stay in their order.</summary>
    private static string Styled(string? style, params ReadOnlySpan<(string Name, string? Value)> set)
    {
        var parts = (style ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries).ToList();
        foreach (var (name, value) in set)
        {
            var i = parts.FindIndex(p => p.AsSpan(0, Math.Max(0, p.IndexOf(':'))).Trim().Equals(name, StringComparison.OrdinalIgnoreCase));
            if (value is null)
            {
                if (i >= 0) parts.RemoveAt(i);
            }
            else if (i >= 0) parts[i] = name + ":" + value;
            else parts.Add(name + ":" + value);
        }
        return string.Join(';', parts);
    }

    /// <summary>The raw drawing in the size its text made it: the frame, the shape and the copy for older programs.</summary>
    public static string Sized(string raw, double width, double height)
    {
        if (DrawingFrame.Read(raw) is { } l) raw = DrawingFrame.Write(raw, l with { Width = width, Height = height });
        var from = raw.IndexOf("<mc:Fallback", StringComparison.Ordinal);
        if (from < 0)
        {
            if (raw.Contains("<w:drawing", StringComparison.Ordinal)) return raw;
            from = 0;
        }
        // the first shape with a size in its style is the box itself
        var at = raw.IndexOf("style=", from, StringComparison.Ordinal);
        while (at >= 0 && !Style(at).Contains("width:", StringComparison.Ordinal)) at = raw.IndexOf("style=", at + 6, StringComparison.Ordinal);
        if (at < 0) return raw;
        var old = Style(at);
        var now = SizeInStyle().Replace(old, m => string.Create(CultureInfo.InvariantCulture, $"{m.Groups[1].Value}:{Math.Round(m.Groups[1].Value == "width" ? width : height, 2)}pt"));
        return string.Concat(raw.AsSpan(0, at + 6), now, raw.AsSpan(at + 6 + old.Length));

        string Style(int start)
        {
            var quote = raw[start + 6];
            var end = raw.IndexOf(quote, start + 7);
            return end < 0 ? "" : raw[(start + 6)..(end + 1)];
        }
    }

    /// <summary>How wide a line of text in the box may be, in points; null = not known.</summary>
    public static double? RoomOf(DrawingObject d, int box)
    {
        var shape = d.Template.Slots[box].Shape;
        var o = Read(d, box);
        double? w, h;
        if (shape.Name == "v:textbox")
        {
            var style = Vml.Style(d.Template.Slots[box].Outer?["style"]);
            (w, h) = (Vml.Length(style.GetValueOrDefault("width")), Vml.Length(style.GetValueOrDefault("height")));
        }
        else
        {
            if (shape.Child("wps:bodyPr")?["wrap"] == "none") return null;
            var ext = shape.Child("wps:spPr")?.Child("a:xfrm")?.Child("a:ext");
            (w, h) = (ext?.Double("cx") is { } cx ? Units.EmuToPt(cx) : null, ext?.Double("cy") is { } cy ? Units.EmuToPt(cy) : null);
        }
        return o.Vertical ? h - o.Top - o.Bottom : w - o.Left - o.Right;
    }

    /// <summary>A text box rather than a shape somebody wrote into.</summary>
    public static bool IsTextBox(DrawingObject d, int box) => d.Template.Slots[box].Shape is { Name: "v:textbox" } || d.Template.Slots[box].Shape.Child("wps:cNvSpPr")?.Bool("txBox") == true;
}

// How text stands in boxes.
public sealed partial class DocumentEditor
{
    /// <summary>The options of the text of a drawing's box; null when it has no place for text.</summary>
    public BoxTextOptions? GetTextOptions(DocPosition drawing, int box = 0) => DrawingAt(drawing) is { } d && box < d.Boxes.Length ? DrawingBody.Read(d, box) : null;

    /// <summary>Changes how text stands in a box, or in all boxes of the drawing.</summary>
    public void SetTextOptions(DocPosition drawing, int? box, Func<BoxTextOptions, BoxTextOptions> change)
    {
        if (DrawingAt(drawing) is not { } d) return;
        for (var i = 0; i < d.Boxes.Length; i++)
        {
            if (box is { } one && one != i) continue;
            var was = DrawingBody.Read(d, i);
            if (change(was) is var now && now != was) d = d.Rewritten(DrawingBody.Write(d, i, now));
        }
        if (!ReferenceEquals(d, DrawingAt(drawing))) SetObject(drawing, d, EditKind.Image);
    }

    /// <summary>A box that grows with its text got this size on the page: the file has to say so too. Belongs to the step that made it grow.</summary>
    internal void FitDrawing(DocPosition at, double width, double height)
    {
        if (DrawingAt(at) is { } d) SetObject(at, d.Rewritten(DrawingBody.Sized(d.Raw, width, height)), EditKind.Image);
    }
}
