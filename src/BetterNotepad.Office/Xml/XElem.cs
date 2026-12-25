using System.Globalization;

namespace BetterNotepad.Office.Xml;

/// <summary>
/// An element of a parsed XML part. Names are canonical: whatever prefixes the file uses, "w:p" is always the
/// WordprocessingML paragraph (see <see cref="Namespaces"/>), so code can compare plain strings. <see cref="Start"/> and
/// <see cref="End"/> are the element's place in the source text: an element nobody changed is written back as that slice.
/// </summary>
public sealed class XElem
{
    internal static readonly XElem[] NoChildren = [];
    internal static readonly XAttr[] NoAttrs = [];

    public required string Name { get; init; }

    public XAttr[] Attrs { get; internal set; } = NoAttrs;

    public IReadOnlyList<XElem> Children => ChildList is null ? NoChildren : ChildList;

    internal List<XElem>? ChildList;

    /// <summary>The text directly inside (entities decoded; text between child elements joined).</summary>
    public string Text { get; internal set; } = "";

    /// <summary>First character of the start tag in the source.</summary>
    public int Start { get; internal set; }

    /// <summary>One past the last character of the end tag.</summary>
    public int End { get; internal set; }

    /// <summary>One past the start tag (for &lt;a/&gt; the same as <see cref="End"/>).</summary>
    public int ContentStart { get; internal set; }

    /// <summary>First character of the end tag (for &lt;a/&gt; the same as <see cref="End"/>).</summary>
    public int ContentEnd { get; internal set; }

    public string Prefix => Name.IndexOf(':') is > 0 and var i ? Name[..i] : "";

    public string Local => Name[(Name.IndexOf(':') + 1)..];

    /// <summary>An attribute's value by its canonical name ("w:val", "id"), null when missing.</summary>
    public string? this[string name]
    {
        get
        {
            foreach (var a in Attrs)
                if (a.Name == name) return a.Value;
            return null;
        }
    }

    public XElem? Child(string name)
    {
        if (ChildList is null) return null;
        foreach (var c in ChildList)
            if (c.Name == name) return c;
        return null;
    }

    public IEnumerable<XElem> ChildrenNamed(string name)
    {
        if (ChildList is null) yield break;
        foreach (var c in ChildList)
            if (c.Name == name) yield return c;
    }

    /// <summary>Follows child names: Path("a:blip", "a:extLst").</summary>
    public XElem? Path(params ReadOnlySpan<string> names)
    {
        XElem? e = this;
        foreach (var n in names)
        {
            e = e.Child(n);
            if (e is null) return null;
        }
        return e;
    }

    public XElem? Descendant(string name)
    {
        if (ChildList is null) return null;
        foreach (var c in ChildList)
        {
            if (c.Name == name) return c;
            if (c.Descendant(name) is { } d) return d;
        }
        return null;
    }

    /// <summary>An element put together in memory; it has no place in a text.</summary>
    public static XElem Around(string name, params XElem[] children) => new() { Name = name, ChildList = [.. children] };

    public IEnumerable<XElem> Descendants()
    {
        if (ChildList is null) yield break;
        foreach (var c in ChildList)
        {
            yield return c;
            foreach (var d in c.Descendants()) yield return d;
        }
    }

    // ───────────── values ─────────────

    public int? Int(string attr) => ParseInt(this[attr]);

    public long? Long(string attr) => long.TryParse(this[attr], NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite, CultureInfo.InvariantCulture, out var v) ? v : null;

    /// <summary>A number; a percentage of a strict file ("75%") gives the thousandths ordinary files write (75000).</summary>
    public double? Double(string attr) => this[attr] is not { Length: > 0 } s ? null
        : s[^1] == '%' ? double.TryParse(s.AsSpan(0, s.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out var percent) ? percent * 1000 : null
        : double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;

    /// <summary>true / 1 / on (also a bare attribute-less element, see <see cref="OnOff"/>).</summary>
    public bool? Bool(string attr) => ParseBool(this[attr]);

    /// <summary>A Word on / off element: &lt;w:b/&gt; = true, &lt;w:b w:val="0"/&gt; = false; null when the child is missing.</summary>
    public bool? OnOff(string child) => Child(child) is { } c ? ParseBool(c["w:val"]) ?? true : null;

    /// <summary>The w:val of a child.</summary>
    public string? Val(string child) => Child(child)?["w:val"];

    public int? IntVal(string child) => ParseInt(Child(child)?["w:val"]);

    /// <summary>Integers as Office writes them; "12.0" and "12.7" (other programs) are cut, a unit suffix of strict files ("12pt") gives twentieths of a point.</summary>
    public static int? ParseInt(string? s)
    {
        if (s is null) return null;
        if (int.TryParse(s, NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite, CultureInfo.InvariantCulture, out var v)) return v;
        if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) && Math.Abs(d) < int.MaxValue) return (int)d;
        if (s.Length > 2 && double.TryParse(s.AsSpan(0, s.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out d))
        {
            var twips = s[^2..] switch { "pt" => d * 20, "in" => d * 1440, "cm" => d * 1440 / 2.54, "mm" => d * 144 / 2.54, "pc" or "pi" => d * 240, _ => double.NaN };
            if (!double.IsNaN(twips) && Math.Abs(twips) < int.MaxValue) return (int)Math.Round(twips);
        }
        return null;
    }

    public static bool? ParseBool(string? s) => s switch
    {
        "1" or "true" or "on" or "t" => true,
        "0" or "false" or "off" or "f" => false,
        _ => null,
    };

    public override string ToString() => $"<{Name}> {Children.Count} children";
}

public readonly record struct XAttr(string Name, string Value);
