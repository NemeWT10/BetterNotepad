namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>Character properties: one number each, 0 = what \plain gives.</summary>
internal enum Ch
{
    /// <summary>Number in the font table + 1.</summary>
    Font, FontHigh, FontAsia, FontCs,
    Bold, BoldCs, Italic, ItalicCs, Caps, SmallCaps, Strike, DoubleStrike, Outline, Shadow, Emboss, Imprint, NoProof, Hidden, WebHidden, Rtl,
    /// <summary>Number in the color table (0 = automatic).</summary>
    Color,
    /// <summary>Twips.</summary>
    Spacing,
    /// <summary>Percent, 0 = 100.</summary>
    Scale,
    /// <summary>Half-points, as the next three.</summary>
    Kern, Position, Size, SizeCs,
    Highlight,
    /// <summary>Number in <see cref="RtfChars.Underlines"/>.</summary>
    Underline, UnderlineColor,
    /// <summary>1 = super, 2 = sub.</summary>
    Vertical, Emphasis, Effect,
    /// <summary>Border, shading: numbers of what is kept in <see cref="RtfStore"/>.</summary>
    Border, Shade,
    Language, LanguageAsia, LanguageCs,
    /// <summary>Number of the character style + 1.</summary>
    Style,
    // revisions: 1 = on, author + 1, date
    Inserted, InsertedBy, InsertedAt, Deleted, DeletedBy, DeletedAt,
    Count,
}

/// <summary>Paragraph properties: one number each, 0 = what \pard gives.</summary>
internal enum Pa
{
    Style,
    /// <summary>1 = center, 2 = right, 3 = justified, 4 = distributed.</summary>
    Align,
    /// <summary>Twips.</summary>
    Left, Right, First,
    /// <summary>Hundredths of a character.</summary>
    CharLeft, CharRight, CharFirst,
    Before, After, LinesBefore, LinesAfter, AutoBefore, AutoAfter,
    Line, LineMultiple,
    KeepLines, KeepNext, PageBefore,
    /// <summary>1 = on, 2 = off, 0 = as the document says.</summary>
    Widow,
    NoHyphens, Contextual, NoLineNumbers,
    /// <summary>Level + 1.</summary>
    Outline,
    Tabs, Frame, Shade,
    BorderTop, BorderLeft, BorderBottom, BorderRight, BorderBetween, BorderBar,
    /// <summary>Number of the list (\ls), and level.</summary>
    List, Level,
    /// <summary>A list of the older kind (\pn): number in the store.</summary>
    OldList,
    Rtl, Mirror, NoGrid, NoAdjust,
    /// <summary>1 = top, 2 = center, 3 = baseline, 4 = bottom.</summary>
    LetterAlign,
    // where the paragraph stands: not part of its look
    InTable, Depth, TableStyle,
    Count,
}

/// <summary>A line around something.</summary>
internal readonly record struct RtfBorder(string Line, int Width, int Space, int Color, bool Shadow)
{
    /// <summary>One that has just been named: three quarters of a point wide as soon as it gets a line.</summary>
    public static readonly RtfBorder New = new("nil", 15, 0, 0, false);
}

/// <summary>Background: pattern as OOXML names it, color of the pattern, color behind it (numbers in the color table).</summary>
internal readonly record struct RtfShade(string? Pattern, int Percent, int Front, int Back);

internal readonly record struct RtfTab(int Position, string Kind, string? Leader);

internal readonly record struct RtfFrame(int Width, int Height, string? HorizontalFrom, string? VerticalFrom, string? AlignX, string? AlignY, int? X, int? Y, int GapX, int GapY, string? Wrap, int DropLines, int DropKind, bool Locked);

/// <summary>A list as WordPad and Word up to 95 write it, with every paragraph.</summary>
internal sealed record RtfOldList(int Level, int Format, int Start, string Before, string After, int Indent, bool Hanging, int Font, int Align);

/// <summary>Keeps what does not fit into a number, each thing once: the number of it is what properties hold.</summary>
internal sealed class RtfStore
{
    private readonly List<object> _items = [];
    private readonly Dictionary<object, int> _numbers = [];

    public int Add(object item)
    {
        if (_numbers.TryGetValue(item, out var n)) return n;
        _items.Add(item);
        return _numbers[item] = _items.Count;
    }

    public T? Get<T>(int number) where T : class => number > 0 && number <= _items.Count ? _items[number - 1] as T : null;

    public T Value<T>(int number) where T : struct => number > 0 && number <= _items.Count && _items[number - 1] is T t ? t : default;
}

/// <summary>Tab stops in their order, comparable as a whole.</summary>
internal sealed record RtfTabs(string Key, RtfTab[] Stops)
{
    public static RtfTabs Of(IEnumerable<RtfTab> tabs)
    {
        var stops = tabs.OrderBy(static t => t.Position).ToArray();
        return new RtfTabs(string.Join(';', stops.Select(static t => $"{t.Position},{t.Kind},{t.Leader}")), stops);
    }

    public bool Equals(RtfTabs? other) => other?.Key == Key;

    public override int GetHashCode() => Key.GetHashCode(StringComparison.Ordinal);
}
