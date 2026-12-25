using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

/// <summary>Levels of a list the app offers; its name is what a gallery shows ("1.", "a)", "•").</summary>
public sealed record ListTemplate(string Name, NumberLevel[] Levels, bool MultiLevel = false)
{
    public bool IsBullet => Levels[0].Format == "bullet";
}

/// <summary>The bullets, numbers and multilevel lists of the galleries, with the indents Word gives them.</summary>
public static class ListTemplates
{
    private static readonly (string Name, string Text, string? Font)[] BulletCharacters =
    [
        ("•", "\uF0B7", "Symbol"), ("o", "o", "Courier New"), ("▪", "\uF0A7", "Wingdings"), ("➢", "\uF0D8", "Wingdings"), ("✓", "\uF0FC", "Wingdings"), ("❖", "\uF076", "Wingdings"), ("–", "–", null),
    ];

    public static IReadOnlyList<ListTemplate> Bullets { get; } = [.. BulletCharacters.Select(b => Bullet(b.Name))];

    public static IReadOnlyList<ListTemplate> Numbers { get; } =
    [
        Number("1.", "decimal", "."), Number("1)", "decimal", ")"), Number("I.", "upperRoman", "."), Number("A.", "upperLetter", "."), Number("a)", "lowerLetter", ")"), Number("a.", "lowerLetter",
            "."),
        Number("i.", "lowerRoman", "."),
    ];

    /// <summary>"1) a) i)", "1. 1.1. 1.1.1.", bullets, and the numbered headings "1 1.1 1.1.1" (their levels belong to the heading styles).</summary>
    public static IReadOnlyList<ListTemplate> MultiLevel { get; } = [Outline(), Legal(), Diamonds(), Headings()];

    /// <summary>A list with this character as bullet of the first level; deeper levels go on with the usual ones.</summary>
    public static ListTemplate Bullet(string bullet)
    {
        var i = Array.FindIndex(BulletCharacters, b => b.Name == bullet || b.Text == bullet);
        var first = i >= 0 ? BulletCharacters[i] : (bullet, bullet, null);
        return new ListTemplate(bullet, [.. Enumerable.Range(0, 9).Select(l =>
        {
            var (_, text, font) = l == 0 ? first : BulletCharacters[l % 3];
            return Level(l, "bullet", text, 720 * (l + 1), 360) with { Run = font is null ? RunProps.Empty : new RunProps { Fonts = new WFonts { Ascii = font, HAnsi = font,
                Complex = font == "Courier New" ? font : null, Hint = "default" } } };
        })]);
    }

    public static ListTemplate? ByName(string name) => Bullets.Concat(Numbers).Concat(MultiLevel).FirstOrDefault(t => t.Name == name);

    private static NumberLevel Level(int index, string format, string text, int left, int hanging) => new()
    {
        Index = index, Format = format, Text = text, Para = new ParaProps { IndentStart = left, IndentFirst = -hanging },
    };

    /// <summary>The usual sequence below the first level: a. i. 1. a. i. …</summary>
    private static ListTemplate Number(string name, string format, string end)
    {
        string[] formats = ["decimal", "lowerLetter", "lowerRoman"];
        return new ListTemplate(name, [.. Enumerable.Range(0, 9).Select(l =>
        {
            var level = Level(l, l == 0 ? format : formats[l % 3], $"%{l + 1}" + (l == 0 ? end : "."), 720 * (l + 1), l % 3 == 2 ? 180 : 360);
            return l % 3 == 2 ? level with { Align = ParaAlign.Right } : level;
        })]);
    }

    private static ListTemplate Outline()
    {
        string[] formats = ["decimal", "lowerLetter", "lowerRoman"];
        return new ListTemplate("1) a) i)", [.. Enumerable.Range(0, 9).Select(l => Level(l, formats[l % 3], l < 3 ? $"%{l + 1})" : l < 6 ? $"(%{l + 1})" : $"%{l + 1}.", 360 * (l + 1), 360))], true);
    }

    private static ListTemplate Legal() => new("1. 1.1. 1.1.1.", [.. Enumerable.Range(0, 9).Select(l =>
        Level(l, "decimal", string.Concat(Enumerable.Range(1, l + 1).Select(n => $"%{n}.")), new[] { 360, 792, 1224, 1728, 2232, 2736, 3240, 3744, 4320 }[l], new[] { 360, 432, 504, 648, 792, 936,
            1080, 1224, 1440 }[l]))], true);

    private static ListTemplate Diamonds() => new("❖ ➢ ▪", [.. Enumerable.Range(0, 9).Select(l =>
    {
        var text = new[] { "\uF076", "\uF0D8", "\uF0A7", "\uF0B7", "\uF0A8", "\uF0D8", "\uF0A7", "\uF0B7", "\uF0A8" }[l];
        var font = text is "\uF0B7" or "\uF0A8" ? "Symbol" : "Wingdings";
        return Level(l, "bullet", text, 360 * (l + 1), 360) with { Run = new RunProps { Fonts = new WFonts { Ascii = font, HAnsi = font, Hint = "default" } } };
    })], true);

    private static ListTemplate Headings() => new("1 Heading 1.1 Heading", [.. Enumerable.Range(0, 9).Select(l =>
        Level(l, "decimal", string.Join('.', Enumerable.Range(1, l + 1).Select(n => $"%{n}")), new[] { 432, 576, 720, 864, 1008, 1152, 1296, 1440, 1584 }[l], new[] { 432, 576, 720, 864, 1008, 1152,
            1296, 1440, 1584 }[l])
            with { ParagraphStyle = $"heading {l + 1}" })], true); // the name; the id in the document is looked up when it is used
}

/// <summary>The numbers of list paragraphs as shown.</summary>
public static class ListLabels
{
    /// <summary>The label of every list paragraph of a story ("2.1.", "•"); symbol font characters are given as ordinary bullets.</summary>
    public static Dictionary<BlockPath, string> Of(WordDocument d, StoryId story) => Of(d, d.Paragraphs(story));

    internal static Dictionary<BlockPath, string> Of(WordDocument d, IEnumerable<(BlockPath Path, Paragraph Paragraph)> paragraphs)
    {
        var labels = new Dictionary<BlockPath, string>();
        var counter = new ListCounter(d.Numbering);
        foreach (var (path, p) in paragraphs)
        {
            var f = d.Styles.Resolve(p.Props);
            if (f.NumId > 0 && counter.Next(f.NumId, f.NumLevel) is { } label) labels[path] = Readable(label);
        }
        return labels;
    }

    private static string Readable(string label) => label switch
    {
        "\uF0B7" => "•", "\uF0A7" => "▪", "\uF0D8" => "➢", "\uF0FC" => "✓", "\uF076" => "❖", "\uF0A8" => "◆", _ => label.Any(c => c is >= '\uF000' and <= '\uF0FF') ? "•" : label,
    };
}
