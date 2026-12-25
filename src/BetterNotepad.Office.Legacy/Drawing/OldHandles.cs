using System.Globalization;

namespace BetterNotepad.Office.Legacy.Drawing;

/// <summary>
/// The yellow handles of arrows and other shapes whose old value counts along the whole side, in 21600ths, and whose new one counts in
/// hundred thousandths of the shorter side. Without a value the old defaults hold, which are not the new ones.
/// </summary>
internal static class OldHandles
{
    private const double Old = 21600, New = 100000;

    /// <param name="Tall">The first value runs from top to bottom.</param>
    /// <param name="FromEnd">It is measured from the far end.</param>
    /// <param name="Shaft">There is a second one: how thick the shaft of the arrow is.</param>
    private readonly record struct Kind(bool Tall, bool FromEnd, bool Shaft)
    {
        public int Default => FromEnd ? 16200 : 5400;
    }

    private const int DefaultShaft = 5400;

    private static Kind? Of(string preset) => preset switch
    {
        "hexagon" or "parallelogram" => new Kind(false, false, false),
        "homePlate" or "chevron" => new Kind(false, true, false),
        "rightArrow" => new Kind(false, true, true),
        "leftArrow" => new Kind(false, false, true),
        "downArrow" => new Kind(true, true, true),
        "upArrow" => new Kind(true, false, true),
        _ => null,
    };

    public static bool Knows(string preset) => Of(preset) is not null;

    /// <summary>a:avLst for the old values (null = not there); null when the shape is none of these or has no size.</summary>
    public static string? Read(string preset, int? first, int? second, double width, double height)
    {
        if (Of(preset) is not { } k || !(width > 0 && height > 0)) return null;
        var along = (first ?? k.Default) / Old;
        var head = Math.Round((k.FromEnd ? 1 - along : along) * (k.Tall ? height : width) / Math.Min(width, height) * New);
        if (!k.Shaft) return string.Create(CultureInfo.InvariantCulture, $"<a:avLst><a:gd name=\"adj\" fmla=\"val {(long)head}\"/></a:avLst>");
        var shaft = Math.Round((1 - 2 * (second ?? DefaultShaft) / Old) * New);
        return string.Create(CultureInfo.InvariantCulture, $"<a:avLst><a:gd name=\"adj1\" fmla=\"val {(long)shaft}\"/><a:gd name=\"adj2\" fmla=\"val {(long)head}\"/></a:avLst>");
    }

    /// <summary>The old values for new ones.</summary>
    public static (int First, int? Second) Write(string preset, IReadOnlyDictionary<string, double> handles, double width, double height)
    {
        var k = Of(preset)!.Value;
        var head = handles.TryGetValue(k.Shaft ? "adj2" : "adj", out var h) ? h : preset switch { "hexagon" or "parallelogram" => 25000, _ => 50000 };
        var along = head / New * Math.Min(width, height) / Math.Max(1e-6, k.Tall ? height : width);
        var first = (int)Math.Round(Math.Clamp(k.FromEnd ? 1 - along : along, 0, 1) * Old);
        return (first, k.Shaft ? (int)Math.Round(Math.Clamp(0.5 - (handles.TryGetValue("adj1", out var s) ? s : 50000) / New / 2, 0, 0.5) * Old) : null);
    }
}
