using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// On while the current thread draws pages for paper or a PDF. Whoever draws documents asks it: pictures are then decoded at once and
/// sharp enough for paper instead of in the background, and glyph runs carry the characters they stand for (so that text copied out of
/// a PDF is exact). The PDF writer and the print paginator turn it on themselves; drawings on other threads are not affected.
/// </summary>
public sealed class PrintScope : IDisposable
{
    [ThreadStatic] private static PrintScope? _current;

    private readonly PrintScope? _outer;

    private PrintScope(double dpi)
    {
        Dpi = Math.Clamp(dpi, 36, 1200);
        _outer = _current;
        _current = this;
    }

    /// <summary>Glyph runs drawn with exactly this brush cannot be seen, but are found and copied: for letters painted as shapes.</summary>
    public static Brush Unseen { get; } = MakeUnseen();

    private static SolidColorBrush MakeUnseen()
    {
        var b = new SolidColorBrush(Colors.Transparent);
        b.Freeze();
        return b;
    }

    public static bool IsOn => _current is not null;

    /// <summary>Picture pixels per point of the page, null when the thread is not printing.</summary>
    public static double? PixelsPerPoint => _current?.Dpi / 72;

    private double Dpi { get; }

    /// <param name="dpi">How sharp pictures are wanted; pictures with fewer pixels stay as they are.</param>
    public static PrintScope Enter(double dpi) => new(dpi);

    /// <summary>The last two things a glyph run wants to know about its text: the characters, and which glyph each belongs to.</summary>
    /// <param name="said">The text of every glyph; null (or another number of them) = nothing to say.</param>
    public static (char[]? Characters, ushort[]? Clusters) Characters(IReadOnlyList<string>? said, int glyphs)
    {
        if (said is null || said.Count != glyphs) return default;
        var characters = string.Concat(said).ToCharArray();
        return (characters, characters.Length == glyphs ? null : [.. said.SelectMany((s, i) => Enumerable.Repeat((ushort)i, s.Length))]);
    }

    public void Dispose()
    {
        if (ReferenceEquals(_current, this)) _current = _outer;
    }
}
