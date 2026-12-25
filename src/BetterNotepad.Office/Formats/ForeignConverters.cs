namespace BetterNotepad.Office.Formats;

/// <summary>Which converter reads and writes a format. Filled when the converter process starts; a library is loaded only when its format is asked for.</summary>
public static class ForeignConverters
{
    private static readonly Dictionary<ForeignFormat, Func<IForeignConverter>> Known = [];

    public static void Register(Func<IForeignConverter> make, params ReadOnlySpan<ForeignFormat> formats)
    {
        foreach (var f in formats) Known[f] = make;
    }

    public static bool Knows(ForeignFormat format) => Known.ContainsKey(format);

    /// <exception cref="ForeignException">Nobody brings this format.</exception>
    public static IForeignConverter For(ForeignFormat format) =>
        Known.TryGetValue(format, out var make) ? make() : throw new ForeignException(ForeignProblem.Unsupported, $"{format} files are not supported.");
}
