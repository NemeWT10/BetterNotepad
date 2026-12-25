using System.Collections.Immutable;
using System.Globalization;
using System.IO.Compression;
using BetterNotepad.Slides.Editing;

namespace BetterNotepad.Slides.Timing;

/// <summary>
/// The effects PowerPoint offers, with the movements each is made of. They are stored packed, one line for each class, preset and subtype:
/// the effect's p:cTn with @ in place of its target. Unpacked when first asked for.
/// </summary>
public static class EffectGallery
{
    /// <param name="ForText">It changes only letters (bold, underline): the shape behind them is not part of it.</param>
    /// <param name="Listed">It has an entry in the build list; changes of fill and line have none.</param>
    internal sealed record Template(EffectClass Class, int Preset, int Subtype, string Name, bool ForText, bool Listed, string Xml);

    private static Dictionary<(EffectClass, int, int), Template>? _templates;
    private static ImmutableArray<EffectInfo> _infos;

    /// <summary>About a megabyte once unpacked. Two threads may unpack it at the same time: both get the same.</summary>
    private static Dictionary<(EffectClass, int, int), Template> Templates => _templates ??= Load();

    /// <summary>Lets go of the unpacked effects (no presentation is open any more); they are unpacked again when needed.</summary>
    public static void Release() => _templates = null;

    private static ImmutableArray<EffectInfo> Infos() =>
        [.. Templates.Values.GroupBy(static t => (t.Class, t.Preset)).Select(static g => new EffectInfo(g.Key.Class, g.Key.Preset, g.First().Name, g.Count() == 1 ? [] : [.. g.Select(static t => t.Subtype)], SlideTiming.ReadEffect(TimingWriter.Wrap(g.First().Xml.Replace("@", "<p:spTgt spid=\"1\"/>", StringComparison.Ordinal)))!.Duration))];

    public static ImmutableArray<EffectInfo> All
    {
        get
        {
            if (_infos.IsDefault) ImmutableInterlocked.InterlockedInitialize(ref _infos, Infos());
            return _infos;
        }
    }

    /// <summary>By the numbers files have for it (presetClass, presetID).</summary>
    public static EffectInfo? Find(EffectClass effect, int preset) => All.FirstOrDefault(e => e.Class == effect && e.Preset == preset);

    /// <summary>The effect with this subtype, else its usual one.</summary>
    internal static Template? Of(EffectClass effect, int preset, int? subtype) => subtype is { } s && Templates.TryGetValue((effect, preset, s), out var t) ? t : Templates.Values.FirstOrDefault(x => x.Class == effect && x.Preset == preset);

    private static Dictionary<(EffectClass, int, int), Template> Load()
    {
        using var packed = typeof(EffectGallery).Assembly.GetManifestResourceStream("BetterNotepad.Slides.effects.gz")!;
        using var reader = new StreamReader(new GZipStream(packed, CompressionMode.Decompress));
        var all = new Dictionary<(EffectClass, int, int), Template>();
        while (reader.ReadLine() is { } line)
        {
            var p = line.Split('\t');
            var t = new Template(p[0] switch { "emph" => EffectClass.Emphasis, "exit" => EffectClass.Exit, "path" => EffectClass.Motion, _ => EffectClass.Entrance }, int.Parse(p[1], CultureInfo.InvariantCulture), int.Parse(p[2], CultureInfo.InvariantCulture), p[3], p[4] == "t", p[4] != "-", p[5]);
            all.Add((t.Class, t.Preset, t.Subtype), t);
            // the wheel is there with one spoke; the others differ from it only in their number
            if (t is not { Preset: 21, Class: EffectClass.Entrance or EffectClass.Exit }) continue;
            foreach (var spokes in new[] { 2, 3, 4, 8 })
                all.Add((t.Class, t.Preset, spokes), t with { Subtype = spokes, Xml = t.Xml.Replace("presetSubtype=\"1\"", $"presetSubtype=\"{spokes}\"", StringComparison.Ordinal).Replace("wheel(1)", $"wheel({spokes})", StringComparison.Ordinal) });
        }
        return all;
    }
}
