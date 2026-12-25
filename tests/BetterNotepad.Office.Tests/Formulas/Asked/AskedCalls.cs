using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Makes up calls of every function: arguments of the right kind most of the time, awkward ones in between. The same ones on every run.</summary>
internal static class AskedCalls
{
    private static readonly Dictionary<string, string[]> Pools = ReadPools();

    public static readonly List<(string Name, string[] Kinds)> Shapes = [.. ReadShapes()];

    /// <summary>Functions that would fill the sheet, or take minutes, with the sizes of the awkward ones.</summary>
    private static readonly HashSet<string> Sized = ["BINOM.DIST", "BINOMDIST", "BINOM.DIST.RANGE", "BINOM.INV", "CRITBINOM", "NEGBINOM.DIST", "NEGBINOMDIST", "HYPGEOM.DIST", "HYPGEOMDIST", "POISSON.DIST", "POISSON", "CHISQ.INV", "CHISQ.INV.RT", "CHIINV", "GAMMA.INV", "GAMMAINV", "BETA.INV", "BETAINV", "T.INV", "TINV", "T.INV.2T", "F.INV", "F.INV.RT", "FINV", "CUMIPMT", "CUMPRINC", "COMBIN", "COMBINA", "PERMUT", "WORKDAY", "WORKDAY.INTL", "NETWORKDAYS", "NETWORKDAYS.INTL", "DB", "DDB", "VDB", "SEQUENCE", "MUNIT", "MAKEARRAY", "EXPAND", "WRAPROWS", "WRAPCOLS", "REPT", "OFFSET", "RANDARRAY"];

    private static Dictionary<string, string[]> ReadPools()
    {
        var pools = new Dictionary<string, string[]>();
        foreach (var line in File.ReadLines(Path.Combine(Asked.Folder(), "pools.txt")))
        {
            if (line.Length == 0 || line[0] == '#') continue;
            var parts = line.Split('\t');
            pools[parts[0]] = [.. parts.Skip(1).SelectMany(p => p.StartsWith('@') ? pools[p[1..]] : [p])];
        }
        return pools;
    }

    private static IEnumerable<(string, string[])> ReadShapes()
    {
        foreach (var line in File.ReadLines(Path.Combine(Asked.Folder(), "calls.txt")))
        {
            if (line.Length == 0 || line[0] == '#') continue;
            var colon = line.LastIndexOf(':');
            foreach (var name in line[(colon + 1)..].Split(' ', StringSplitOptions.RemoveEmptyEntries)) yield return (name, line[..colon].Split(' '));
        }
    }

    /// <summary>A line with "<kind>" stands for all lines with each of the pool's choices in its place.</summary>
    public static IEnumerable<string> Expand(string line)
    {
        var from = -1;
        while ((from = line.IndexOf('<', from + 1)) >= 0)
        {
            var to = line.IndexOf('>', from);
            if (to < 0 || !Pools.TryGetValue(line[(from + 1)..to], out var pool)) continue;
            return pool.SelectMany(p => Expand(line[..from] + p + line[(to + 1)..]));
        }
        return [line];
    }

    public static List<string> Make(int perArgument, int seed)
    {
        var calls = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var random = new Random(seed);
        foreach (var (name, kinds) in Shapes)
        {
            var wanted = 12 + perArgument * kinds.Length;
            for (var tries = 0; wanted > 0 && tries < 4000; tries++)
            {
                var arguments = new List<string>();
                var repeats = 0;
                for (var k = 0; k < kinds.Length; k++)
                {
                    var kind = kinds[k];
                    if (kind[0] is '[' or '(' && random.Next(3) == 0) break;
                    arguments.Add(Pick(name, kind.Trim('[', ']', '('), kind[0] == '['));
                    if (kind[0] == '(' && ++repeats < 3) k--;
                }
                var text = name + "(" + string.Join(',', arguments) + ")";
                if (!seen.Add(text)) continue;
                calls.Add(text);
                wanted--;
            }
        }
        return calls;

        string Pick(string name, string kind, bool optional)
        {
            var r = random.Next(100);
            if (optional && r < 6) return "";
            var pool = Pools[r < 26 ? "awkward" : kind];
            var a = pool[random.Next(pool.Length)];
            return Sized.Contains(name) && a is "1E+10" or "1E+300" or "2^31" or "1E+15" or "1000000" or "\"2024-03-15\"" ? "2" : a;
        }
    }
}
