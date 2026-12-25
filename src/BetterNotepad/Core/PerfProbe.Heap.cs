using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Media.Imaging;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Core;

/// <summary>Who holds the managed memory, by name: every static field with what is reached from it first, and the largest single things.</summary>
internal static partial class PerfProbe
{
    /// <summary>
    /// Goes through everything that can be reached from static fields and the window. Sizes are close, not exact; what several fields hold counts
    /// for the first of them, our own libraries before the runtime. A class that has not been used yet is left out: asking for its fields makes
    /// it start, which shows in what the thread allocates.
    /// </summary>
    private static void HeapByHolder(MainWindow w, int most = 30)
    {
        var seen = new HashSet<object>(ReferenceEqualityComparer.Instance);
        var holders = new List<(string Name, long Bytes, int Objects)>();
        var large = new List<(string Name, long Bytes)>();
        var fields = new Dictionary<Type, FieldInfo[]>();
        var kinds = new Dictionary<Type, (long Bytes, int Count)>();

        void Follow(string name, object? root)
        {
            if (!Counts(root) || !seen.Add(root!)) return;
            var next = new Queue<object>();
            var ways = new Dictionary<object, (object From, string By)>(ReferenceEqualityComparer.Instance);
            next.Enqueue(root!);
            long bytes = 0;
            var objects = 0;
            while (next.TryDequeue(out var o))
            {
                objects++;
                var size = SizeOf(o);
                bytes += size;
                var kind = o.GetType();
                kinds[kind] = kinds.TryGetValue(kind, out var k) ? (k.Bytes + size, k.Count + 1) : (size, 1);
                if (size >= 60_000) large.Add(($"{Named(o)} in {name}{Way(o)}", size));
                if (o is string) continue;
                if (o is Array array)
                {
                    var item = array.GetType().GetElementType()!;
                    if (item.IsPrimitive || item.IsPointer || item.IsEnum) continue;
                    foreach (var x in array)
                        if (Counts(x) && (item.IsValueType || seen.Add(x!)))
                        {
                            ways[x!] = (o, "[]");
                            next.Enqueue(x!);
                        }
                    continue;
                }
                foreach (var f in FieldsOf(o.GetType()))
                    if (f.GetValue(o) is { } x && Counts(x) && (f.FieldType.IsValueType || seen.Add(x)))
                    {
                        ways[x] = (o, f.Name);
                        next.Enqueue(x);
                    }
            }
            holders.Add((name, bytes, objects));

            // the last steps to it
            string Way(object o)
            {
                var steps = new List<string>();
                for (var at = o; steps.Count < 7 && ways.TryGetValue(at, out var from); at = from.From) steps.Add($"{from.From.GetType().Name}.{from.By}");
                steps.Reverse();
                return steps.Count == 0 ? "" : ": … " + string.Join(" → ", steps);
            }
        }

        FieldInfo[] FieldsOf(Type type)
        {
            if (fields.TryGetValue(type, out var known)) return known;
            var all = new List<FieldInfo>();
            for (var t = type; t is not null && t != typeof(object); t = t.BaseType)
                all.AddRange(t.GetFields(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly)
                    .Where(static f => !f.FieldType.IsPrimitive && !f.FieldType.IsPointer && !f.FieldType.IsFunctionPointer && !f.FieldType.IsEnum && !f.FieldType.IsByRefLike));
            return fields[type] = [.. all];
        }

        static bool Counts(object? o) => o is not (null or Type or Pointer or MemberInfo or Assembly or Module or WeakReference) && o.GetType() is var t && !t.IsPrimitive && !t.IsEnum
            && !(t.FullName is { } n && (n.StartsWith("System.WeakReference", StringComparison.Ordinal) || n.StartsWith("System.Reflection", StringComparison.Ordinal) || n.Contains("PerfProbe", StringComparison.Ordinal)));

        var assemblies = AppDomain.CurrentDomain.GetAssemblies();
        int Rank(Assembly a) => a.GetName().Name is var n && n!.StartsWith("BetterNotepad.Slides", StringComparison.Ordinal) ? 0 : n.StartsWith("BetterNotepad.Office", StringComparison.Ordinal) ? 1 : n.StartsWith("BetterNotepad", StringComparison.Ordinal) ? 2 : 3;
        var asleep = 0;
        foreach (var a in assemblies.OrderBy(Rank))
        {
            if (a.IsDynamic || a.GetName().Name!.StartsWith("Microsoft.Web", StringComparison.Ordinal)) continue;
            foreach (var t in TypesOf(a, []))
            {
                if (t.ContainsGenericParameters || t.FullName?.Contains("PerfProbe", StringComparison.Ordinal) == true) continue;
                foreach (var f in t.GetFields(BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly))
                {
                    if (f.IsLiteral || f.FieldType.IsPrimitive || f.FieldType.IsPointer || f.FieldType.IsByRefLike || f.FieldType.IsFunctionPointer) continue;
                    try
                    {
                        var before = GC.GetAllocatedBytesForCurrentThread();
                        var value = f.GetValue(null);
                        if (GC.GetAllocatedBytesForCurrentThread() - before > 400 + (f.FieldType.IsValueType ? 1000 : 0))
                        {
                            asleep++;
                            break;
                        }
                        Follow($"{a.GetName().Name}: {t.Name}.{f.Name}", value);
                    }
                    catch (Exception ex) when (ex is TargetInvocationException or TypeInitializationException or NotSupportedException or FieldAccessException or InvalidOperationException)
                    {
                        // a class that does not start here
                    }
                }
            }
        }
        Follow("main window", w);

        Line($"managed memory by holder: {holders.Sum(static h => h.Bytes) / 1048576.0:0.0} MB found in {holders.Sum(static h => h.Objects)} objects, heap {GC.GetTotalMemory(false) / 1048576.0:0.0} MB ({asleep} classes not used yet)");
        foreach (var by in holders.GroupBy(static h => h.Name.Split(':')[0]).OrderByDescending(static g => g.Sum(static h => h.Bytes)).Take(12)) Line($"  {by.Sum(static h => h.Bytes) / 1024.0,8:0} KB  {by.Key}");
        Line("  one by one:");
        foreach (var (name, bytes, objects) in holders.OrderByDescending(static h => h.Bytes).Take(most)) Line($"  {bytes / 1024.0,8:0} KB  {name} ({objects} objects)");
        Line("  by class:");
        foreach (var (kind, (bytes, count)) in kinds.OrderByDescending(static k => k.Value.Bytes).Take(22)) Line($"  {bytes / 1024.0,8:0} KB  {kind.Name}{(kind.IsGenericType ? "<" + string.Join(", ", kind.GetGenericArguments().Select(static g => g.Name)) + ">" : "")} × {count}");
        Line("  largest things:");
        foreach (var (name, bytes) in large.OrderByDescending(static l => l.Bytes).Take(15)) Line($"  {bytes / 1024.0,8:0} KB  {name}");

        static string Named(object o) => o is Array a ? $"{a.GetType().GetElementType()!.Name}[{a.Length}]" : o is BitmapSource b ? $"{o.GetType().Name} {b.PixelWidth} × {b.PixelHeight}" : o.GetType().Name;

        long SizeOf(object o) => o switch
        {
            string s => 22 + 2L * s.Length,
            Array { Rank: 1 } a => 24 + (a.GetType().GetElementType() is { IsValueType: true } item ? a.Length * (long)(item.IsPrimitive ? Marshal.SizeOf(item == typeof(char) ? typeof(short) : item == typeof(bool) ? typeof(byte) : item) : 8 * Math.Max(1, FieldsOf(item).Length + 1)) : 8L * a.Length),
            BitmapSource b => b.CheckAccess() || b.IsFrozen ? b.PixelWidth * (long)b.PixelHeight * Math.Max(1, b.Format.BitsPerPixel / 8) : 0,
            _ => 24 + 8L * FieldsOf(o.GetType()).Length,
        };
    }

    /// <summary>The classes of a library, without those that cannot be loaded; what is wrong with these goes into the list.</summary>
    private static IEnumerable<Type> TypesOf(Assembly a, List<string> bad)
    {
        try
        {
            return a.GetTypes();
        }
        catch (ReflectionTypeLoadException ex)
        {
            bad.AddRange(ex.LoaderExceptions.Select(x => $"{a.GetName().Name}: {x?.GetType().Name} {(x as TypeLoadException)?.TypeName}{(x as System.IO.FileNotFoundException)?.FileName} {x?.Message}").Distinct());
            return ex.Types.OfType<Type>();
        }
    }
}
