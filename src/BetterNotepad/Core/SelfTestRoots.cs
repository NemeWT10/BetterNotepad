#if DEBUG
using System.Diagnostics;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;

namespace BetterNotepad.Core;

/// <summary>
/// Says what still holds an object that should be gone: the shortest chain of references from a static field, a window or the dispatcher. Slow (it walks
/// through everything by reflection) and only asked when a check has failed. What native code holds is not found: then the answer says so.
/// </summary>
internal static class SelfTestRoots
{
    private const BindingFlags Own = BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly;
    private const BindingFlags Shared = BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly;

    private static readonly Dictionary<Type, FieldInfo[]> Fields = [];

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static string Holder(IEnumerable<(string Name, WeakReference Ref)> parts) =>
        string.Join(" ;; ", parts.Select(static p => p.Ref.Target is { } t ? $"{p.Name}: {HolderOf(t)}" : "").Where(static s => s.Length > 0));

    /// <summary>What is still there of closed things after a while of collecting, by name; empty when all of it is gone.</summary>
    public static async Task<string> Left(IReadOnlyCollection<(string Name, WeakReference Ref)> parts, int timeoutMs = 20000)
    {
        var clock = Stopwatch.StartNew();
        while (true)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            var alive = string.Join(", ", parts.Where(static p => p.Ref.IsAlive).Select(static p => p.Name));
            if (alive.Length == 0 || clock.ElapsedMilliseconds > timeoutMs)
            {
                var time = clock.ElapsedMilliseconds;
                if (alive.Length > 0) alive += "; held by: " + Holder(parts);
                if (time > 500) Log.Info($"selftest: closed things {(alive.Length == 0 ? "gone" : "STILL THERE: " + alive)} after {time} ms");
                return alive.Length == 0 ? "" : $"{alive}; methods that wait: {string.Join(" | ", SelfTestWatch.Waiting("").Where(static m => !m.Contains("SelfTest", StringComparison.Ordinal) && !m.StartsWith("<>", StringComparison.Ordinal)))}";
            }
            await Task.Delay(250);
        }
    }

    private sealed record Step(Step? From, string Name, object Target);

    public static string HolderOf(object wanted)
    {
        try
        {
            // the list of unfinished methods exists in the self test only (SelfTestWatch): what is held by nothing else is no fault of the program
            return Search(wanted, watched: false) ?? (Search(wanted, watched: true) is { } only ? "only the watch of the self test: " + only : "nothing managed (native code, or a stack)");
        }
        catch (Exception ex)
        {
            return "not found out: " + ex.Message;
        }
        finally
        {
            Fields.Clear();
        }
    }

    private static string? Search(object wanted, bool watched)
    {
        var seen = new HashSet<object>(ReferenceEqualityComparer.Instance);
        var queue = new Queue<Step>();
        var weak = new List<(Step? From, string Name, System.Collections.IEnumerable Table)>();
        foreach (var assembly in AppDomain.CurrentDomain.GetAssemblies())
        {
            var name = assembly.GetName().Name ?? "";
            if (assembly.IsDynamic || !(name.StartsWith("BetterNotepad", StringComparison.Ordinal) || name.StartsWith("Presentation", StringComparison.Ordinal) || name.StartsWith("Microsoft.Web", StringComparison.Ordinal)
                || name is "WindowsBase" or "System.Private.CoreLib" or "System.Xaml" or "ICSharpCode.AvalonEdit" or "UIAutomationProvider" or "UIAutomationTypes")) continue;
            foreach (var type in Types(assembly))
            {
                if (type.ContainsGenericParameters || type == typeof(SelfTestRoots)) continue;
                foreach (var f in type.GetFields(Shared))
                {
                    if (f.IsLiteral || Plain(f.FieldType) || !watched && f.Name == "s_currentActiveTasks") continue;
                    if (Value(f, null) is { } v) Visit(null, type.Name + "." + f.Name + (f.IsDefined(typeof(ThreadStaticAttribute)) ? " (this thread)" : ""), v);
                }
            }
        }
        if (Application.Current is { } app)
        {
            Visit(null, "App", app);
            Visit(null, "Dispatcher", app.Dispatcher);
            Visit(null, "Thread", Thread.CurrentThread);
        }
        while (queue.Count > 0)
        {
            while (queue.TryDequeue(out var step))
            {
                if (ReferenceEquals(step.Target, wanted)) return Chain(step);
                Inside(step, step.Target, "");
            }
            // tables with weak keys hold a value as long as something else holds its key
            foreach (var (from, name, table) in weak.ToList())
                foreach (var pair in table)
                    if (pair.GetType().GetProperty("Key")?.GetValue(pair) is { } key && seen.Contains(key) && pair.GetType().GetProperty("Value")?.GetValue(pair) is { } kept) Visit(from, $"{name}[of {key.GetType().Name}]", kept);
        }
        return null;

        void Visit(Step? from, string name, object v)
        {
            var type = v.GetType();
            if (Plain(type) || v is WeakReference or MemberInfo or Assembly or Module or Pointer || type.Name.StartsWith("WeakReference", StringComparison.Ordinal)) return;
            if (type.Name.StartsWith("ConditionalWeakTable", StringComparison.Ordinal))
            {
                if (seen.Add(v)) weak.Add((from, name, (System.Collections.IEnumerable)v));
                return;
            }
            if (type.IsValueType)
            {
                // (part of what it lies in)
                Inside(from, v, name);
                return;
            }
            if (seen.Add(v)) queue.Enqueue(new Step(from, name, v));
        }

        void Inside(Step? from, object v, string name)
        {
            if (v is Array array)
            {
                if (Plain(array.GetType().GetElementType()!)) return;
                var i = 0;
                foreach (var item in array)
                {
                    if (item is not null) Visit(from, $"{name}[{i}]", item);
                    i++;
                }
                return;
            }
            for (var type = v.GetType(); type is not null && type != typeof(object); type = type.BaseType)
                foreach (var f in Of(type))
                    if (Value(f, v) is { } inner) Visit(from, name + "." + f.Name, inner);
        }
    }

    private static string Chain(Step last)
    {
        var parts = new List<string>();
        for (Step? s = last; s is not null; s = s.From) parts.Add($"{s.Name} : {s.Target.GetType().Name}");
        parts.Reverse();
        return string.Join(" → ", parts);
    }

    private static FieldInfo[] Of(Type type) => Fields.TryGetValue(type, out var known) ? known : Fields[type] = [.. type.GetFields(Own).Where(static f => !Plain(f.FieldType))];

    private static object? Value(FieldInfo f, object? of)
    {
        try
        {
            if (of is null) RuntimeHelpers.RunClassConstructor(f.DeclaringType!.TypeHandle);
            return f.GetValue(of);
        }
        catch
        {
            return null;
        }
    }

    private static IEnumerable<Type> Types(Assembly a)
    {
        try
        {
            return a.GetTypes();
        }
        catch (ReflectionTypeLoadException ex)
        {
            return ex.Types.OfType<Type>();
        }
    }

    private static bool Plain(Type t) => t.IsPrimitive || t.IsEnum || t.IsPointer || t.IsByRefLike || t == typeof(string) || t == typeof(decimal) || t == typeof(IntPtr) || typeof(MemberInfo).IsAssignableFrom(t);
}
#endif
