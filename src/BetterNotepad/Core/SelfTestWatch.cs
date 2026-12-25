#if DEBUG
using System.Reflection;
using System.Runtime.CompilerServices;

namespace BetterNotepad.Core;

/// <summary>
/// Notices when the self test stands still and says at which await: the runtime keeps a list of all async methods that have begun and not ended when it is
/// told to (it does so for debuggers). When the methods of the self test stay where they are for a while, the whole list goes into the log.
/// </summary>
internal static class SelfTestWatch
{
    private static readonly TimeSpan Patience = TimeSpan.FromSeconds(40), End = TimeSpan.FromSeconds(200);

    public static void Start()
    {
        const BindingFlags hidden = BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public;
        if (typeof(Task).GetField("s_asyncDebuggingEnabled", hidden) is not { } on || typeof(Task).GetField("s_currentActiveTasks", hidden) is not { } list) return;
        on.SetValue(null, true);
        new Thread(() =>
        {
            var last = "";
            var since = Environment.TickCount64;
            var told = false;
            while (true)
            {
                Thread.Sleep(1000);
                var pending = Pending(list);
                var now = string.Join("; ", pending.Where(static p => p.Contains("SelfTest", StringComparison.Ordinal)));
                if (now != last) (last, since, told) = (now, Environment.TickCount64, false);
                if (told && Environment.TickCount64 - since > End.TotalMilliseconds)
                {
                    // nobody would learn anything from waiting on
                    Log.Error($"SELFTEST FAIL: stood still for {End.TotalSeconds:0} s at {now}");
                    Environment.Exit(3);
                }
                if (told || now.Length == 0 || Environment.TickCount64 - since < Patience.TotalMilliseconds) continue;
                told = true;
                // a test that waits for something that never comes is one thing, a window that does not answer another
                var answers = App.Current.Dispatcher.InvokeAsync(static () => { }, System.Windows.Threading.DispatcherPriority.Input).Task.Wait(3000);
                Log.Warn($"selftest: stands still for {Patience.TotalSeconds:0} s, the window {(answers ? "answers" : "DOES NOT ANSWER")}; pending: " + string.Join(" | ", pending));
            }
        }) { IsBackground = true, Name = "Self test watch" }.Start();
    }

    /// <summary>The async methods of one class that have begun and not ended.</summary>
    public static IReadOnlyList<string> Waiting(string type) =>
        typeof(Task).GetField("s_currentActiveTasks", BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public) is { } list ? [.. Pending(list).Where(p => type.Length == 0 || p.StartsWith(type + ".", StringComparison.Ordinal))] : [];

    /// <summary>"HtmlSelfTest.LinkChecks at await 7": async methods that wait, with the number of the await in the order of the source.</summary>
    private static List<string> Pending(FieldInfo list)
    {
        var found = new List<string>();
        try
        {
            if (list.GetValue(null) is not Dictionary<int, Task> tasks) return found;
            Task[] all;
            lock (tasks) all = [.. tasks.Values];
            foreach (var t in all)
            {
                if (t.IsCompleted || t.GetType().GetField("StateMachine", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic) is not { } machine || machine.GetValue(t) is not { } m) continue;
                var type = m.GetType();
                var state = type.GetField("<>1__state")?.GetValue(m);
                if (state is not (>= 0 and int at)) continue;
                var values = type.GetFields(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic).Where(static f => f.FieldType == typeof(string) || f.FieldType == typeof(int) && !f.Name.StartsWith("<>", StringComparison.Ordinal))
                    .Select(f => f.GetValue(m)?.ToString()).Where(static v => v is { Length: > 0 and < 120 }).Take(3);
                found.Add($"{type.DeclaringType?.Name}.{type.Name} at await {at} ({string.Join(", ", values)})");
            }
        }
        catch (Exception ex) when (ex is InvalidOperationException or TargetException or NotSupportedException)
        {
            // it changed while it was read: the next second
        }
        found.Sort(StringComparer.Ordinal);
        return found;
    }
}
#endif
