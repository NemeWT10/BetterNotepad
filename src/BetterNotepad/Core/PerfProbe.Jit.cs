using System.Collections.Concurrent;
using System.Diagnostics.Tracing;

namespace BetterNotepad.Core;

/// <summary>With <c>BETTERNOTEPAD_PERF_JIT=1</c>: which methods had to be compiled while a file was opened, although the exe is precompiled.</summary>
internal static partial class PerfProbe
{
    private static readonly JitWatch? Jit = Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_JIT") == "1" ? new JitWatch() : null;

    private sealed class JitWatch : EventListener
    {
        private const EventKeywords Compiled = (EventKeywords)0x10;

        private readonly ConcurrentQueue<(string Class, string Method, string Signature, int Tier, uint Size)> _seen = new();

        protected override void OnEventSourceCreated(EventSource source)
        {
            if (source.Name == "Microsoft-Windows-DotNETRuntime") EnableEvents(source, EventLevel.Verbose, Compiled);
        }

        protected override void OnEventWritten(EventWrittenEventArgs e)
        {
            // MethodLoadVerbose: id, module, start, size, token, flags, namespace, name, signature
            if (e.EventId != 143 || e.Payload is not { Count: >= 9 } p) return;
            var flags = Convert.ToUInt32(p[5]);
            _seen.Enqueue(((string?)p[6] ?? "", (string?)p[7] ?? "", (string?)p[8] ?? "", (int)(flags >> 7 & 7), Convert.ToUInt32(p[3])));
        }

        /// <summary>What came since the last time, grouped by the outer name of the class.</summary>
        public void Tell()
        {
            var all = new List<(string Class, string Method, string Signature, int Tier, uint Size)>();
            while (_seen.TryDequeue(out var x)) all.Add(x);
            string[] tiers = ["?", "without optimizing", "optimized", "quickly", "again, hot", "again, in a loop", "precompiled"];
            Line($"  compiled: {string.Join(", ", all.GroupBy(static x => x.Tier).OrderByDescending(static g => g.Count()).Select(g => $"{g.Count()} {tiers[Math.Min(g.Key, 6)]}"))}");
            var fresh = all.Where(static x => x.Tier is not (4 or 5 or 6)).ToList();
            foreach (var g in fresh.GroupBy(static x => Outer(x.Class)).OrderByDescending(static g => g.Count()).Take(40)) Line($"    {g.Count(),4} × {g.Key}: {string.Join(", ", g.Select(static x => x.Method).Distinct().Take(6))}");
            var file = Environment.GetEnvironmentVariable("BETTERNOTEPAD_PERF_JITLIST");
            if (file is not null) System.IO.File.AppendAllLines(file, fresh.Select(static x => $"{x.Tier}\t{x.Size}\t{x.Class}\t{x.Method}\t{x.Signature}"));

            static string Outer(string name) => name.IndexOf('[') is > 0 and var at ? name[..at] : name;
        }
    }
}
