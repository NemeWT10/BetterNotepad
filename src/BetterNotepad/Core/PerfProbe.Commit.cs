using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace BetterNotepad.Core;

internal static partial class PerfProbe
{
    /// <summary>
    /// Where the commit charge lives — the memory Windows has to keep for the process somewhere (RAM, the compression store or
    /// the page file) even after the working set was trimmed: private allocations and page-file-backed sections by kind, then
    /// the largest single allocations (a copy of an assembly carries the name from its debug directory).
    /// </summary>
    private static string CommitBreakdown(int top = 18)
    {
        try
        {
            var process = GetCurrentProcess();
            _heapSegments = null;
            var heaps = new nint[64];
            var heapCount = (int)GetProcessHeaps((uint)heaps.Length, heaps);
            var gcProbe = GCHandle.Alloc(new byte[64], GCHandleType.Pinned);
            nint gcBase;
            try
            {
                gcBase = Query(gcProbe.AddrOfPinnedObject()).AllocationBase;
            }
            finally
            {
                gcProbe.Free();
            }

            var byKind = new Dictionary<string, long>();
            var allocations = new Dictionary<nint, (long Bytes, string Kind)>();
            var bases = new Dictionary<nint, string?>(); // allocation base → kind fixed for the whole allocation (null: per region)
            long images = 0, files = 0, privateTotal = 0, sectionTotal = 0;
            var size = (nuint)Marshal.SizeOf<MEMORY_BASIC_INFORMATION>();
            for (nint addr = 0x10000; VirtualQuery(addr, out var r, size) != 0;)
            {
                var next = r.BaseAddress + (nint)r.RegionSize;
                if (next <= addr) break;
                addr = next;
                if (r.State != 0x1000) continue; // MEM_COMMIT only
                var bytes = (long)r.RegionSize;
                string kind;
                switch (r.Type)
                {
                    case 0x20000: // MEM_PRIVATE
                        if (!bases.TryGetValue(r.AllocationBase, out var fixedKind))
                        {
                            fixedKind = r.AllocationBase == gcBase ? "private: GC heap"
                                : Array.IndexOf(heaps, r.AllocationBase, 0, heapCount) is >= 0 and var first ? $"private: native heap #{first}"
                                : PeName(r.AllocationBase, flat: false) is { } pe ? "private: assembly laid out for running — " + pe
                                : HeapSegments().TryGetValue(r.AllocationBase, out var heap) ? $"private: native heap #{heap}"
                                : null;
                            bases[r.AllocationBase] = fixedKind;
                        }
                        kind = fixedKind ?? ((r.Protect & 0xF0) != 0 ? "private: executable (stubs)" : "private: other (VirtualAlloc: runtime, stacks, libraries)");
                        privateTotal += bytes;
                        break;
                    case 0x40000: // MEM_MAPPED
                        if (!bases.TryGetValue(r.AllocationBase, out var mapKind))
                        {
                            mapKind = MappedName(process, r.AllocationBase) != "(pagefile section)" ? ""
                                : r.AllocationBase > 0x7000_0000_0000 ? "system" // the control-flow-guard bitmap, shared by every process
                                : PeName(r.AllocationBase, flat: true) is { } pe ? "section: assembly unpacked from the exe — " + pe
                                : "section: page-file backed (JIT code, shared memory)";
                            bases[r.AllocationBase] = mapKind;
                        }
                        if (mapKind!.Length == 0)
                        {
                            files += bytes; // a view of a file: no commit
                            continue;
                        }
                        if (mapKind == "system") continue;
                        kind = mapKind;
                        sectionTotal += bytes;
                        break;
                    default: // MEM_IMAGE: only writable pages are charged
                        images += bytes;
                        if ((r.Protect & 0xCC) == 0) continue; // not READWRITE / WRITECOPY / EXECUTE_READWRITE / EXECUTE_WRITECOPY
                        if (!bases.TryGetValue(r.AllocationBase, out var imageKind)) bases[r.AllocationBase] = imageKind = "image: writable data · " + MappedName(process, r.AllocationBase);
                        kind = imageKind!;
                        break;
                }
                var cut = kind.IndexOf(" — ", StringComparison.Ordinal);
                if (cut < 0) cut = kind.IndexOf(" · ", StringComparison.Ordinal);
                var group = cut < 0 ? kind : kind[..cut];
                byKind[group] = byKind.GetValueOrDefault(group) + bytes;
                var (sum, _) = allocations.GetValueOrDefault(r.AllocationBase);
                allocations[r.AllocationBase] = (sum + bytes, kind);
            }

            var sb = new StringBuilder();
            sb.AppendLine($"commit breakdown: private {Mbs(privateTotal)} MB + page-file sections {Mbs(sectionTotal)} MB (no commit: images {Mbs(images)} MB, file views {Mbs(files)} MB)");
            foreach (var (k, v) in byKind.OrderByDescending(x => x.Value)) sb.AppendLine($"  {Mbs(v),7} MB  {k}");
            // one line per assembly: its private copy and its unpacked section together
            var assemblies = allocations.Values.Where(a => a.Kind.Contains(" — ", StringComparison.Ordinal))
                .GroupBy(a => a.Kind[(a.Kind.IndexOf(" — ", StringComparison.Ordinal) + 3)..])
                .Select(g => (Name: g.Key, Private: g.Where(a => a.Kind.StartsWith("private", StringComparison.Ordinal)).Sum(a => a.Bytes), Section: g.Where(a => a.Kind.StartsWith("section", StringComparison.Ordinal)).Sum(a => a.Bytes)))
                .OrderByDescending(a => a.Private + a.Section).ToList();
            sb.AppendLine($"  assemblies held in memory: {assemblies.Count}, private {Mbs(assemblies.Sum(a => a.Private))} MB, unpacked {Mbs(assemblies.Sum(a => a.Section))} MB");
            foreach (var a in assemblies.Take(top)) sb.AppendLine($"  {Mbs(a.Private + a.Section),7} MB  {a.Name} (private {Mbs(a.Private)}, unpacked {Mbs(a.Section)})");
            sb.AppendLine("  largest other allocations:");
            foreach (var (b, (bytes, k)) in allocations.Where(a => !a.Value.Kind.Contains(" — ", StringComparison.Ordinal)).OrderByDescending(x => x.Value.Bytes).Take(Math.Min(10, top)))
                sb.AppendLine($"  {Mbs(bytes),7} MB  0x{b:X} {k}");
            return sb.ToString().TrimEnd();
        }
        catch (Exception ex)
        {
            return "commit breakdown failed: " + ex.Message;
        }
    }

    /// <summary>What the native heaps hold: busy blocks by size class and the largest ones with their first bytes.</summary>
    private static string HeapHistogram()
    {
        var heaps = new nint[64];
        var count = (int)GetProcessHeaps((uint)heaps.Length, heaps);
        long[] limits = [1024, 16 * 1024, 64 * 1024, 512 * 1024, 2 * 1048576, long.MaxValue];
        string[] names = ["< 1 KB", "1–16 KB", "16–64 KB", "64–512 KB", "0.5–2 MB", "≥ 2 MB"];
        var sb = new StringBuilder("native heap blocks:");
        Span<byte> head = stackalloc byte[24];
        for (var i = 0; i < count; i++)
        {
            var bytes = new long[limits.Length];
            var blocks = new int[limits.Length];
            var largest = new List<(nint At, uint Size)>();
            var sizes = new Dictionary<uint, int>();
            long free = 0;
            if (!HeapLock(heaps[i])) continue;
            try
            {
                var e = new PROCESS_HEAP_ENTRY();
                while (HeapWalk(heaps[i], ref e))
                {
                    if ((e.wFlags & 0x0001) != 0) continue;
                    if ((e.wFlags & 0x0004) == 0)
                    {
                        if ((e.wFlags & 0x0002) == 0) free += e.cbData;
                        continue;
                    }
                    var b = Array.FindIndex(limits, l => e.cbData < l);
                    bytes[b] += e.cbData;
                    blocks[b]++;
                    if (e.cbData >= 64 * 1024)
                    {
                        largest.Add((e.lpData, e.cbData));
                        sizes[e.cbData] = sizes.GetValueOrDefault(e.cbData) + 1;
                    }
                }
            }
            finally
            {
                HeapUnlock(heaps[i]);
            }
            if (bytes.Sum() + free < 1048576) continue;
            sb.Append($"\n  heap #{i}: busy {Mbs(bytes.Sum())} MB, free {Mbs(free)} MB — " + string.Join(", ", names.Select((n, k) => $"{n}: {blocks[k]} × = {Mbs(bytes[k])} MB")));
            foreach (var g in sizes.Where(x => x.Value > 1).OrderByDescending(x => (long)x.Key * x.Value).Take(6)) sb.Append($"\n    {g.Value} blocks of {g.Key / 1024.0:0} KB = {Mbs((long)g.Key * g.Value)} MB");
            foreach (var (at, size) in largest.OrderByDescending(x => x.Size).Take(10))
            {
                var text = Peek(at, head) ? Convert.ToHexString(head) + " " + new string(head.ToArray().Select(c => c is >= 32 and < 127 ? (char)c : '.').ToArray()) : "?";
                sb.Append($"\n    {size / 1024.0,8:0} KB @0x{at:X}  {text}");
            }
        }
        return sb.ToString();
    }

    private static Dictionary<nint, int>? _heapSegments;

    /// <summary>Allocation base of every segment and of every large block of the native heaps → heap index (cached for one breakdown).</summary>
    private static Dictionary<nint, int> HeapSegments()
    {
        if (_heapSegments is not null) return _heapSegments;
        var map = new Dictionary<nint, int>();
        var heaps = new nint[64];
        var count = (int)GetProcessHeaps((uint)heaps.Length, heaps);
        for (var i = 0; i < count; i++)
        {
            if (!HeapLock(heaps[i])) continue;
            try
            {
                var e = new PROCESS_HEAP_ENTRY();
                while (HeapWalk(heaps[i], ref e))
                {
                    // a region, or a block big enough to have its own reservation
                    if ((e.wFlags & 0x0001) != 0 || e.cbData >= 512 * 1024) map.TryAdd(Query(e.lpData).AllocationBase, i);
                }
            }
            finally
            {
                HeapUnlock(heaps[i]);
            }
        }
        return _heapSegments = map;
    }

    /// <summary>Committed bytes of every private allocation outside the GC heap (for "what did this step allocate").</summary>
    private static Dictionary<nint, long> PrivateAllocations()
    {
        var d = new Dictionary<nint, long>();
        var size = (nuint)Marshal.SizeOf<MEMORY_BASIC_INFORMATION>();
        for (nint addr = 0x10000; VirtualQuery(addr, out var r, size) != 0;)
        {
            var next = r.BaseAddress + (nint)r.RegionSize;
            if (next <= addr) break;
            addr = next;
            if (r.State == 0x1000 && r.Type == 0x20000) d[r.AllocationBase] = d.GetValueOrDefault(r.AllocationBase) + (long)r.RegionSize;
        }
        return d;
    }

    private static Dictionary<nint, long>? _lastAllocations;

    /// <summary>Logs the private allocations that appeared or grew by ≥ 1 MB since the previous call.</summary>
    private static void AllocationStep(string label)
    {
        var now = PrivateAllocations();
        if (_lastAllocations is { } last)
        {
            _heapSegments = null;
            var heapOf = HeapSegments();
            var grown = now.Select(a => (a.Key, Delta: a.Value - last.GetValueOrDefault(a.Key), Total: a.Value)).Where(a => a.Delta >= 1048576).OrderByDescending(a => a.Delta).ToList();
            var freed = last.Where(a => a.Value - now.GetValueOrDefault(a.Key) >= 1048576).Sum(a => a.Value - now.GetValueOrDefault(a.Key));
            if (grown.Count > 0 || freed > 0)
                Line($"  alloc after {label}: " + string.Join(", ", grown.Take(8).Select(a => $"+{Mbs(a.Delta)} MB @0x{a.Key:X}{(heapOf.TryGetValue(a.Key, out var h) ? $" heap #{h}" : "")}")) + (freed > 0 ? $"; freed {Mbs(freed)} MB" : ""));
        }
        _lastAllocations = now;
    }

    private static string Mbs(long bytes) => (bytes / 1048576.0).ToString("0.0", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>
    /// Name of the PE file whose bytes start at <paramref name="b"/> (from the CodeView entry of its debug directory), or null when
    /// the memory is not a PE file. <paramref name="flat"/>: the file as on disk; otherwise sections at their virtual addresses.
    /// </summary>
    private static string? PeName(nint b, bool flat)
    {
        Span<byte> head = stackalloc byte[0x400];
        if (!Peek(b, head) || head[0] != 'M' || head[1] != 'Z') return null;
        var pe = BitConverter.ToInt32(head[0x3C..]);
        if (pe <= 0 || pe > 0x300 || head[pe] != 'P' || head[pe + 1] != 'E') return null;
        var sections = BitConverter.ToUInt16(head[(pe + 6)..]);
        var optionalSize = BitConverter.ToUInt16(head[(pe + 20)..]);
        var optional = pe + 24;
        var pe32Plus = BitConverter.ToUInt16(head[optional..]) == 0x20B;
        var debugDir = optional + (pe32Plus ? 112 : 96) + 6 * 8;
        if (debugDir + 8 > head.Length) return "?";
        var debugRva = BitConverter.ToUInt32(head[debugDir..]);
        var debugSize = BitConverter.ToUInt32(head[(debugDir + 4)..]);
        if (debugRva == 0 || debugSize < 28) return "?";

        var table = optional + optionalSize;
        long Offset(uint rva)
        {
            if (!flat) return rva;
            Span<byte> s = stackalloc byte[40];
            for (var i = 0; i < sections; i++)
            {
                if (!Peek(b + table + i * 40, s)) return -1;
                var va = BitConverter.ToUInt32(s[12..]);
                var span = Math.Max(BitConverter.ToUInt32(s[8..]), BitConverter.ToUInt32(s[16..]));
                if (rva >= va && rva < va + span) return rva - va + BitConverter.ToUInt32(s[20..]);
            }
            return -1;
        }

        var dir = Offset(debugRva);
        if (dir < 0) return "?";
        Span<byte> entry = stackalloc byte[28];
        Span<byte> data = stackalloc byte[24 + 260];
        for (var i = 0; i < debugSize / 28; i++)
        {
            if (!Peek(b + (nint)dir + i * 28, entry)) break;
            if (BitConverter.ToUInt32(entry[12..]) != 2) continue; // IMAGE_DEBUG_TYPE_CODEVIEW
            var at = flat ? BitConverter.ToUInt32(entry[24..]) : BitConverter.ToUInt32(entry[20..]);
            if (at == 0 || !Peek(b + (nint)at, data) || data[0] != 'R' || data[1] != 'S' || data[2] != 'D' || data[3] != 'S') continue;
            var path = data[24..];
            var end = path.IndexOf((byte)0);
            var text = Encoding.UTF8.GetString(end < 0 ? path : path[..end]);
            var name = Path.GetFileNameWithoutExtension(text.Replace('/', '\\'));
            return name.EndsWith(".ni", StringComparison.OrdinalIgnoreCase) ? name[..^3] : name;
        }
        return "?";
    }

    /// <summary>Reads own memory without the risk of an access violation.</summary>
    private static unsafe bool Peek(nint address, Span<byte> buffer)
    {
        fixed (byte* p = buffer)
            return ReadProcessMemory(GetCurrentProcess(), address, p, (nuint)buffer.Length, out var read) && read == (nuint)buffer.Length;
    }

    [LibraryImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static unsafe partial bool ReadProcessMemory(nint process, nint address, byte* buffer, nuint size, out nuint read);
}
