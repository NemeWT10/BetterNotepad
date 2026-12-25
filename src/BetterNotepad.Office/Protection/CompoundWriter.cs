using System.Buffers.Binary;
using System.Text;

namespace BetterNotepad.Office.Protection;

/// <summary>Writes a compound file (version 3, 512 byte sectors) from named streams; folders in the paths become storages.</summary>
public sealed class CompoundWriter
{
    private const int SectorSize = 512, MiniSize = 64, Cutoff = 4096, PerFat = SectorSize / 4;
    private const uint FatSector = 0xFFFFFFFD, DifatSector = 0xFFFFFFFC, EndOfChain = 0xFFFFFFFE, Free = 0xFFFFFFFF, NoEntry = 0xFFFFFFFF;

    private sealed class Node(string name, byte type)
    {
        public readonly string Name = name;
        public readonly byte Type = type;
        public readonly List<Node> Children = [];
        public byte[] Data = [];
        public uint Id, Left = NoEntry, Right = NoEntry, Child = NoEntry, Start = EndOfChain;
        public bool Red;
    }

    private readonly Node _root = new("Root Entry", 5);

    public void Add(string path, byte[] data)
    {
        var parts = path.Split('/');
        var at = _root;
        for (var i = 0; i < parts.Length; i++)
        {
            if (parts[i].Length is 0 or > 31) throw new ArgumentException("A name in a compound file has 1 to 31 characters.", nameof(path));
            var last = i == parts.Length - 1;
            var next = at.Children.FirstOrDefault(c => string.Equals(c.Name, parts[i], StringComparison.OrdinalIgnoreCase));
            if (next is null) at.Children.Add(next = new Node(parts[i], (byte)(last ? 2 : 1)));
            else if (last || next.Type != 1) throw new ArgumentException($"{path} is there already.", nameof(path));
            if (last) next.Data = data;
            at = next;
        }
    }

    public byte[] ToArray()
    {
        var nodes = new List<Node> { _root };
        for (var i = 0; i < nodes.Count; i++)
        {
            var n = nodes[i];
            if (n.Children.Count == 0) continue;
            // the order the format asks for: shorter names first, then by upper case letters
            var sorted = n.Children.OrderBy(c => c.Name.Length).ThenBy(c => c.Name.ToUpperInvariant(), StringComparer.Ordinal).ToList();
            foreach (var c in sorted)
            {
                c.Id = (uint)nodes.Count;
                nodes.Add(c);
            }
            var depth = (int)Math.Log2(sorted.Count);
            var full = sorted.Count == (2 << depth) - 1;
            n.Child = Balance(sorted, 0, sorted.Count - 1, 0, full ? -1 : depth)!.Value;
        }

        // small streams live in 64 byte pieces of one stream owned by the root
        var mini = new MemoryStream();
        var miniFat = new List<uint>();
        foreach (var n in nodes.Where(n => n.Type == 2 && n.Data.Length is > 0 and < Cutoff))
        {
            n.Start = (uint)miniFat.Count;
            var pieces = (n.Data.Length + MiniSize - 1) / MiniSize;
            for (var i = 1; i < pieces; i++) miniFat.Add((uint)miniFat.Count + 1);
            miniFat.Add(EndOfChain);
            mini.Write(n.Data);
            mini.Write(new byte[pieces * MiniSize - n.Data.Length]);
        }
        _root.Data = mini.ToArray();

        var big = nodes.Where(n => n.Data.Length >= Cutoff || (n == _root && n.Data.Length > 0)).ToList();
        var directorySectors = (nodes.Count + 3) / 4;
        var miniFatSectors = (miniFat.Count + PerFat - 1) / PerFat;
        long content = directorySectors + miniFatSectors + big.Sum(n => (long)Sectors(n.Data.Length));
        int fatSectors = 0, difatSectors = 0;
        while (true)
        {
            var needFat = (int)((content + fatSectors + difatSectors + PerFat - 1) / PerFat);
            var needDifat = Math.Max(0, needFat - 109 + PerFat - 2) / (PerFat - 1);
            if (needFat == fatSectors && needDifat == difatSectors) break;
            (fatSectors, difatSectors) = (needFat, needDifat);
        }
        var total = content + fatSectors + difatSectors;
        var file = new byte[checked((int)((total + 1) * SectorSize))];
        var fat = new uint[fatSectors * PerFat];
        Array.Fill(fat, Free);

        // layout: DIFAT, FAT, directory, mini FAT, streams
        var next = 0;
        int Take(int count, uint mark = 0)
        {
            var first = next;
            for (var i = 0; i < count; i++) fat[next++] = mark != 0 ? mark : i == count - 1 ? EndOfChain : (uint)next;
            return first;
        }
        Span<byte> At(long sector) => file.AsSpan((int)((sector + 1) * SectorSize));

        var difatStart = Take(difatSectors, DifatSector);
        var fatStart = Take(fatSectors, FatSector);
        var directoryStart = Take(directorySectors);
        var miniFatStart = miniFatSectors > 0 ? Take(miniFatSectors) : -1;
        foreach (var n in big)
        {
            var start = Take(Sectors(n.Data.Length));
            n.Start = (uint)start;
            n.Data.CopyTo(At(start));
        }

        var h = file.AsSpan(0, SectorSize);
        ReadOnlySpan<byte> signature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        signature.CopyTo(h);
        BinaryPrimitives.WriteUInt16LittleEndian(h[24..], 0x3E);
        BinaryPrimitives.WriteUInt16LittleEndian(h[26..], 3);
        BinaryPrimitives.WriteUInt16LittleEndian(h[28..], 0xFFFE);
        BinaryPrimitives.WriteUInt16LittleEndian(h[30..], 9);
        BinaryPrimitives.WriteUInt16LittleEndian(h[32..], 6);
        BinaryPrimitives.WriteUInt32LittleEndian(h[44..], (uint)fatSectors);
        BinaryPrimitives.WriteUInt32LittleEndian(h[48..], (uint)directoryStart);
        BinaryPrimitives.WriteUInt32LittleEndian(h[56..], Cutoff);
        BinaryPrimitives.WriteUInt32LittleEndian(h[60..], miniFatStart < 0 ? EndOfChain : (uint)miniFatStart);
        BinaryPrimitives.WriteUInt32LittleEndian(h[64..], (uint)miniFatSectors);
        BinaryPrimitives.WriteUInt32LittleEndian(h[68..], difatSectors > 0 ? (uint)difatStart : EndOfChain);
        BinaryPrimitives.WriteUInt32LittleEndian(h[72..], (uint)difatSectors);
        for (var i = 0; i < 109; i++) BinaryPrimitives.WriteUInt32LittleEndian(h[(76 + i * 4)..], i < fatSectors ? (uint)(fatStart + i) : Free);
        for (var d = 0; d < difatSectors; d++)
        {
            var s = At(difatStart + d);
            for (var i = 0; i < PerFat - 1; i++)
            {
                var index = 109 + d * (PerFat - 1) + i;
                BinaryPrimitives.WriteUInt32LittleEndian(s[(i * 4)..], index < fatSectors ? (uint)(fatStart + index) : Free);
            }
            BinaryPrimitives.WriteUInt32LittleEndian(s[(SectorSize - 4)..], d + 1 < difatSectors ? (uint)(difatStart + d + 1) : EndOfChain);
        }
        for (var i = 0; i < fat.Length; i++) BinaryPrimitives.WriteUInt32LittleEndian(At(fatStart)[(i * 4)..], fat[i]);
        if (miniFatStart >= 0)
            for (var i = 0; i < miniFatSectors * PerFat; i++)
                BinaryPrimitives.WriteUInt32LittleEndian(At(miniFatStart)[(i * 4)..], i < miniFat.Count ? miniFat[i] : Free);

        for (var i = 0; i < directorySectors * 4; i++)
        {
            var e = At(directoryStart).Slice(i * 128, 128);
            if (i >= nodes.Count)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(e[68..], NoEntry);
                BinaryPrimitives.WriteUInt32LittleEndian(e[72..], NoEntry);
                BinaryPrimitives.WriteUInt32LittleEndian(e[76..], NoEntry);
                continue;
            }
            var n = nodes[i];
            Encoding.Unicode.GetBytes(n.Name, e);
            BinaryPrimitives.WriteUInt16LittleEndian(e[64..], (ushort)((n.Name.Length + 1) * 2));
            e[66] = n.Type;
            e[67] = (byte)(n.Red ? 0 : 1);
            BinaryPrimitives.WriteUInt32LittleEndian(e[68..], n.Left);
            BinaryPrimitives.WriteUInt32LittleEndian(e[72..], n.Right);
            BinaryPrimitives.WriteUInt32LittleEndian(e[76..], n.Child);
            BinaryPrimitives.WriteUInt32LittleEndian(e[116..], n.Type == 1 ? 0 : n.Start);
            BinaryPrimitives.WriteInt64LittleEndian(e[120..], n.Data.Length);
        }
        return file;
    }

    private static int Sectors(int bytes) => (bytes + SectorSize - 1) / SectorSize;

    /// <summary>A balanced search tree over the sorted siblings; only an unfinished lowest level is red.</summary>
    private static uint? Balance(List<Node> sorted, int from, int to, int depth, int redDepth)
    {
        if (from > to) return null;
        var mid = (from + to) / 2;
        var n = sorted[mid];
        n.Red = depth == redDepth && depth > 0;
        n.Left = Balance(sorted, from, mid - 1, depth + 1, redDepth) ?? NoEntry;
        n.Right = Balance(sorted, mid + 1, to, depth + 1, redDepth) ?? NoEntry;
        return n.Id;
    }
}
