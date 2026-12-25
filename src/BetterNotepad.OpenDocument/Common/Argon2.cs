using System.Buffers.Binary;
using System.Numerics;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Argon2id (RFC 9106) with its hash BLAKE2b: how newer files make a key from a password. .NET has neither.</summary>
internal static class Argon2
{
    private const int Words = 128; // a block of 1 KiB

    public static byte[] Id(byte[] password, byte[] salt, byte[] secret, byte[] extra, int passes, int memory, int lanes, int length)
    {
        // blocks per lane, four slices each
        var slice = Math.Max(memory / (4 * lanes), 2);
        var lane = slice * 4;
        var blocks = new ulong[(long)lane * lanes * Words];

        var h = new Blake2b(64);
        foreach (var n in new[] { lanes, length, memory, passes, 0x13, 2 }) h.Add(n);
        foreach (var part in new[] { password, salt, secret, extra })
        {
            h.Add(part.Length);
            h.Add(part);
        }
        var first = new byte[72];
        h.Finish().CopyTo(first, 0);
        for (var l = 0; l < lanes; l++)
        {
            for (var i = 0; i < 2; i++)
            {
                BinaryPrimitives.WriteInt32LittleEndian(first.AsSpan(64), i);
                BinaryPrimitives.WriteInt32LittleEndian(first.AsSpan(68), l);
                var bytes = Long(first, 1024);
                var block = Block(blocks, l * lane + i);
                for (var w = 0; w < Words; w++) block[w] = BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(w * 8));
            }
        }

        for (var pass = 0; pass < passes; pass++)
            for (var s = 0; s < 4; s++)
            {
                int p = pass, now = s;
                if (lanes == 1) Fill(blocks, p, now, 0, lanes, lane, slice, passes);
                else Parallel.For(0, lanes, new ParallelOptions { MaxDegreeOfParallelism = 2 }, l => Fill(blocks, p, now, l, lanes, lane, slice, passes));
            }

        var last = new ulong[Words];
        for (var l = 0; l < lanes; l++)
        {
            var end = Block(blocks, l * lane + lane - 1);
            for (var w = 0; w < Words; w++) last[w] ^= end[w];
        }
        var all = new byte[1024];
        for (var w = 0; w < Words; w++) BinaryPrimitives.WriteUInt64LittleEndian(all.AsSpan(w * 8), last[w]);
        return Long(all, length);
    }

    private static Span<ulong> Block(ulong[] blocks, int index) => blocks.AsSpan(index * Words, Words);

    /// <summary>One slice of one lane. The first two slices of the first pass choose their blocks without looking at the data.</summary>
    private static void Fill(ulong[] blocks, int pass, int s, int l, int lanes, int lane, int slice, int passes)
    {
        var independent = pass == 0 && s < 2;
        Span<ulong> input = stackalloc ulong[Words], address = stackalloc ulong[Words], zero = stackalloc ulong[Words], work = stackalloc ulong[Words];
        input.Clear();
        zero.Clear();
        if (independent)
        {
            input[0] = (ulong)pass;
            input[1] = (ulong)l;
            input[2] = (ulong)s;
            input[3] = (ulong)lanes * (ulong)lane;
            input[4] = (ulong)passes;
            input[5] = 2;
        }
        var start = pass == 0 && s == 0 ? 2 : 0;
        if (independent && start != 0) Addresses(input, address, zero, work);
        for (var i = start; i < slice; i++)
        {
            var column = s * slice + i;
            var current = l * lane + column;
            var before = column == 0 ? l * lane + lane - 1 : current - 1;
            ulong random;
            if (independent)
            {
                if (i % Words == 0) Addresses(input, address, zero, work);
                random = address[i % Words];
            }
            else random = blocks[(long)before * Words];
            var from = pass == 0 && s == 0 ? l : (int)((random >> 32) % (ulong)lanes);
            // which blocks may be taken: finished slices, and of the own lane also what this slice has so far
            var area = pass == 0 ? s * slice : lane - slice;
            if (from == l) area += i - 1;
            else if (i == 0) area--;
            var x = random & 0xFFFFFFFF;
            x = x * x >> 32;
            var relative = area - 1 - (long)((ulong)area * x >> 32);
            var origin = pass == 0 || s == 3 ? 0 : (s + 1) * slice;
            var chosen = from * lane + (int)((origin + relative) % lane);
            Compress(Block(blocks, before), Block(blocks, chosen), Block(blocks, current), work, pass > 0);
        }
    }

    private static void Addresses(Span<ulong> input, Span<ulong> address, ReadOnlySpan<ulong> zero, Span<ulong> work)
    {
        input[6]++;
        Compress(zero, input, address, work, false);
        Compress(zero, address, address, work, false);
    }

    private static void Compress(ReadOnlySpan<ulong> a, ReadOnlySpan<ulong> b, Span<ulong> to, Span<ulong> z, bool mix)
    {
        Span<ulong> r = stackalloc ulong[Words];
        for (var i = 0; i < Words; i++) z[i] = r[i] = a[i] ^ b[i];
        for (var i = 0; i < 8; i++)
        {
            var o = i * 16;
            Round(ref z[o], ref z[o + 1], ref z[o + 2], ref z[o + 3], ref z[o + 4], ref z[o + 5], ref z[o + 6], ref z[o + 7],
                ref z[o + 8], ref z[o + 9], ref z[o + 10], ref z[o + 11], ref z[o + 12], ref z[o + 13], ref z[o + 14], ref z[o + 15]);
        }
        for (var i = 0; i < 8; i++)
        {
            var o = i * 2;
            Round(ref z[o], ref z[o + 1], ref z[o + 16], ref z[o + 17], ref z[o + 32], ref z[o + 33], ref z[o + 48], ref z[o + 49],
                ref z[o + 64], ref z[o + 65], ref z[o + 80], ref z[o + 81], ref z[o + 96], ref z[o + 97], ref z[o + 112], ref z[o + 113]);
        }
        if (mix) for (var i = 0; i < Words; i++) to[i] ^= z[i] ^ r[i];
        else for (var i = 0; i < Words; i++) to[i] = z[i] ^ r[i];
    }

    private static void Round(ref ulong v0, ref ulong v1, ref ulong v2, ref ulong v3, ref ulong v4, ref ulong v5, ref ulong v6, ref ulong v7,
        ref ulong v8, ref ulong v9, ref ulong v10, ref ulong v11, ref ulong v12, ref ulong v13, ref ulong v14, ref ulong v15)
    {
        G(ref v0, ref v4, ref v8, ref v12);
        G(ref v1, ref v5, ref v9, ref v13);
        G(ref v2, ref v6, ref v10, ref v14);
        G(ref v3, ref v7, ref v11, ref v15);
        G(ref v0, ref v5, ref v10, ref v15);
        G(ref v1, ref v6, ref v11, ref v12);
        G(ref v2, ref v7, ref v8, ref v13);
        G(ref v3, ref v4, ref v9, ref v14);
    }

    private static void G(ref ulong a, ref ulong b, ref ulong c, ref ulong d)
    {
        a += b + 2 * (a & 0xFFFFFFFF) * (b & 0xFFFFFFFF);
        d = BitOperations.RotateRight(d ^ a, 32);
        c += d + 2 * (c & 0xFFFFFFFF) * (d & 0xFFFFFFFF);
        b = BitOperations.RotateRight(b ^ c, 24);
        a += b + 2 * (a & 0xFFFFFFFF) * (b & 0xFFFFFFFF);
        d = BitOperations.RotateRight(d ^ a, 16);
        c += d + 2 * (c & 0xFFFFFFFF) * (d & 0xFFFFFFFF);
        b = BitOperations.RotateRight(b ^ c, 63);
    }

    /// <summary>The hash of any length (H').</summary>
    private static byte[] Long(byte[] data, int length)
    {
        var h = new Blake2b(Math.Min(length, 64));
        h.Add(length);
        h.Add(data);
        var v = h.Finish();
        if (length <= 64) return v;
        var to = new byte[length];
        var at = 0;
        while (true)
        {
            v.AsSpan(0, 32).CopyTo(to.AsSpan(at));
            at += 32;
            var left = length - at;
            h = new Blake2b(Math.Min(left, 64));
            h.Add(v);
            v = h.Finish();
            if (left > 64) continue;
            v.CopyTo(to, at);
            return to;
        }
    }
}

/// <summary>BLAKE2b (RFC 7693) without a key.</summary>
internal sealed class Blake2b
{
    private static readonly ulong[] Start =
    [
        0x6A09E667F3BCC908, 0xBB67AE8584CAA73B, 0x3C6EF372FE94F82B, 0xA54FF53A5F1D36F1, 0x510E527FADE682D1, 0x9B05688C2B3E6C1F, 0x1F83D9ABFB41BD6B, 0x5BE0CD19137E2179,
    ];

    private static readonly byte[] Order =
    [
        0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15,
        14, 10, 4, 8, 9, 15, 13, 6, 1, 12, 0, 2, 11, 7, 5, 3,
        11, 8, 12, 0, 5, 2, 15, 13, 10, 14, 3, 6, 7, 1, 9, 4,
        7, 9, 3, 1, 13, 12, 11, 14, 2, 6, 5, 10, 4, 0, 15, 8,
        9, 0, 5, 7, 2, 4, 10, 15, 14, 1, 11, 12, 6, 8, 3, 13,
        2, 12, 6, 10, 0, 11, 8, 3, 4, 13, 7, 5, 15, 14, 1, 9,
        12, 5, 1, 15, 14, 13, 4, 10, 0, 7, 6, 3, 9, 2, 8, 11,
        13, 11, 7, 14, 12, 1, 3, 9, 5, 0, 15, 4, 8, 6, 2, 10,
        6, 15, 14, 9, 11, 3, 0, 8, 12, 2, 13, 7, 1, 4, 10, 5,
        10, 2, 8, 4, 7, 6, 1, 5, 15, 11, 9, 14, 3, 12, 13, 0,
    ];

    private readonly ulong[] _h = [.. Start];
    private readonly byte[] _buffer = new byte[128];
    private readonly int _length;
    private int _filled;
    private ulong _count;

    public Blake2b(int length)
    {
        _length = length;
        _h[0] ^= 0x01010000UL ^ (uint)length;
    }

    public void Add(int number)
    {
        Span<byte> b = stackalloc byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(b, number);
        Add(b);
    }

    public void Add(ReadOnlySpan<byte> data)
    {
        while (data.Length > 0)
        {
            if (_filled == 128)
            {
                _count += 128;
                Compress(false);
                _filled = 0;
            }
            var n = Math.Min(128 - _filled, data.Length);
            data[..n].CopyTo(_buffer.AsSpan(_filled));
            _filled += n;
            data = data[n..];
        }
    }

    public byte[] Finish()
    {
        _count += (ulong)_filled;
        _buffer.AsSpan(_filled).Clear();
        Compress(true);
        var all = new byte[64];
        for (var i = 0; i < 8; i++) BinaryPrimitives.WriteUInt64LittleEndian(all.AsSpan(i * 8), _h[i]);
        return all[.._length];
    }

    private void Compress(bool last)
    {
        Span<ulong> v = stackalloc ulong[16], m = stackalloc ulong[16];
        for (var i = 0; i < 16; i++) m[i] = BinaryPrimitives.ReadUInt64LittleEndian(_buffer.AsSpan(i * 8));
        _h.CopyTo(v);
        Start.CopyTo(v[8..]);
        v[12] ^= _count;
        if (last) v[14] = ~v[14];
        for (var r = 0; r < 12; r++)
        {
            var s = Order.AsSpan(r % 10 * 16, 16);
            Mix(v, 0, 4, 8, 12, m[s[0]], m[s[1]]);
            Mix(v, 1, 5, 9, 13, m[s[2]], m[s[3]]);
            Mix(v, 2, 6, 10, 14, m[s[4]], m[s[5]]);
            Mix(v, 3, 7, 11, 15, m[s[6]], m[s[7]]);
            Mix(v, 0, 5, 10, 15, m[s[8]], m[s[9]]);
            Mix(v, 1, 6, 11, 12, m[s[10]], m[s[11]]);
            Mix(v, 2, 7, 8, 13, m[s[12]], m[s[13]]);
            Mix(v, 3, 4, 9, 14, m[s[14]], m[s[15]]);
        }
        for (var i = 0; i < 8; i++) _h[i] ^= v[i] ^ v[i + 8];
    }

    private static void Mix(Span<ulong> v, int a, int b, int c, int d, ulong x, ulong y)
    {
        v[a] += v[b] + x;
        v[d] = BitOperations.RotateRight(v[d] ^ v[a], 32);
        v[c] += v[d];
        v[b] = BitOperations.RotateRight(v[b] ^ v[c], 24);
        v[a] += v[b] + y;
        v[d] = BitOperations.RotateRight(v[d] ^ v[a], 16);
        v[c] += v[d];
        v[b] = BitOperations.RotateRight(v[b] ^ v[c], 63);
    }
}
