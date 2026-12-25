using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>Encrypts streams of old files the way Office does it, for tests of opening them.</summary>
internal sealed class OldProtection
{
    private readonly Func<int, byte[]> _blockKey;

    private OldProtection(byte[] header, Func<int, byte[]> blockKey) => (Header, _blockKey) = (header, blockKey);

    /// <summary>What stands in front of the table stream of a .doc and, after the kind, in the FILEPASS record of an .xls.</summary>
    public byte[] Header { get; }

    /// <summary>The kind of Office 97: RC4, MD5, 40 bits.</summary>
    public static OldProtection Old(string password)
    {
        var salt = CompoundFileTests.Noise(16, 21);
        var h0 = MD5.HashData(Encoding.Unicode.GetBytes(password))[..5];
        var h1 = MD5.HashData(Enumerable.Range(0, 16).SelectMany(_ => (byte[])[.. h0, .. salt]).ToArray())[..5];
        byte[] Key(int block) => MD5.HashData([.. h1, .. BitConverter.GetBytes(block)]);
        var verifier = CompoundFileTests.Noise(16, 22);
        return new([1, 0, 1, 0, .. salt, .. Rc4(Key(0), [.. verifier, .. MD5.HashData(verifier)])], Key);
    }

    /// <summary>The kind of Office XP and later: RC4, SHA-1.</summary>
    public static OldProtection New(string password, int bits)
    {
        var salt = CompoundFileTests.Noise(16, 23);
        var h0 = SHA1.HashData([.. salt, .. Encoding.Unicode.GetBytes(password)]);
        byte[] Key(int block)
        {
            var h = SHA1.HashData([.. h0, .. BitConverter.GetBytes(block)]);
            return bits == 40 ? [.. h[..5], .. new byte[11]] : h[..(bits / 8)];
        }
        var verifier = CompoundFileTests.Noise(16, 24);
        var check = Rc4(Key(0), [.. verifier, .. SHA1.HashData(verifier)]);
        var name = Encoding.Unicode.GetBytes("Microsoft Enhanced Cryptographic Provider v1.0\0");
        byte[] description = [.. Ints(4, 0, 0x6801, 0x8004, bits, 1, 0, 0), .. name];
        return new([2, 0, 2, 0, .. Ints(4, description.Length), .. description, .. Ints(16), .. salt, .. check[..16], .. Ints(20), .. check[16..]], Key);
    }

    public byte[] Apply(byte[] stream, int blockSize)
    {
        var result = new List<byte>(stream.Length);
        for (var n = 0; n * blockSize < stream.Length; n++) result.AddRange(Rc4(_blockKey(n), stream.AsSpan(n * blockSize, Math.Min(blockSize, stream.Length - n * blockSize)).ToArray()));
        return [.. result];
    }

    /// <summary>One object of a .ppt: encrypted as a whole with the key of its number.</summary>
    public byte[] Piece(int number, byte[] data) => Rc4(_blockKey(number), data);

    /// <summary>A stream whose fields are each encrypted from the start of the same key.</summary>
    public byte[] Pieces(int number, byte[] data, params int[] lengths)
    {
        var (result, at) = (new List<byte>(), 0);
        foreach (var length in lengths)
        {
            result.AddRange(Piece(number, data[at..(at + length)]));
            at += length;
        }
        return [.. result];
    }

    /// <summary>A plain workbook stream protected: the record that says so goes behind the first one, so the sheets move.</summary>
    public byte[] Workbook(byte[] plain)
    {
        byte[] body = [1, 0, .. Header];
        var bof = 4 + BinaryPrimitives.ReadUInt16LittleEndian(plain.AsSpan(2));
        byte[] moved = [.. plain[..bof], 0x2F, 0, (byte)body.Length, (byte)(body.Length >> 8), .. body, .. plain[bof..]];
        var records = new List<(int At, int Type, int Length)>();
        for (var at = 0; at + 4 <= moved.Length; at += 4 + records[^1].Length)
            records.Add((at, BinaryPrimitives.ReadUInt16LittleEndian(moved.AsSpan(at)), BinaryPrimitives.ReadUInt16LittleEndian(moved.AsSpan(at + 2))));
        foreach (var r in records.Where(r => r.Type == 0x85))
            BinaryPrimitives.WriteInt32LittleEndian(moved.AsSpan(r.At + 4), BinaryPrimitives.ReadInt32LittleEndian(moved.AsSpan(r.At + 4)) + 4 + body.Length);
        var encrypted = Apply(moved, 1024);
        foreach (var (at, type, length) in records)
        {
            var open = type is 0x0809 or 0x2F ? length : type == 0x85 ? 4 : 0;
            moved.AsSpan(at, 4 + open).CopyTo(encrypted.AsSpan(at));
        }
        return encrypted;
    }

    /// <summary>The streams of a .doc protected; the encryption header is put in front of the table stream's text by the caller's layout.</summary>
    public static byte[] Rc4(byte[] key, byte[] data)
    {
        var s = Enumerable.Range(0, 256).Select(i => (byte)i).ToArray();
        for (int i = 0, j = 0; i < 256; i++)
        {
            j = (j + s[i] + key[i % key.Length]) % 256;
            (s[i], s[j]) = (s[j], s[i]);
        }
        var result = new byte[data.Length];
        for (int n = 0, i = 0, j = 0; n < data.Length; n++)
        {
            i = (i + 1) % 256;
            j = (j + s[i]) % 256;
            (s[i], s[j]) = (s[j], s[i]);
            result[n] = (byte)(data[n] ^ s[(s[i] + s[j]) % 256]);
        }
        return result;
    }

    private static byte[] Ints(params int[] values) => values.SelectMany(BitConverter.GetBytes).ToArray();
}
