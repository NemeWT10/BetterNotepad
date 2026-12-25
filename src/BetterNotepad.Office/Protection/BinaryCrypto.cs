using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;

namespace BetterNotepad.Office.Protection;

/// <summary>
/// Password protection of old .doc, .xls and .ppt files: RC4 with MD5 (Office 97 and 2000) and RC4 of the Windows cryptography
/// functions with SHA-1 (XP to 2003, and what today's Word and Excel write). Only opening; such files are saved in the new formats.
/// </summary>
public static class BinaryCrypto
{
    private const int WordBlock = 512, ExcelBlock = 1024;
    private const int WordPlainHead = 68;

    /// <summary>What PowerPoint encrypts files with that only ask for a password before they are changed.</summary>
    private const string PowerPointDefaultPassword = "/01Hannes Ruescher/01";

    private const int FilePass = 0x002F, BoundSheet = 0x0085;

    /// <summary>A record nobody reads takes the place of the one that marks protection: removing it would move everything after it.</summary>
    private const int Ignored = 0x0194;

    /// <summary>Whether the text of a .doc is encrypted; the start of its main stream is enough.</summary>
    public static bool IsWordProtected(ReadOnlySpan<byte> wordDocument) => wordDocument.Length > 11 && (wordDocument[11] & 0x01) != 0;

    /// <summary>Opens the streams of a protected .doc: <paramref name="streams"/> (by name) are replaced by readable ones.</summary>
    /// <returns>Ok, PasswordRequired, WrongPassword, Unsupported or Damaged; the streams are unchanged unless it is Ok.</returns>
    public static DecryptStatus DecryptWord(IDictionary<string, byte[]> streams, string? password)
    {
        if (!streams.TryGetValue("WordDocument", out var document) || document.Length < WordPlainHead) return DecryptStatus.Damaged;
        if ((document[11] & 0x80) != 0) return DecryptStatus.Unsupported; // XOR obfuscation
        var tableName = (document[11] & 0x02) != 0 ? "1Table" : "0Table";
        var headerSize = BinaryPrimitives.ReadUInt32LittleEndian(document.AsSpan(14));
        if (!streams.TryGetValue(tableName, out var table) || headerSize > table.Length) return DecryptStatus.Damaged;
        var status = Rc4Key.Find(table.AsSpan(0, (int)headerSize), password, null, out var key);
        if (key is null) return status;
        using (key)
        {
            document = key.Apply(document, WordBlock, WordPlainHead);
            document[11] &= 0xFE;
            document.AsSpan(14, 4).Clear();
            streams["WordDocument"] = document;
            streams[tableName] = key.Apply(table, WordBlock, (int)headerSize);
            if (streams.TryGetValue("Data", out var data)) streams["Data"] = key.Apply(data, WordBlock, 0);
        }
        return DecryptStatus.Ok;
    }

    /// <summary>Opens the main stream of an .xls in place when it is protected; Ok also when it is not.</summary>
    /// <remarks>With no password the one Excel itself uses is tried: files with a protected structure are encrypted with it.</remarks>
    public static DecryptStatus DecryptExcel(ref byte[] workbook, string? password)
    {
        var head = -1;
        foreach (var r in Records(workbook))
        {
            if (r.Type == 0x000A) break;
            if (r.Type != FilePass) continue;
            head = r.At;
            break;
        }
        if (head < 0) return DecryptStatus.Ok;
        var length = BinaryPrimitives.ReadUInt16LittleEndian(workbook.AsSpan(head + 2));
        var body = workbook.AsSpan(head + 4, length);
        if (length < 2) return DecryptStatus.Damaged;
        if (BinaryPrimitives.ReadUInt16LittleEndian(body) != 1) return DecryptStatus.Unsupported; // XOR obfuscation
        var status = Rc4Key.Find(body[2..], password, OfficeCrypto.ExcelDefaultPassword, out var key);
        if (key is null) return status;
        using (key)
        {
            // the key runs on over the headers of the records, which are not encrypted themselves
            var plain = key.Apply(workbook, ExcelBlock, 0);
            var result = (byte[])workbook.Clone();
            foreach (var r in Records(workbook))
            {
                // what tells the kind and place of the parts stays readable in a protected file
                if (r.At < head || r.Type is 0x0809 or FilePass or 0x0194 or 0x0195 or 0x00E1 or 0x0196 or 0x0138) continue;
                var skip = r.Type == BoundSheet ? Math.Min(4, r.Length) : 0;
                plain.AsSpan(r.At + 4 + skip, r.Length - skip).CopyTo(result.AsSpan(r.At + 4 + skip));
            }
            CryptographicOperations.ZeroMemory(plain);
            BinaryPrimitives.WriteUInt16LittleEndian(result.AsSpan(head), Ignored);
            workbook = result;
        }
        return DecryptStatus.Ok;
    }

    /// <summary>Checks a password against the header of a protected .ppt.</summary>
    /// <param name="open">Decrypts a piece in place. Every piece is encrypted on its own, with a number that belongs to it.</param>
    /// <returns>Ok, PasswordRequired, WrongPassword, Unsupported or Damaged.</returns>
    public static DecryptStatus FindPowerPointKey(ReadOnlySpan<byte> header, string? password, out Action<int, Memory<byte>>? open)
    {
        var status = Rc4Key.Find(header, password, PowerPointDefaultPassword, out var key);
        open = key is null ? null : (number, piece) => key.Block(number).Run(piece.Span);
        return status;
    }

    private static IEnumerable<(int At, int Type, int Length)> Records(byte[] stream)
    {
        for (var at = 0; at + 4 <= stream.Length;)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
            var length = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2));
            if (at + 4 + length > stream.Length) yield break;
            yield return (at, type, length);
            at += 4 + length;
        }
    }

    /// <summary>The checked key of one file; every block of the stream gets a key of its own made from it.</summary>
    private sealed class Rc4Key : IDisposable
    {
        private readonly byte[] _secret;
        private readonly int _keyBytes; // 0: the MD5 kind

        private Rc4Key(byte[] secret, int keyBytes) => (_secret, _keyBytes) = (secret, keyBytes);

        public static DecryptStatus Find(ReadOnlySpan<byte> header, string? password, string? usual, out Rc4Key? key)
        {
            key = null;
            if (header.Length < 4) return DecryptStatus.Damaged;
            int major = BinaryPrimitives.ReadUInt16LittleEndian(header), minor = BinaryPrimitives.ReadUInt16LittleEndian(header[2..]);
            ReadOnlySpan<byte> salt, verifier, verifierHash;
            var keyBytes = 0;
            if ((major, minor) == (1, 1))
            {
                if (header.Length < 52) return DecryptStatus.Damaged;
                salt = header.Slice(4, 16);
                verifier = header.Slice(20, 16);
                verifierHash = header.Slice(36, 16);
            }
            else if (major is 2 or 3 or 4 && minor == 2)
            {
                if (header.Length < 12) return DecryptStatus.Damaged;
                var size = BinaryPrimitives.ReadUInt32LittleEndian(header[8..]);
                if (size < 32 || size > header.Length - 12) return DecryptStatus.Damaged;
                var description = header.Slice(12, (int)size);
                var cipher = BinaryPrimitives.ReadUInt32LittleEndian(description[8..]);
                var hash = BinaryPrimitives.ReadUInt32LittleEndian(description[12..]);
                var bits = BinaryPrimitives.ReadInt32LittleEndian(description[16..]);
                if (cipher is not (0 or 0x6801) || hash is not (0 or 0x8004)) return DecryptStatus.Unsupported;
                if (bits == 0) bits = 40;
                if (bits is < 40 or > 128 || bits % 8 != 0) return DecryptStatus.Unsupported;
                keyBytes = bits / 8;
                var check = header[(12 + (int)size)..];
                if (check.Length < 60 || BinaryPrimitives.ReadInt32LittleEndian(check) != 16) return DecryptStatus.Damaged;
                salt = check.Slice(4, 16);
                verifier = check.Slice(20, 16);
                verifierHash = check.Slice(40, 20);
            }
            else return DecryptStatus.Unsupported;

            if (password is null && usual is null) return DecryptStatus.PasswordRequired;
            byte[] both = [.. verifier, .. verifierHash];
            // a file that opens without asking has to open as well when a password was given for nothing
            foreach (var attempt in new[] { password, usual }.OfType<string>())
            {
                var made = new Rc4Key(Secret(attempt, salt, keyBytes), keyBytes);
                var plain = (byte[])both.Clone();
                made.Block(0).Run(plain);
                var actual = keyBytes == 0 ? MD5.HashData(plain.AsSpan(0, 16)) : SHA1.HashData(plain.AsSpan(0, 16));
                if (CryptographicOperations.FixedTimeEquals(actual, plain.AsSpan(16)))
                {
                    key = made;
                    return DecryptStatus.Ok;
                }
                made.Dispose();
            }
            return password is null ? DecryptStatus.PasswordRequired : DecryptStatus.WrongPassword;
        }

        private static byte[] Secret(string password, ReadOnlySpan<byte> salt, int keyBytes)
        {
            var letters = Encoding.Unicode.GetBytes(password);
            try
            {
                if (keyBytes != 0) return SHA1.HashData([.. salt, .. letters]);
                var first = MD5.HashData(letters);
                var repeated = new byte[16 * 21];
                for (var i = 0; i < 16; i++)
                {
                    first.AsSpan(0, 5).CopyTo(repeated.AsSpan(i * 21));
                    salt.CopyTo(repeated.AsSpan(i * 21 + 5));
                }
                return MD5.HashData(repeated)[..5];
            }
            finally
            {
                CryptographicOperations.ZeroMemory(letters);
            }
        }

        public Rc4 Block(int number)
        {
            Span<byte> input = stackalloc byte[24];
            _secret.CopyTo(input);
            BinaryPrimitives.WriteInt32LittleEndian(input[_secret.Length..], number);
            Span<byte> key = stackalloc byte[20];
            key.Clear();
            if (_keyBytes == 0)
            {
                MD5.HashData(input[..(_secret.Length + 4)], key);
                return new Rc4(key[..16]);
            }
            SHA1.HashData(input[..(_secret.Length + 4)], key);
            if (_keyBytes != 5) return new Rc4(key[.._keyBytes]);
            key[5..].Clear(); // a 40 bit key is filled up with zeros
            return new Rc4(key[..16]);
        }

        /// <summary>A copy of the stream, decrypted from <paramref name="from"/> on; the key belongs to the position in the stream.</summary>
        public byte[] Apply(byte[] stream, int blockSize, int from)
        {
            var result = (byte[])stream.Clone();
            for (int at = 0, n = 0; at < result.Length; at += blockSize, n++)
                Block(n).Run(result.AsSpan(at, Math.Min(blockSize, result.Length - at)));
            stream.AsSpan(0, Math.Min(from, stream.Length)).CopyTo(result);
            return result;
        }

        public void Dispose() => CryptographicOperations.ZeroMemory(_secret);
    }

    /// <summary>The RC4 cipher: not part of .NET, broken, and still what old Office files use.</summary>
    internal sealed class Rc4
    {
        private readonly byte[] _s = new byte[256];
        private int _i, _j;

        public Rc4(ReadOnlySpan<byte> key)
        {
            for (var i = 0; i < 256; i++) _s[i] = (byte)i;
            for (int i = 0, j = 0; i < 256; i++)
            {
                j = (j + _s[i] + key[i % key.Length]) & 0xFF;
                (_s[i], _s[j]) = (_s[j], _s[i]);
            }
        }

        public void Run(Span<byte> data)
        {
            for (var n = 0; n < data.Length; n++)
            {
                _i = (_i + 1) & 0xFF;
                _j = (_j + _s[_i]) & 0xFF;
                (_s[_i], _s[_j]) = (_s[_j], _s[_i]);
                data[n] ^= _s[(_s[_i] + _s[_j]) & 0xFF];
            }
        }
    }
}
