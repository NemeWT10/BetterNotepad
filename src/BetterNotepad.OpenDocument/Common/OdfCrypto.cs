using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>How one part is encrypted, as the manifest says it (manifest:encryption-data).</summary>
internal sealed record OdfEncryption(OdfCipher Cipher, byte[] Vector, byte[] Salt, int Iterations, int KeySize, bool Sha256Start, byte[]? Checksum, bool ChecksumIsSha256, bool ChecksumOfStart, long Size)
{
    /// <summary>Set for a key made with Argon2id: passes, memory in KiB, lanes.</summary>
    public (int Passes, int Memory, int Lanes)? Argon { get; init; }

    public static OdfEncryption Read(XElem data, long size)
    {
        var algorithm = data.Child("manifest:algorithm") ?? throw Unknown();
        var key = data.Child("manifest:key-derivation") ?? throw Unknown();
        var start = data.Child("manifest:start-key-generation");
        var name = algorithm["manifest:algorithm-name"] ?? "";
        var cipher = Is(name, "Blowfish CFB") || name.EndsWith("#blowfish", StringComparison.OrdinalIgnoreCase) ? OdfCipher.Blowfish
            : name.EndsWith("#aes256-cbc", StringComparison.Ordinal) || name.EndsWith("#aes192-cbc", StringComparison.Ordinal) || name.EndsWith("#aes128-cbc", StringComparison.Ordinal) ? OdfCipher.AesCbc
            : name.EndsWith("#aes256-gcm", StringComparison.Ordinal) || name.EndsWith("#aes128-gcm", StringComparison.Ordinal) ? OdfCipher.AesGcm : throw Unknown();
        var derivation = key["manifest:key-derivation-name"] ?? "PBKDF2";
        var argon = derivation.EndsWith("argon2id", StringComparison.OrdinalIgnoreCase);
        if (!argon && !derivation.EndsWith("PBKDF2", StringComparison.OrdinalIgnoreCase)) throw Unknown();
        var keySize = key.Int("manifest:key-size") ?? (name.Contains("256", StringComparison.Ordinal) ? 32 : name.Contains("192", StringComparison.Ordinal) ? 24 : 16);
        var startName = start?["manifest:start-key-generation-name"] ?? "SHA1";
        var sum = data["manifest:checksum"];
        var sumType = data["manifest:checksum-type"] ?? "";
        var result = new OdfEncryption(cipher, Bytes(algorithm["manifest:initialisation-vector"]), Bytes(key["manifest:salt"]), key.Int("manifest:iteration-count") ?? 1024, keySize,
            startName.EndsWith("sha256", StringComparison.OrdinalIgnoreCase), sum is null ? null : Bytes(sum), sumType.Contains("sha256", StringComparison.OrdinalIgnoreCase),
            sumType.EndsWith("1k", StringComparison.OrdinalIgnoreCase), size)
        {
            Argon = argon ? (key.Int("manifest:argon2-iterations") ?? key.Int("loext:argon2-iterations") ?? 3, key.Int("manifest:argon2-memory") ?? key.Int("loext:argon2-memory") ?? 65536,
                key.Int("manifest:argon2-lanes") ?? key.Int("loext:argon2-lanes") ?? 4) : null,
        };
        // a file may not make us calculate for hours or take all memory
        if (result.KeySize is not (16 or 24 or 32) || result.Iterations is < 1 or > 10_000_000 || result.Argon is { } a && (a.Passes is < 1 or > 64 || a.Memory is < 8 or > 1 << 20 || a.Lanes is < 1 or > 64)) throw Unknown();
        return result;

        static bool Is(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
        static byte[] Bytes(string? s) => Convert.FromBase64String(s ?? "");
        static ForeignException Unknown() => new(ForeignProblem.Unsupported, "The file is protected in a way that is not supported.");
    }
}

internal enum OdfCipher : byte { AesCbc, AesGcm, Blowfish }

/// <summary>
/// The keys made from one password. Each part may have its own salt; making a key is slow on purpose, so those already made are kept for parts
/// that share one.
/// </summary>
internal sealed class OdfKeys(string password)
{
    private readonly Dictionary<string, byte[]> _made = new(StringComparer.Ordinal);

    public byte[] For(OdfEncryption how)
    {
        var id = $"{Convert.ToHexString(how.Salt)} {how.Iterations} {how.KeySize} {how.Sha256Start} {how.Argon}";
        if (_made.TryGetValue(id, out var key)) return key;
        var text = Encoding.UTF8.GetBytes(password);
        var start = how.Sha256Start ? SHA256.HashData(text) : SHA1.HashData(text);
        key = how.Argon is { } a ? Argon2.Id(start, how.Salt, [], [], a.Passes, a.Memory, a.Lanes, how.KeySize)
            : Rfc2898DeriveBytes.Pbkdf2(start, how.Salt, how.Iterations, HashAlgorithmName.SHA1, how.KeySize);
        return _made[id] = key;
    }
}

/// <summary>
/// Password protection of OpenDocument: every part is compressed, then encrypted with a key made from the password. Read: AES with CBC (ODF 1.2
/// and 1.3) and GCM (LibreOffice since 24.2), Blowfish (OpenOffice up to 3.3). Written: AES-256 with CBC, which all of them open.
/// </summary>
internal static class OdfCrypto
{
    private const int Iterations = 100_000;

    /// <summary>The part as it was before it was compressed and encrypted.</summary>
    /// <exception cref="ForeignException">The password is wrong.</exception>
    public static byte[] Decrypt(byte[] data, OdfEncryption how, OdfKeys keys)
    {
        var key = keys.For(how);
        byte[]? packed;
        switch (how.Cipher)
        {
            case OdfCipher.AesGcm:
                // the vector stands in front of the data as well (as W3C wants it); the tag tells which way it was
                packed = Gcm(data.AsSpan(), key, null) ?? Gcm(data.AsSpan(), key, how.Vector);
                break;
            case OdfCipher.AesCbc:
                if (data.Length == 0 || data.Length % 16 != 0) throw new InvalidDataException("An encrypted part is cut short.");
                using (var aes = Aes.Create())
                {
                    aes.Key = key;
                    packed = aes.DecryptCbc(data, how.Vector.AsSpan(0, 16), PaddingMode.None);
                }
                // only the last byte of the filling says something: how long it is
                packed = packed[^1] is >= 1 and <= 16 and var fill ? packed[..^fill] : null;
                break;
            default:
                packed = new Blowfish(key).DecryptFeedback(data, how.Vector);
                break;
        }
        if (packed is null) throw Wrong();
        if (how.Checksum is { Length: > 0 } sum)
        {
            var part = how.ChecksumOfStart ? packed.AsSpan(0, Math.Min(1024, packed.Length)) : packed;
            var is256 = how.ChecksumIsSha256;
            if (!(is256 ? SHA256.HashData(part) : SHA1.HashData(part)).AsSpan().SequenceEqual(sum) && !(how.Cipher == OdfCipher.Blowfish && SHA1.HashData(packed).AsSpan().SequenceEqual(sum))) throw Wrong();
        }
        return Inflate(packed, how) ?? throw Wrong();
    }

    private static ForeignException Wrong() => new(ForeignProblem.WrongPassword, "The password is wrong.");

    private static byte[]? Gcm(ReadOnlySpan<byte> data, byte[] key, byte[]? vector)
    {
        var at = vector is null ? 12 : 0;
        if (data.Length < at + 16 || vector is { Length: not 12 }) return null;
        var plain = new byte[data.Length - at - 16];
        try
        {
            using var aes = new AesGcm(key, 16);
            aes.Decrypt(vector ?? data[..12], data[at..^16], data[^16..], plain);
            return plain;
        }
        catch (AuthenticationTagMismatchException)
        {
            return null;
        }
    }

    /// <summary>
    /// The part unpacked; null when it is not one, which without a checksum means the wrong password. What cannot be told for certain (neither a
    /// checksum nor a size in the manifest) is refused rather than shown.
    /// </summary>
    private static byte[]? Inflate(byte[] packed, OdfEncryption how)
    {
        // what is encrypted as a whole is a zip already and may not have been compressed again
        if (packed is [0x50, 0x4B, 3, 4, ..] && how.Size == packed.Length) return packed;
        var certain = how.Checksum is { Length: > 0 } || how.Cipher == OdfCipher.AesGcm;
        if (!certain && how.Size <= 0) throw new ForeignException(ForeignProblem.Unsupported, "The file is protected without anything to check the password by.");
        try
        {
            using var from = new DeflateStream(new MemoryStream(packed, writable: false), CompressionMode.Decompress);
            var to = new MemoryStream();
            var buffer = new byte[81920];
            for (int n; (n = from.Read(buffer, 0, buffer.Length)) > 0;)
            {
                to.Write(buffer, 0, n);
                if (to.Length > OdfXml.MaxLength) throw new InvalidDataException("An encrypted part is too large.");
            }
            if (how.Size > 0 && to.Length != how.Size) return certain ? throw new InvalidDataException("An encrypted part is damaged.") : null;
            return to.ToArray();
        }
        catch (InvalidDataException) when (!certain)
        {
            return null;
        }
    }

    /// <summary>Encrypts a part; <paramref name="manifest"/> gets the element that says how. Each part has its own vector, all share the salt.</summary>
    public static byte[] Encrypt(byte[] part, byte[] salt, byte[] key, out string manifest)
    {
        var to = new MemoryStream();
        using (var deflate = new DeflateStream(to, CompressionLevel.Optimal, leaveOpen: true)) deflate.Write(part);
        var packed = to.ToArray();
        var vector = RandomNumberGenerator.GetBytes(16);
        using var aes = Aes.Create();
        aes.Key = key;
        var data = aes.EncryptCbc(packed, vector, PaddingMode.PKCS7);
        var sum = SHA256.HashData(packed.AsSpan(0, Math.Min(1024, packed.Length)));
        manifest = $"<manifest:encryption-data manifest:checksum-type=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k\" manifest:checksum=\"{Convert.ToBase64String(sum)}\">"
            + $"<manifest:algorithm manifest:algorithm-name=\"http://www.w3.org/2001/04/xmlenc#aes256-cbc\" manifest:initialisation-vector=\"{Convert.ToBase64String(vector)}\"/>"
            + $"<manifest:key-derivation manifest:key-derivation-name=\"PBKDF2\" manifest:key-size=\"32\" manifest:iteration-count=\"{Iterations}\" manifest:salt=\"{Convert.ToBase64String(salt)}\"/>"
            + "<manifest:start-key-generation manifest:start-key-generation-name=\"http://www.w3.org/2000/09/xmldsig#sha256\" manifest:key-size=\"32\"/></manifest:encryption-data>";
        return data;
    }

    public static byte[] MakeKey(string password, byte[] salt) => Rfc2898DeriveBytes.Pbkdf2(SHA256.HashData(Encoding.UTF8.GetBytes(password)), salt, Iterations, HashAlgorithmName.SHA1, 32);
}
