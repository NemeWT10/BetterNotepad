using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Protection;

/// <summary>How opening a protected file ended.</summary>
public enum DecryptStatus
{
    Ok,
    /// <summary>No password was given and the file needs one.</summary>
    PasswordRequired,
    WrongPassword,
    /// <summary>A kind of protection this app does not open (rights management, certificates, RC4).</summary>
    Unsupported,
    /// <summary>The file is broken or was changed after it was encrypted.</summary>
    Damaged,
}

/// <summary>The opened package (only when <see cref="Status"/> is Ok); the flag says the file opened with Excel's built-in password.</summary>
public sealed record DecryptResult(DecryptStatus Status, byte[]? Package = null, bool DefaultPassword = false, string Detail = "");

/// <summary>
/// Password protection of docx / xlsx (the Office encryption format): opening "agile" (2010 and later) and "standard" (2007)
/// files, and encrypting on save. Passwords are never kept or logged; derived keys are wiped after use.
/// </summary>
public static class OfficeCrypto
{
    /// <summary>The password Excel itself uses for files protected without asking for one.</summary>
    public const string ExcelDefaultPassword = "VelvetSweatshop";

    private const int Segment = 4096, MaxSpin = 10_000_000, SaveSpin = 100_000;
    private const string EncryptionNs = "http://schemas.microsoft.com/office/2006/encryption";
    private const string PasswordNs = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";

    private static readonly byte[] VerifierInputKey = [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79];
    private static readonly byte[] VerifierHashKey = [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e];
    private static readonly byte[] SecretKeyKey = [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6];
    private static readonly byte[] HmacKeyKey = [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6];
    private static readonly byte[] HmacValueKey = [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33];

    private sealed record Cipher(int SaltSize, int BlockSize, int KeySize, int HashSize, HashAlgorithmName Hash, byte[] Salt);

    private sealed class NotSupported(string what) : Exception(what);

    /// <summary>
    /// Opens a protected file. With no password the built-in default is tried, so a file needing none of the user's opens at once.
    /// Takes a moment by design (the key derivation is slow): call it on a background thread.
    /// </summary>
    public static DecryptResult Decrypt(ReadOnlyMemory<byte> file, string? password = null)
    {
        try
        {
            var container = CompoundFile.Open(file);
            if (!container.Exists("EncryptionInfo") || !container.Exists("EncryptedPackage"))
                return new(DecryptStatus.Unsupported, Detail: "The file is not encrypted in a known way.");
            if (container.SizeOf("EncryptionInfo") > 1 << 20) return new(DecryptStatus.Damaged, Detail: "The encryption description is too large.");
            var info = container.Read("EncryptionInfo");
            if (info.Length < 8) return new(DecryptStatus.Damaged, Detail: "The encryption description is cut short.");
            var package = container.Read("EncryptedPackage");
            if (package.Length < 8) return new(DecryptStatus.Damaged, Detail: "The encrypted content is cut short.");
            int major = BinaryPrimitives.ReadUInt16LittleEndian(info), minor = BinaryPrimitives.ReadUInt16LittleEndian(info.AsSpan(2));
            Func<string, byte[]?> open = (major, minor) switch
            {
                (4, 4) => Agile(info, package),
                (2 or 3 or 4, 2) => Standard(info, package),
                _ => throw new NotSupported($"Encryption version {major}.{minor} is not supported."),
            };
            if (password is null)
                return open(ExcelDefaultPassword) is { } d ? new(DecryptStatus.Ok, d, DefaultPassword: true) : new(DecryptStatus.PasswordRequired);
            return open(password) is { } p ? new(DecryptStatus.Ok, p) : new(DecryptStatus.WrongPassword);
        }
        catch (NotSupported e)
        {
            return new(DecryptStatus.Unsupported, Detail: e.Message);
        }
        catch (Exception e) when (e is InvalidDataException or CryptographicException or FormatException or ArgumentException or OverflowException)
        {
            return new(DecryptStatus.Damaged, Detail: e.Message);
        }
    }

    /// <summary>Protects a docx / xlsx package with a password: AES-256, SHA-512, 100 000 rounds, with an integrity check.</summary>
    public static byte[] Encrypt(ReadOnlySpan<byte> package, string password) => Encrypt(package, password, 256, HashAlgorithmName.SHA512, SaveSpin);

    /// <summary>The other variants of the format, for tests of reading them.</summary>
    internal static byte[] Encrypt(ReadOnlySpan<byte> package, string password, int keyBits, HashAlgorithmName hash, int spin)
    {
        ArgumentException.ThrowIfNullOrEmpty(password);
        var hashSize = CryptographicOperations.HashData(hash, []).Length;
        var keyData = new Cipher(16, 16, keyBits / 8, hashSize, hash, RandomNumberGenerator.GetBytes(16));
        var user = keyData with { Salt = RandomNumberGenerator.GetBytes(16) };
        var secret = RandomNumberGenerator.GetBytes(keyData.KeySize);
        var hmacKey = RandomNumberGenerator.GetBytes(hashSize);
        var verifier = RandomNumberGenerator.GetBytes(16);
        var passwordHash = HashPassword(user, password, spin);
        try
        {
            var encrypted = new byte[8 + (package.Length + 15) / 16 * 16];
            BinaryPrimitives.WriteInt64LittleEndian(encrypted, package.Length);
            using (var aes = Aes.Create())
            {
                aes.Key = secret;
                var plain = new byte[Segment];
                for (int at = 0, n = 0; at < package.Length; at += Segment, n++)
                {
                    var length = Math.Min(Segment, package.Length - at);
                    var padded = (length + 15) / 16 * 16;
                    package.Slice(at, length).CopyTo(plain);
                    plain.AsSpan(length, padded - length).Clear();
                    aes.EncryptCbc(plain.AsSpan(0, padded), SegmentIv(keyData, n), encrypted.AsSpan(8 + at), PaddingMode.None);
                }
                CryptographicOperations.ZeroMemory(plain);
            }

            var hmac = CryptographicOperations.HmacData(keyData.Hash, hmacKey, encrypted);
            var encryptedHmacKey = Cbc(secret, Iv(keyData, HmacKeyKey), hmacKey, encrypt: true);
            var encryptedHmacValue = Cbc(secret, Iv(keyData, HmacValueKey), hmac, encrypt: true);

            var encryptedInput = WithKey(user, passwordHash, VerifierInputKey, k => Cbc(k, user.Salt, verifier, true));
            var encryptedHash = WithKey(user, passwordHash, VerifierHashKey, k => Cbc(k, user.Salt, CryptographicOperations.HashData(user.Hash, verifier), true));
            var encryptedSecret = WithKey(user, passwordHash, SecretKeyKey, k => Cbc(k, user.Salt, secret, true));

            var common = $"saltSize=\"16\" blockSize=\"16\" keyBits=\"{keyBits}\" hashSize=\"{hashSize}\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"{hash.Name}\"";
            var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
                + $"<encryption xmlns=\"{EncryptionNs}\" xmlns:p=\"{PasswordNs}\" xmlns:c=\"http://schemas.microsoft.com/office/2006/keyEncryptor/certificate\">"
                + $"<keyData {common} saltValue=\"{B64(keyData.Salt)}\"/>"
                + $"<dataIntegrity encryptedHmacKey=\"{B64(encryptedHmacKey)}\" encryptedHmacValue=\"{B64(encryptedHmacValue)}\"/>"
                + $"<keyEncryptors><keyEncryptor uri=\"{PasswordNs}\"><p:encryptedKey spinCount=\"{spin}\" {common} saltValue=\"{B64(user.Salt)}\" "
                + $"encryptedVerifierHashInput=\"{B64(encryptedInput)}\" encryptedVerifierHashValue=\"{B64(encryptedHash)}\" encryptedKeyValue=\"{B64(encryptedSecret)}\"/>"
                + "</keyEncryptor></keyEncryptors></encryption>";
            var info = new byte[8 + Encoding.UTF8.GetByteCount(xml)];
            BinaryPrimitives.WriteUInt16LittleEndian(info, 4);
            BinaryPrimitives.WriteUInt16LittleEndian(info.AsSpan(2), 4);
            BinaryPrimitives.WriteUInt32LittleEndian(info.AsSpan(4), 0x40);
            Encoding.UTF8.GetBytes(xml, info.AsSpan(8));

            var file = new CompoundWriter();
            file.Add("EncryptionInfo", info);
            file.Add("EncryptedPackage", encrypted);
            DataSpaces.Add(file);
            return file.ToArray();
        }
        finally
        {
            CryptographicOperations.ZeroMemory(secret);
            CryptographicOperations.ZeroMemory(hmacKey);
            CryptographicOperations.ZeroMemory(passwordHash);
        }
    }

    // ───────────── agile ─────────────

    private static Func<string, byte[]?> Agile(byte[] info, byte[] package)
    {
        var root = XmlParser.Parse(Encoding.UTF8.GetString(info, 8, info.Length - 8));
        // element names get whatever prefix their namespace has here: look them up by local name
        var keyDataXml = root.Descendants().FirstOrDefault(e => e.Local == "keyData") ?? throw new InvalidDataException("No key data.");
        var userXml = root.Descendants().FirstOrDefault(e => e.Local == "encryptedKey" && e["spinCount"] is not null)
            ?? throw new NotSupported("The file is protected with a certificate or rights management, not with a password.");
        var integrity = root.Descendants().FirstOrDefault(e => e.Local == "dataIntegrity");
        var keyData = ReadCipher(keyDataXml);
        var user = ReadCipher(userXml);
        var spin = userXml.Int("spinCount") ?? -1;
        if (spin is < 0 or > MaxSpin) throw new InvalidDataException("The spin count is out of range.");
        var encryptedInput = Blob(userXml, "encryptedVerifierHashInput");
        var encryptedHash = Blob(userXml, "encryptedVerifierHashValue");
        var encryptedSecret = Blob(userXml, "encryptedKeyValue");

        return password =>
        {
            var passwordHash = HashPassword(user, password, spin);
            byte[]? secret = null;
            try
            {
                var iv = Fit(user.Salt, user.BlockSize);
                var input = WithKey(user, passwordHash, VerifierInputKey, k => Cbc(k, iv, encryptedInput, false));
                var expected = WithKey(user, passwordHash, VerifierHashKey, k => Cbc(k, iv, encryptedHash, false));
                if (input.Length < user.SaltSize || expected.Length < user.HashSize) throw new InvalidDataException("The password check is cut short.");
                var actual = CryptographicOperations.HashData(user.Hash, input.AsSpan(0, user.SaltSize));
                if (!CryptographicOperations.FixedTimeEquals(actual, expected.AsSpan(0, user.HashSize))) return null;

                secret = WithKey(user, passwordHash, SecretKeyKey, k => Cbc(k, iv, encryptedSecret, false));
                if (secret.Length < keyData.KeySize) throw new InvalidDataException("The key is cut short.");
                Array.Resize(ref secret, keyData.KeySize);
                if (integrity is not null) CheckIntegrity(keyData, secret, integrity, package);
                return DecryptSegments(keyData, secret, package);
            }
            finally
            {
                CryptographicOperations.ZeroMemory(passwordHash);
                if (secret is not null) CryptographicOperations.ZeroMemory(secret);
            }
        };
    }

    private static void CheckIntegrity(Cipher keyData, byte[] secret, XElem integrity, byte[] package)
    {
        var key = Cbc(secret, Iv(keyData, HmacKeyKey), Blob(integrity, "encryptedHmacKey"), false);
        var value = Cbc(secret, Iv(keyData, HmacValueKey), Blob(integrity, "encryptedHmacValue"), false);
        if (key.Length < keyData.HashSize || value.Length < keyData.HashSize) throw new InvalidDataException("The integrity check is cut short.");
        var actual = CryptographicOperations.HmacData(keyData.Hash, key.AsSpan(0, keyData.HashSize), package);
        CryptographicOperations.ZeroMemory(key);
        if (!CryptographicOperations.FixedTimeEquals(actual, value.AsSpan(0, keyData.HashSize)))
            throw new InvalidDataException("The file was changed or damaged after it was encrypted.");
    }

    private static byte[] DecryptSegments(Cipher keyData, byte[] secret, byte[] package)
    {
        var result = new byte[PlainLength(package)];
        using var aes = Aes.Create();
        aes.Key = secret;
        var plain = new byte[Segment];
        for (int at = 0, n = 0; at < result.Length; at += Segment, n++)
        {
            var length = Math.Min(Segment, package.Length - 8 - at) / 16 * 16;
            aes.DecryptCbc(package.AsSpan(8 + at, length), SegmentIv(keyData, n), plain, PaddingMode.None);
            plain.AsSpan(0, Math.Min(length, result.Length - at)).CopyTo(result.AsSpan(at));
        }
        CryptographicOperations.ZeroMemory(plain);
        return result;
    }

    /// <summary>The size written before the content; it cannot be more than what follows.</summary>
    private static int PlainLength(byte[] package)
    {
        var length = BinaryPrimitives.ReadInt64LittleEndian(package);
        if (length < 0 || length > (package.Length - 8) / 16 * 16) throw new InvalidDataException("The encrypted content is cut short.");
        return (int)length;
    }

    private static Cipher ReadCipher(XElem e)
    {
        if (e["cipherAlgorithm"] != "AES") throw new NotSupported($"The cipher {e["cipherAlgorithm"]} is not supported.");
        if (e["cipherChaining"] != "ChainingModeCBC") throw new NotSupported($"The chaining mode {e["cipherChaining"]} is not supported.");
        var (hash, hashSize) = e["hashAlgorithm"] switch
        {
            "SHA1" => (HashAlgorithmName.SHA1, 20),
            "SHA256" => (HashAlgorithmName.SHA256, 32),
            "SHA384" => (HashAlgorithmName.SHA384, 48),
            "SHA512" => (HashAlgorithmName.SHA512, 64),
            var other => throw new NotSupported($"The hash {other} is not supported."),
        };
        int saltSize = e.Int("saltSize") ?? 0, blockSize = e.Int("blockSize") ?? 0, bits = e.Int("keyBits") ?? 0;
        var salt = Blob(e, "saltValue");
        if (blockSize != 16 || bits is not (128 or 192 or 256) || saltSize is < 1 or > 64 || salt.Length != saltSize || e.Int("hashSize") != hashSize)
            throw new InvalidDataException("The encryption settings are not valid.");
        return new Cipher(saltSize, blockSize, bits / 8, hashSize, hash, salt);
    }

    private static byte[] Blob(XElem e, string name)
    {
        var text = e[name] ?? throw new InvalidDataException($"The value {name} is missing.");
        if (text.Length > 512) throw new InvalidDataException($"The value {name} is too long.");
        return Convert.FromBase64String(text);
    }

    private static byte[] HashPassword(Cipher c, string password, int spin)
    {
        var chars = Encoding.Unicode.GetBytes(password);
        var first = new byte[c.Salt.Length + chars.Length];
        c.Salt.CopyTo(first, 0);
        chars.CopyTo(first, c.Salt.Length);
        var buffer = new byte[4 + c.HashSize];
        CryptographicOperations.HashData(c.Hash, first, buffer.AsSpan(4));
        CryptographicOperations.ZeroMemory(chars);
        CryptographicOperations.ZeroMemory(first);
        Span<byte> next = stackalloc byte[64];
        for (var i = 0; i < spin; i++)
        {
            BinaryPrimitives.WriteInt32LittleEndian(buffer, i);
            CryptographicOperations.HashData(c.Hash, buffer, next);
            next[..c.HashSize].CopyTo(buffer.AsSpan(4));
        }
        var result = buffer.AsSpan(4).ToArray();
        CryptographicOperations.ZeroMemory(buffer);
        CryptographicOperations.ZeroMemory(next);
        return result;
    }

    private static byte[] WithKey(Cipher c, byte[] passwordHash, byte[] blockKey, Func<byte[], byte[]> use)
    {
        var hash = CryptographicOperations.HashData(c.Hash, [.. passwordHash, .. blockKey]);
        var key = Fit(hash, c.KeySize);
        try
        {
            return use(key);
        }
        finally
        {
            CryptographicOperations.ZeroMemory(hash);
            CryptographicOperations.ZeroMemory(key);
        }
    }

    /// <summary>Cut, or filled with 0x36, to the wanted length.</summary>
    private static byte[] Fit(byte[] value, int length)
    {
        var result = new byte[length];
        result.AsSpan().Fill(0x36);
        value.AsSpan(0, Math.Min(length, value.Length)).CopyTo(result);
        return result;
    }

    private static byte[] Iv(Cipher c, byte[] blockKey) => Fit(CryptographicOperations.HashData(c.Hash, [.. c.Salt, .. blockKey]), c.BlockSize);

    private static byte[] SegmentIv(Cipher c, int segment)
    {
        var number = new byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(number, segment);
        return Iv(c, number);
    }

    /// <summary>AES-CBC without padding; data to encrypt is filled with zeros to a whole block.</summary>
    private static byte[] Cbc(byte[] key, byte[] iv, byte[] data, bool encrypt)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        var vector = Fit(iv, 16);
        if (!encrypt)
            return data.Length % 16 == 0 ? aes.DecryptCbc(data, vector, PaddingMode.None) : throw new InvalidDataException("An encrypted value has a wrong length.");
        var whole = new byte[(data.Length + 15) / 16 * 16];
        data.CopyTo(whole, 0);
        return aes.EncryptCbc(whole, vector, PaddingMode.None);
    }

    private static string B64(byte[] b) => Convert.ToBase64String(b);

    // ───────────── standard (Office 2007) ─────────────

    private static Func<string, byte[]?> Standard(byte[] info, byte[] package)
    {
        var flags = BinaryPrimitives.ReadUInt32LittleEndian(info.AsSpan(4));
        if ((flags & 0x10) != 0 || (flags & 0x20) == 0) throw new NotSupported("Only AES standard encryption is supported.");
        var headerSize = BinaryPrimitives.ReadInt32LittleEndian(info.AsSpan(8));
        if (headerSize is < 32 or > 4096 || 12 + headerSize + 4 + 16 + 16 + 4 + 32 > info.Length) throw new InvalidDataException("The encryption header is not valid.");
        var header = info.AsSpan(12, headerSize);
        var algorithm = BinaryPrimitives.ReadUInt32LittleEndian(header[8..]);
        var hashAlgorithm = BinaryPrimitives.ReadUInt32LittleEndian(header[12..]);
        var bits = BinaryPrimitives.ReadInt32LittleEndian(header[16..]);
        if (algorithm is not (0x660E or 0x660F or 0x6610) || hashAlgorithm is not (0 or 0x8004) || bits is not (128 or 192 or 256))
            throw new NotSupported("Only AES with SHA-1 is supported.");
        var at = 12 + headerSize;
        if (BinaryPrimitives.ReadInt32LittleEndian(info.AsSpan(at)) != 16) throw new InvalidDataException("The salt is not valid.");
        var salt = info.AsSpan(at + 4, 16).ToArray();
        var encryptedVerifier = info.AsSpan(at + 20, 16).ToArray();
        var encryptedHash = info.AsSpan(at + 40, 32).ToArray();

        return password =>
        {
            var cipher = new Cipher(16, 16, bits / 8, 20, HashAlgorithmName.SHA1, salt);
            var hash = HashPassword(cipher, password, 50_000);
            var last = SHA1.HashData([.. hash, 0, 0, 0, 0]);
            byte[] x1 = new byte[64], x2 = new byte[64];
            x1.AsSpan().Fill(0x36);
            x2.AsSpan().Fill(0x5C);
            for (var i = 0; i < last.Length; i++)
            {
                x1[i] ^= last[i];
                x2[i] ^= last[i];
            }
            byte[] both = [.. SHA1.HashData(x1), .. SHA1.HashData(x2)];
            var key = both[..(bits / 8)];
            try
            {
                using var aes = Aes.Create();
                aes.Key = key;
                var verifier = aes.DecryptEcb(encryptedVerifier, PaddingMode.None);
                var expected = aes.DecryptEcb(encryptedHash, PaddingMode.None);
                if (!CryptographicOperations.FixedTimeEquals(SHA1.HashData(verifier), expected.AsSpan(0, 20))) return null;
                var result = new byte[PlainLength(package)];
                var whole = (result.Length + 15) / 16 * 16;
                var plain = aes.DecryptEcb(package.AsSpan(8, whole), PaddingMode.None);
                plain.AsSpan(0, result.Length).CopyTo(result);
                CryptographicOperations.ZeroMemory(plain);
                // this format carries no integrity check: at least the content must be a package
                if (result.Length < 4 || BinaryPrimitives.ReadUInt32LittleEndian(result) != 0x04034B50) throw new InvalidDataException("The encrypted content is damaged.");
                return result;
            }
            finally
            {
                foreach (var secret in (byte[][])[hash, last, x1, x2, both, key]) CryptographicOperations.ZeroMemory(secret);
            }
        };
    }
}
