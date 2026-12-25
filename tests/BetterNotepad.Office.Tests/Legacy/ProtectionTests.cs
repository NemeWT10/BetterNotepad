using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Tests.Legacy;

public class CompoundFileTests
{
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(64)]
    [InlineData(4095)]
    [InlineData(4096)]
    [InlineData(100_000)]
    [InlineData(9 << 20)] // needs more FAT sectors than the header lists
    public void Streams_come_back_as_written(int size)
    {
        var big = Noise(size, 1);
        var w = new CompoundWriter();
        w.Add("big", big);
        w.Add("small", [1, 2, 3]);
        w.Add("folder/inner/name", Noise(700, 2));
        var c = CompoundFile.Open(w.ToArray());
        Assert.Equal(big, c.Read("big"));
        Assert.Equal([1, 2, 3], c.Read("SMALL"));
        Assert.Equal(Noise(700, 2), c.Read("folder/inner/name"));
        Assert.Equal(3, c.StreamPaths.Count());
    }

    [Fact]
    public void Many_streams_in_one_storage_are_all_found()
    {
        var w = new CompoundWriter();
        for (var i = 0; i < 200; i++) w.Add("s" + i, BitConverter.GetBytes(i));
        var c = CompoundFile.Open(w.ToArray());
        for (var i = 0; i < 200; i++) Assert.Equal(BitConverter.GetBytes(i), c.Read("s" + i));
    }

    [Fact]
    public void Kinds_are_told_apart()
    {
        static byte[] With(params string[] names)
        {
            var w = new CompoundWriter();
            foreach (var n in names) w.Add(n, new byte[10]);
            return w.ToArray();
        }

        Assert.Equal(OfficeFileKind.OldWord, FileSniffer.Detect(With("WordDocument", "1Table")));
        Assert.Equal(OfficeFileKind.OldExcel, FileSniffer.Detect(With("Workbook")));
        Assert.Equal(OfficeFileKind.OldExcel, FileSniffer.Detect(With("Book")));
        Assert.Equal(OfficeFileKind.Encrypted, FileSniffer.Detect(With("EncryptionInfo", "EncryptedPackage")));
        Assert.Equal(OfficeFileKind.OldPowerPoint, FileSniffer.Detect(With("PowerPoint Document", "Current User")));
        Assert.Equal(OfficeFileKind.OtherCompound, FileSniffer.Detect(With("__properties_version1.0")));
        Assert.Equal(OfficeFileKind.Zip, FileSniffer.Detect("PK\u0003\u0004..."u8.ToArray()));
        Assert.Equal(OfficeFileKind.Unknown, FileSniffer.Detect("plain text"u8.ToArray()));
        Assert.Equal(OfficeFileKind.Unknown, FileSniffer.Detect(Array.Empty<byte>()));
        Assert.Equal(OfficeFileKind.Damaged, FileSniffer.Detect(With("Workbook")[..600]));
    }

    [Fact]
    public void Damaged_compound_files_end_in_one_kind_of_exception()
    {
        var w = new CompoundWriter();
        w.Add("big", Noise(20_000, 3));
        w.Add("folder/small", Noise(100, 4));
        var good = w.ToArray();
        var random = new Random(5);
        for (var run = 0; run < 3000; run++)
        {
            var bytes = run % 3 == 0 ? good[..random.Next(good.Length)] : (byte[])good.Clone();
            for (var i = 0; i < 1 + run % 6 && bytes.Length > 0; i++)
            {
                // half of the damage goes into the header, the FAT and the directory
                var at = random.Next(2) == 0 ? random.Next(Math.Min(bytes.Length, 1536)) : random.Next(bytes.Length);
                bytes[at] = (byte)(random.Next(4) == 0 ? 0xFF : random.Next(256));
            }
            try
            {
                var c = CompoundFile.Open(bytes);
                foreach (var p in c.StreamPaths) Assert.True(c.Read(p).Length <= bytes.Length);
            }
            catch (InvalidDataException)
            {
            }
        }
    }

    internal static byte[] Noise(int length, int seed)
    {
        var b = new byte[length];
        new Random(seed).NextBytes(b);
        return b;
    }
}

public class OfficeCryptoTests
{
    private const string Password = "zażółć 1234";

    /// <summary>Anything that starts like a zip will do as content.</summary>
    private static byte[] Package(int length)
    {
        var b = CompoundFileTests.Noise(length, length);
        "PK\u0003\u0004"u8.CopyTo(b);
        return b;
    }

    [Theory]
    [InlineData(128, "SHA1", 100)]
    [InlineData(5000, "SHA1", 128)]
    [InlineData(4096, "SHA256", 192)]
    [InlineData(70_000, "SHA384", 256)]
    [InlineData(8193, "SHA512", 256)]
    public void Agile_variants_round_trip(int length, string hash, int keyBits)
    {
        if (keyBits == 100) keyBits = 128;
        var package = Package(length);
        var file = OfficeCrypto.Encrypt(package, Password, keyBits, new HashAlgorithmName(hash), 500);
        var opened = OfficeCrypto.Decrypt(file, Password);
        Assert.Equal(DecryptStatus.Ok, opened.Status);
        Assert.Equal(package, opened.Package);
        Assert.False(opened.DefaultPassword);
    }

    [Fact]
    public void Saving_protects_with_aes256_sha512_and_the_password_is_checked()
    {
        var package = Package(30_000);
        var file = OfficeCrypto.Encrypt(package, Password);
        var c = CompoundFile.Open(file);
        var xml = Encoding.UTF8.GetString(c.Read("EncryptionInfo")[8..]);
        Assert.Contains("spinCount=\"100000\"", xml);
        Assert.Contains("keyBits=\"256\"", xml);
        Assert.Contains("hashAlgorithm=\"SHA512\"", xml);
        Assert.True(c.Exists("\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary"));
        Assert.Equal(OfficeFileKind.Encrypted, FileSniffer.Detect(file));
        Assert.Equal(package, OfficeCrypto.Decrypt(file, Password).Package);
        Assert.Equal(DecryptStatus.WrongPassword, OfficeCrypto.Decrypt(file, "zazolc 1234").Status);
        Assert.Equal(DecryptStatus.WrongPassword, OfficeCrypto.Decrypt(file, "").Status);
        Assert.Equal(DecryptStatus.PasswordRequired, OfficeCrypto.Decrypt(file).Status);
    }

    [Fact]
    public void Default_password_opens_without_asking()
    {
        var file = OfficeCrypto.Encrypt(Package(100), OfficeCrypto.ExcelDefaultPassword, 128, HashAlgorithmName.SHA1, 1000);
        var opened = OfficeCrypto.Decrypt(file);
        Assert.Equal(DecryptStatus.Ok, opened.Status);
        Assert.True(opened.DefaultPassword);
    }

    [Theory]
    [InlineData(128)]
    [InlineData(192)]
    [InlineData(256)]
    public void Standard_encryption_opens(int keyBits)
    {
        var package = Package(9000);
        var file = Standard(package, Password, keyBits);
        var opened = OfficeCrypto.Decrypt(file, Password);
        Assert.Equal(DecryptStatus.Ok, opened.Status);
        Assert.Equal(package, opened.Package);
        Assert.Equal(DecryptStatus.WrongPassword, OfficeCrypto.Decrypt(file, "x").Status);
    }

    [Fact]
    public void A_changed_file_is_reported_as_damaged()
    {
        var file = OfficeCrypto.Encrypt(Package(20_000), Password, 256, HashAlgorithmName.SHA512, 100);
        var c = CompoundFile.Open(file);
        var package = c.Read("EncryptedPackage");
        var at = file.AsSpan().IndexOf(package.AsSpan(100, 64));
        file[at] ^= 1;
        Assert.Equal(DecryptStatus.Damaged, OfficeCrypto.Decrypt(file, Password).Status);
    }

    [Fact]
    public void Unknown_protection_is_reported_as_unsupported()
    {
        var w = new CompoundWriter();
        w.Add("EncryptionInfo", [1, 0, 1, 0, 0, 0, 0, 0, 0, 0]); // RC4
        w.Add("EncryptedPackage", new byte[64]);
        Assert.Equal(DecryptStatus.Unsupported, OfficeCrypto.Decrypt(w.ToArray(), "x").Status);
        var plain = new CompoundWriter();
        plain.Add("Workbook", new byte[64]);
        Assert.Equal(DecryptStatus.Unsupported, OfficeCrypto.Decrypt(plain.ToArray(), "x").Status);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Damaged_protected_files_never_throw_or_hang(bool standard)
    {
        var good = standard ? Standard(Package(3000), "p", 128) : OfficeCrypto.Encrypt(Package(3000), "p", 128, HashAlgorithmName.SHA1, 10);
        var c = CompoundFile.Open(good);
        var info = c.Read("EncryptionInfo");
        var package = c.Read("EncryptedPackage");
        var random = new Random(7);
        // standard files spin 50 000 times for every try: fewer runs
        for (var run = 0; run < (standard ? 60 : 1500); run++)
        {
            byte[] i = (byte[])info.Clone(), p = (byte[])package.Clone();
            if (run % 4 == 0) i = i[..random.Next(i.Length)];
            if (run % 4 == 1) p = p[..random.Next(p.Length)];
            if (run % 4 == 2) BinaryPrimitives.WriteInt64LittleEndian(p, random.NextInt64(long.MinValue, long.MaxValue));
            for (var n = 0; n < 1 + run % 3 && i.Length > 8; n++) i[random.Next(8, i.Length)] = (byte)random.Next(32, 127);
            var w = new CompoundWriter();
            w.Add("EncryptionInfo", i);
            w.Add("EncryptedPackage", p);
            var result = OfficeCrypto.Decrypt(w.ToArray(), "p");
            if (result.Status == DecryptStatus.Ok) Assert.True(result.Package!.Length <= p.Length);
        }
    }

    [Fact]
    public void A_huge_spin_count_is_refused()
    {
        var file = OfficeCrypto.Encrypt(Package(100), "p", 128, HashAlgorithmName.SHA1, 10);
        var c = CompoundFile.Open(file);
        var info = c.Read("EncryptionInfo");
        var xml = Encoding.UTF8.GetString(info, 8, info.Length - 8).Replace("spinCount=\"10\"", "spinCount=\"2000000000\"");
        var w = new CompoundWriter();
        w.Add("EncryptionInfo", [.. info[..8], .. Encoding.UTF8.GetBytes(xml)]);
        w.Add("EncryptedPackage", c.Read("EncryptedPackage"));
        Assert.Equal(DecryptStatus.Damaged, OfficeCrypto.Decrypt(w.ToArray(), "p").Status);
    }

    /// <summary>A file as Office 2007 writes it.</summary>
    private static byte[] Standard(byte[] package, string password, int keyBits)
    {
        var salt = RandomNumberGenerator.GetBytes(16);
        var hash = SHA1.HashData([.. salt, .. Encoding.Unicode.GetBytes(password)]);
        for (var i = 0; i < 50_000; i++) hash = SHA1.HashData([.. BitConverter.GetBytes(i), .. hash]);
        hash = SHA1.HashData([.. hash, .. new byte[4]]);
        byte[] Half(byte fill)
        {
            var x = Enumerable.Repeat(fill, 64).ToArray();
            for (var i = 0; i < hash.Length; i++) x[i] ^= hash[i];
            return SHA1.HashData(x);
        }

        using var aes = Aes.Create();
        aes.Key = ((byte[])[.. Half(0x36), .. Half(0x5C)])[..(keyBits / 8)];
        var verifier = RandomNumberGenerator.GetBytes(16);
        var verifierHash = new byte[32];
        SHA1.HashData(verifier).CopyTo(verifierHash, 0);

        var info = new MemoryStream();
        var b = new BinaryWriter(info);
        var provider = Encoding.Unicode.GetBytes("Microsoft Enhanced RSA and AES Cryptographic Provider\0");
        b.Write((ushort)3);
        b.Write((ushort)2);
        b.Write(0x24);
        b.Write(32 + provider.Length);
        foreach (var v in new[] { 0x24, 0, keyBits == 128 ? 0x660E : keyBits == 192 ? 0x660F : 0x6610, 0x8004, keyBits, 0x18, 0, 0 }) b.Write(v);
        b.Write(provider);
        b.Write(16);
        b.Write(salt);
        b.Write(aes.EncryptEcb(verifier, PaddingMode.None));
        b.Write(20);
        b.Write(aes.EncryptEcb(verifierHash, PaddingMode.None));

        var padded = new byte[(package.Length + 15) / 16 * 16];
        package.CopyTo(padded, 0);
        var w = new CompoundWriter();
        w.Add("EncryptionInfo", info.ToArray());
        w.Add("EncryptedPackage", [.. BitConverter.GetBytes((long)package.Length), .. aes.EncryptEcb(padded, PaddingMode.None)]);
        return w.ToArray();
    }
}
