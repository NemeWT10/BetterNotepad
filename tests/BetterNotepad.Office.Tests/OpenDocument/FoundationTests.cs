using System.Security.Cryptography;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>The package, its protection, mixed text, units and format codes: what texts, spreadsheets and presentations share.</summary>
public class FoundationTests
{
    private const string Body = "<office:body><office:text><text:p>Zażółć <text:span>gęślą</text:span> jaźń</text:p></office:text></office:body>";

    private static OdfPackageWriter Small()
    {
        var w = new OdfPackageWriter(OdfKind.Text, template: false);
        w.AddXml("content", Body);
        w.AddXml("styles", "<office:styles/>");
        return w;
    }

    [Fact]
    public void The_media_type_is_the_first_part_and_not_compressed()
    {
        var file = Small().ToBytes();
        Assert.Equal("mimetypeapplication/vnd.oasis.opendocument.text", Encoding.ASCII.GetString(file, 30, 47));
        Assert.Equal(0, file[8] | file[28]); // stored, no extra field
        Assert.Equal(OdfKind.Text, OdfPackage.Detect(file));
        Assert.Equal(OdfKind.Text, OdfPackage.Detect(Small().ToFlat()));
        Assert.Null(OdfPackage.Detect("<html/>"u8.ToArray()));
        Assert.Null(OdfPackage.Detect([]));
    }

    [Fact]
    public void Text_between_elements_keeps_its_place()
    {
        foreach (var file in new[] { Small().ToBytes(), Small().ToFlat() })
        {
            var d = OdfPackage.Open(file).Document;
            var p = d.Body!.Children[0];
            Assert.Equal(["Zażółć ", "<text:span>", " jaźń"], d.Content.Nodes(p).Select(n => n.Text ?? $"<{n.Element!.Name}>"));
            Assert.Equal("Zażółć gęślą jaźń", d.Content.PlainText(p));
        }
    }

    [Fact]
    public void Comments_and_character_data_between_elements()
    {
        var x = OdfXml.Parse("<a>1<!-- <b> -->2<![CDATA[<3>]]><c/>4<?x y?>5</a>");
        Assert.Equal(["12<3>", null, "45"], x.Nodes(x.Root).Select(n => n.Text));
    }

    [Theory]
    [InlineData("a b", "a b")]
    [InlineData(" a", "<text:s/>a")]
    [InlineData("a   b", "a <text:s text:c=\"2\"/>b")]
    [InlineData("a\tb\nc", "a<text:tab/>b<text:line-break/>c")]
    [InlineData("a\t b", "a<text:tab/> b")]
    [InlineData("<&>", "&lt;&amp;&gt;")]
    public void Blanks_are_written_so_that_they_stay(string text, string xml)
    {
        var sb = new StringBuilder();
        var blank = true;
        OdfXml.AppendText(sb, text, ref blank);
        Assert.Equal(xml, sb.ToString());
        var read = OdfXml.Parse($"<text:p{OdfXml.AllNamespaces}>{xml}</text:p>");
        Assert.Equal(text, read.PlainText(read.Root));
    }

    [Fact]
    public void A_document_type_is_passed_over_and_one_with_contents_refused()
    {
        Assert.Equal("a", OdfXml.Parse("<?xml version=\"1.0\"?>\n<!DOCTYPE a PUBLIC \"-//X\" \"http://example.com/x.dtd\"><a/>"u8.ToArray()).Root.Name);
        Assert.Throws<InvalidDataException>(() => OdfXml.Parse("<!DOCTYPE a [<!ENTITY x SYSTEM \"file:///c:/x\">]><a>&x;</a>"u8.ToArray()));
    }

    // ───────────── protection ─────────────

    [Fact]
    public void Protected_parts_open_with_the_password_only()
    {
        var file = Small().ToBytes("zażółć 1");
        Assert.DoesNotContain("text:span", Encoding.UTF8.GetString(file));
        Assert.Equal(ForeignProblem.Encrypted, Assert.Throws<ForeignException>(() => OdfPackage.Open(file)).Problem);
        Assert.Equal(ForeignProblem.WrongPassword, Assert.Throws<ForeignException>(() => OdfPackage.Open(file, "nope")).Problem);
        var d = OdfPackage.Open(file, "zażółć 1").Document;
        Assert.Equal("Zażółć gęślą jaźń", d.Content.PlainText(d.Body!));
    }

    /// <summary>The example of RFC 9106, section 5.3.</summary>
    [Fact]
    public void Argon2id_gives_the_published_result()
    {
        var tag = Argon2.Id(Of(32, 1), Of(16, 2), Of(8, 3), Of(12, 4), 3, 32, 4, 32);
        Assert.Equal("0D640DF58D78766C08C037A34A8B53C9D01EF0452D75B65EB52520E96B01E659", Convert.ToHexString(tag));
        static byte[] Of(int n, byte b) => Enumerable.Repeat(b, n).ToArray();
    }

    /// <summary>The example of RFC 7693, appendix A.</summary>
    [Fact]
    public void Blake2b_gives_the_published_result()
    {
        var h = new Blake2b(64);
        h.Add("abc"u8);
        Assert.StartsWith("BA80A53F981C4D0D6A2797B69F12F6E94C212F14685AC4B74B12BB6FDBFFA2D1", Convert.ToHexString(h.Finish()));
    }

    /// <summary>Two of the known pairs of the cipher's author.</summary>
    [Theory]
    [InlineData("0000000000000000", "0000000000000000", "4EF997456198DD78")]
    [InlineData("0123456789ABCDEF", "1111111111111111", "61F9C3802281B096")]
    public void Blowfish_gives_the_published_result(string key, string plain, string cipher)
    {
        uint left = Convert.ToUInt32(plain[..8], 16), right = Convert.ToUInt32(plain[8..], 16);
        new Blowfish(Convert.FromHexString(key)).Encrypt(ref left, ref right);
        Assert.Equal(cipher, $"{left:X8}{right:X8}");
    }

    /// <summary>The form LibreOffice writes since 24.2: the whole package encrypted inside of another one, key by Argon2id, AES with GCM.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void A_package_encrypted_as_a_whole_opens(bool vectorInFront)
    {
        var inner = Small().ToBytes();
        byte[] salt = RandomNumberGenerator.GetBytes(16), vector = RandomNumberGenerator.GetBytes(12);
        var key = Argon2.Id(SHA256.HashData("test"u8), salt, [], [], 3, 1024, 4, 32);
        var packed = new MemoryStream();
        using (var z = new System.IO.Compression.DeflateStream(packed, System.IO.Compression.CompressionLevel.Optimal, true)) z.Write(inner);
        byte[] data = new byte[packed.Length], tag = new byte[16];
        using (var aes = new AesGcm(key, 16)) aes.Encrypt(vector, packed.ToArray(), data, tag);
        var to = new MemoryStream();
        var zip = new ZipOutput(to);
        zip.Add("mimetype", "application/vnd.oasis.opendocument.text"u8, compress: false);
        zip.Add("encrypted-package", (byte[])[.. vectorInFront ? vector : [], .. data, .. tag], compress: false);
        zip.Add("META-INF/manifest.xml", Encoding.UTF8.GetBytes($"""
            <manifest:manifest{OdfXml.Declare("manifest", "loext")} manifest:version="1.4"><manifest:file-entry manifest:full-path="encrypted-package" manifest:size="{inner.Length}" manifest:media-type="application/vnd.oasis.opendocument.text">
            <manifest:encryption-data><manifest:algorithm manifest:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" manifest:initialisation-vector="{Convert.ToBase64String(vector)}"/>
            <manifest:key-derivation manifest:key-derivation-name="urn:org:documentfoundation:names:experimental:office:manifest:argon2id" manifest:key-size="32" loext:argon2-iterations="3" loext:argon2-memory="1024" loext:argon2-lanes="4" manifest:salt="{Convert.ToBase64String(salt)}"/>
            <manifest:start-key-generation manifest:start-key-generation-name="http://www.w3.org/2001/04/xmlenc#sha256" manifest:key-size="32"/></manifest:encryption-data></manifest:file-entry></manifest:manifest>
            """));
        zip.Finish();
        Assert.Equal(ForeignProblem.WrongPassword, Assert.Throws<ForeignException>(() => OdfPackage.Open(to.ToArray(), "no")).Problem);
        Assert.Equal(OdfKind.Text, OdfPackage.Open(to.ToArray(), "test").Kind);
    }

    /// <summary>The form of OpenOffice up to 3.3: Blowfish in feedback mode, SHA-1.</summary>
    [Fact]
    public void Old_protection_opens()
    {
        byte[] salt = RandomNumberGenerator.GetBytes(16), vector = RandomNumberGenerator.GetBytes(8);
        var content = Encoding.UTF8.GetBytes($"<office:document-content{OdfXml.AllNamespaces}>{Body}</office:document-content>");
        var packed = new MemoryStream();
        using (var z = new System.IO.Compression.DeflateStream(packed, System.IO.Compression.CompressionLevel.Optimal, true)) z.Write(content);
        var plain = packed.ToArray();
        var cipher = new Blowfish(Rfc2898DeriveBytes.Pbkdf2(SHA1.HashData("test"u8), salt, 1024, HashAlgorithmName.SHA1, 16));
        var data = new byte[plain.Length];
        var last = vector;
        for (var at = 0; at < plain.Length; at += 8)
        {
            uint l = System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(last), r = System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(last.AsSpan(4));
            cipher.Encrypt(ref l, ref r);
            byte[] stream = [(byte)(l >> 24), (byte)(l >> 16), (byte)(l >> 8), (byte)l, (byte)(r >> 24), (byte)(r >> 16), (byte)(r >> 8), (byte)r];
            for (var i = 0; i < 8 && at + i < plain.Length; i++) data[at + i] = (byte)(plain[at + i] ^ stream[i]);
            last = data.AsSpan(at, Math.Min(8, data.Length - at)).ToArray();
        }
        var to = new MemoryStream();
        var zip = new ZipOutput(to);
        zip.Add("mimetype", "application/vnd.oasis.opendocument.text"u8, compress: false);
        zip.Add("content.xml", data, compress: false);
        zip.Add("META-INF/manifest.xml", Encoding.UTF8.GetBytes($"""
            <!DOCTYPE manifest:manifest PUBLIC "-//OpenOffice.org//DTD Manifest 1.0//EN" "Manifest.dtd">
            <manifest:manifest{OdfXml.Declare("manifest")}><manifest:file-entry manifest:media-type="text/xml" manifest:full-path="content.xml" manifest:size="{content.Length}"><manifest:encryption-data manifest:checksum-type="SHA1/1K" manifest:checksum="{Convert.ToBase64String(SHA1.HashData(plain.AsSpan(0, Math.Min(1024, plain.Length))))}">
            <manifest:algorithm manifest:algorithm-name="Blowfish CFB" manifest:initialisation-vector="{Convert.ToBase64String(vector)}"/><manifest:key-derivation manifest:key-derivation-name="PBKDF2" manifest:iteration-count="1024" manifest:salt="{Convert.ToBase64String(salt)}"/></manifest:encryption-data></manifest:file-entry></manifest:manifest>
            """));
        zip.Finish();
        Assert.Equal(ForeignProblem.WrongPassword, Assert.Throws<ForeignException>(() => OdfPackage.Open(to.ToArray(), "no")).Problem);
        var d = OdfPackage.Open(to.ToArray(), "test").Document;
        Assert.Equal("Zażółć gęślą jaźń", d.Content.PlainText(d.Body!));
    }

    // ───────────── units and codes ─────────────

    [Theory]
    [InlineData("2.54cm", 72)]
    [InlineData("25.4mm", 72)]
    [InlineData("1in", 72)]
    [InlineData("-3pt", -3)]
    [InlineData("0", 0)]
    public void Lengths(string s, double points) => Assert.Equal(points, OdfUnits.Points(s)!.Value, 6);

    [Theory]
    [InlineData("50%")]
    [InlineData("12")]
    [InlineData("cm")]
    [InlineData("1e999cm")]
    [InlineData("")]
    [InlineData(null)]
    public void Not_lengths(string? s) => Assert.Null(OdfUnits.Points(s));

    [Theory]
    [InlineData("Heading 1", "Heading_20_1")]
    [InlineData("Tytuł", "Tytuł")]
    [InlineData("1st (x)", "_31_st_20__28_x_29_")]
    public void Style_names(string shown, string stored)
    {
        Assert.Equal(stored, OdfStyle.Encode(shown));
        Assert.Equal(shown, OdfStyle.Decode(stored));
    }

    [Theory]
    [InlineData("General")]
    [InlineData("0")]
    [InlineData("0.00")]
    [InlineData("#,##0.00")]
    [InlineData("0.0##")]
    [InlineData("#,##0,")]
    [InlineData("0%")]
    [InlineData("0.00%")]
    [InlineData("0.00E+00")]
    [InlineData("# ?/?")]
    [InlineData("# ?/8")]
    [InlineData("yyyy-mm-dd")]
    [InlineData("d mmmm yyyy")]
    [InlineData("dddd, d.mm.yy")]
    [InlineData("hh:mm:ss")]
    [InlineData("h:mm AM/PM")]
    [InlineData("[h]:mm:ss")]
    [InlineData("mm:ss.00")]
    [InlineData("@")]
    [InlineData("#,##0.00 [$zł-415]")]
    [InlineData("#,##0.00 [$zł-415];[Red]-#,##0.00 [$zł-415]")]
    [InlineData("0.00;-0.00;\"zero\"")]
    [InlineData("[<100]0.0;[<1000]0;\"dużo\"")]
    [InlineData("0;-0;0;@")]
    [InlineData("000-000-000")]
    [InlineData("0\" szt\"")]
    public void Format_codes_come_back(string code)
    {
        var x = OdfXml.Parse($"<office:styles{OdfXml.AllNamespaces}>{OdfNumbers.ToXml(code, "N1")}</office:styles>");
        var main = x.Root.Children[^1];
        Assert.Equal("N1", main["style:name"]);
        Assert.Equal(code, OdfNumbers.ToCode(main, n => x.Root.Children.FirstOrDefault(c => c["style:name"] == n)));
    }
}
