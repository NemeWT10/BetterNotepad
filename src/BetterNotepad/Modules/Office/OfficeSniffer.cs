using System.IO;
using System.IO.Compression;
using System.Text;

namespace BetterNotepad.Modules.Office;

/// <summary>What a file really is, whatever its name says. Only looks at bytes: no Office assembly is needed for it.</summary>
internal static class OfficeSniffer
{
    public static bool IsZip(ReadOnlySpan<byte> head) => head is [0x50, 0x4B, 3 or 5, 4 or 6, ..];

    /// <summary>D0 CF 11 E0: an old .doc / .xls / .ppt, or an encrypted docx / xlsx / pptx.</summary>
    public static bool IsCompound(ReadOnlySpan<byte> head) => head.StartsWith<byte>([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);

    /// <summary>A compound file with the stream names of an encrypted docx / xlsx / pptx (enough to tell the user why it does not open).</summary>
    public static bool LooksEncrypted(OfficeSource source) => source.ReadAll().AsSpan().IndexOf(Encoding.Unicode.GetBytes("EncryptedPackage")) >= 0;

    /// <summary>RTF or an OpenDocument file in one XML file, by its first bytes; null for anything else.</summary>
    public static OfficeFileType? TextFormat(OfficeSource source)
    {
        var head = Encoding.UTF8.GetString(source.Head(64 << 10)).AsSpan().TrimStart('\uFEFF').TrimStart();
        if (head.StartsWith(@"{\rt", StringComparison.Ordinal)) return OfficeFileType.Rtf;
        if (!head.StartsWith("<", StringComparison.Ordinal) || head.IndexOf(OpenDocumentNamespace, StringComparison.Ordinal) < 0) return null;
        const string attribute = "mimetype=";
        var at = head.IndexOf(attribute, StringComparison.Ordinal);
        if (at < 0 || at + attribute.Length + 1 >= head.Length) return null;
        var type = head[(at + attribute.Length + 1)..];
        var end = type.IndexOfAny('"', '\'');
        return end < 0 ? null : OpenDocument(type[..end].ToString()) switch
        {
            OfficeFileType.Odt or OfficeFileType.Ott => OfficeFileType.Fodt,
            OfficeFileType.Ods or OfficeFileType.Ots => OfficeFileType.Fods,
            OfficeFileType.Odp or OfficeFileType.Otp => OfficeFileType.Fodp,
            _ => null,
        };
    }

    /// <summary>A zip that begins as OpenDocument files do: with the uncompressed file "mimetype".</summary>
    public static OfficeFileType? OpenDocumentStart(ReadOnlySpan<byte> head)
    {
        const int name = 30, method = 8;
        if (head.Length < name + 8 || !IsZip(head) || head[method] != 0 || !head[name..].StartsWith("mimetype"u8)) return null;
        var from = name + 8 + (head[28] | head[29] << 8);
        if (from >= head.Length) return null;
        // (the size may be missing here, and the next entry follows at once)
        var type = Encoding.ASCII.GetString(head[from..]);
        var end = type.IndexOf("PK", StringComparison.Ordinal);
        return OpenDocument(end < 0 ? type : type[..end]);
    }

    /// <summary>An OpenDocument file put together in another order: by "mimetype", or what the manifest says about the whole.</summary>
    public static OfficeFileType? OpenDocumentPackage(OfficeSource source)
    {
        try
        {
            using Stream file = source.Bytes is { } b ? new MemoryStream(b, writable: false) : File.OpenRead(source.CopyPath!);
            using var zip = new ZipArchive(file);
            string? Read(string name)
            {
                if (zip.GetEntry(name) is not { Length: < 1 << 20 } entry) return null;
                using var text = new StreamReader(entry.Open());
                return text.ReadToEnd();
            }
            if (Read("mimetype") is { } named && OpenDocument(named) is { } type) return type;
            if (Read("META-INF/manifest.xml") is not { } manifest) return null;
            const string mark = "application/vnd.oasis.opendocument.";
            var at = manifest.IndexOf(mark, StringComparison.Ordinal);
            var end = at < 0 ? -1 : manifest.IndexOfAny(['"', '\''], at);
            return end < 0 ? null : OpenDocument(manifest[at..end]);
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException)
        {
            return null;
        }
    }

    private const string OpenDocumentNamespace = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";

    /// <summary>The format an OpenDocument file names itself with ("application/vnd.oasis.opendocument.text").</summary>
    public static OfficeFileType? OpenDocument(string mimeType) => mimeType.Trim() switch
    {
        "application/vnd.oasis.opendocument.text" => OfficeFileType.Odt, "application/vnd.oasis.opendocument.text-template" => OfficeFileType.Ott,
        "application/vnd.oasis.opendocument.spreadsheet" => OfficeFileType.Ods, "application/vnd.oasis.opendocument.spreadsheet-template" => OfficeFileType.Ots,
        "application/vnd.oasis.opendocument.presentation" => OfficeFileType.Odp, "application/vnd.oasis.opendocument.presentation-template" => OfficeFileType.Otp,
        _ => null,
    };
}
