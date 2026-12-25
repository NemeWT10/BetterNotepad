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
}
