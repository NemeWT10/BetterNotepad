using System.Buffers.Binary;

namespace BetterNotepad.Office.Protection;

/// <summary>What a file really is, whatever its name says.</summary>
public enum OfficeFileKind
{
    /// <summary>Neither a zip nor a compound file.</summary>
    Unknown,
    /// <summary>A zip: docx, xlsx — or any other zip.</summary>
    Zip,
    /// <summary>An old .doc (Word 6 or later).</summary>
    OldWord,
    /// <summary>An old .xls.</summary>
    OldExcel,
    /// <summary>An old .ppt / .pps.</summary>
    OldPowerPoint,
    /// <summary>A docx / xlsx / pptx protected with a password.</summary>
    Encrypted,
    /// <summary>Another compound file (a mail message, an installer…).</summary>
    OtherCompound,
    /// <summary>A compound file that cannot be read.</summary>
    Damaged,
}

/// <summary>Detection from the first bytes and, for compound files, from the streams inside.</summary>
public static class FileSniffer
{
    /// <summary>The whole file is needed: the directory of a compound file can be anywhere in it.</summary>
    public static OfficeFileKind Detect(ReadOnlyMemory<byte> file)
    {
        var head = file.Span;
        if (head.Length >= 4 && BinaryPrimitives.ReadUInt32LittleEndian(head) == 0x04034B50) return OfficeFileKind.Zip;
        if (!CompoundFile.IsCompound(head)) return OfficeFileKind.Unknown;
        try
        {
            var c = CompoundFile.Open(file);
            return c.Exists("EncryptionInfo") && c.Exists("EncryptedPackage") ? OfficeFileKind.Encrypted
                : c.Exists("WordDocument") ? OfficeFileKind.OldWord
                : c.Exists("Workbook") || c.Exists("Book") ? OfficeFileKind.OldExcel
                : c.Exists("PowerPoint Document") ? OfficeFileKind.OldPowerPoint
                : OfficeFileKind.OtherCompound;
        }
        catch (InvalidDataException)
        {
            return OfficeFileKind.Damaged;
        }
    }
}
