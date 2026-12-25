using System.Buffers.Binary;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Legacy.PowerPoint;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Legacy;

/// <summary>.doc, .xls and .ppt of Office 97–2003 and their templates, read only. Macros and other active content are left out.</summary>
internal sealed class LegacyConverter : IForeignConverter
{
    public ForeignResult Read(ForeignFormat format, byte[] file, ForeignOptions options) => new(ConvertHere(format, file, options.Password));

    public ForeignResult Write(ForeignFormat format, byte[] package, ForeignOptions options) => throw new ForeignException(ForeignProblem.Unsupported, "Old formats are not written.");

    /// <summary>On this thread; damaged files end in a <see cref="ForeignException"/> or do not end at all.</summary>
    internal static byte[] ConvertHere(ForeignFormat format, byte[] file, string? password = null)
    {
        try
        {
            var opened = Open(file);
            return format switch
            {
                ForeignFormat.Word => Word(opened, password),
                ForeignFormat.Excel => Sheet(opened, password),
                ForeignFormat.PowerPoint => Slides(opened, password),
                _ => throw new ForeignException(ForeignProblem.Unsupported, "Unknown kind of file."),
            };
        }
        catch (Exception e) when (e is not ForeignException)
        {
            throw new ForeignException(ForeignProblem.Damaged, "The file is damaged and cannot be converted.", e);
        }
    }

    // ───────────── Word ─────────────

    private static byte[] Word(CompoundFile opened, string? password)
    {
        CheckWord(opened);
        var file = new OldFile(opened);
        if (BinaryCrypto.IsWordProtected(file.Streams["WordDocument"])) Expect(BinaryCrypto.DecryptWord(file.Streams, password));
        return DocConverter.Convert(file.Streams, package => OldProperties.Copy(file.Streams, package));
    }

    /// <summary>The start of the file information block tells the version.</summary>
    private static void CheckWord(CompoundFile file)
    {
        if (!file.Exists("WordDocument")) throw new ForeignException(ForeignProblem.Unsupported, "This is not a Word document.");
        var head = file.Read("WordDocument");
        if (head.Length < 68) throw new ForeignException(ForeignProblem.Damaged, "The document is cut short.");
        var version = BinaryPrimitives.ReadUInt16LittleEndian(head.AsSpan(2));
        if (BinaryPrimitives.ReadUInt16LittleEndian(head) != 0xA5EC || version < 0x00C0)
            throw new ForeignException(ForeignProblem.Unsupported, "Documents from before Word 97 are not supported.");
    }

    // ───────────── Excel ─────────────

    private static byte[] Sheet(CompoundFile opened, string? password)
    {
        CheckSheet(opened);
        var file = new OldFile(opened);
        var workbook = file.Streams["Workbook"];
        Expect(BinaryCrypto.DecryptExcel(ref workbook, password));
        return XlsConverter.Convert(workbook, package => OldProperties.Copy(file.Streams, package));
    }

    /// <summary>The first record of the workbook's own part tells the version.</summary>
    private static void CheckSheet(CompoundFile file)
    {
        if (!file.Exists("Workbook"))
            throw new ForeignException(ForeignProblem.Unsupported, file.Exists("Book") ? "Workbooks from before Excel 97 are not supported." : "This is not an Excel workbook.");
        var data = file.Read("Workbook").AsSpan();
        if (data.Length < 8 || BinaryPrimitives.ReadUInt16LittleEndian(data) != 0x0809) throw new ForeignException(ForeignProblem.Damaged, "The workbook does not start as one.");
        if (BinaryPrimitives.ReadUInt16LittleEndian(data[4..]) != 0x0600) throw new ForeignException(ForeignProblem.Unsupported, "Workbooks from before Excel 97 are not supported.");
    }

    // ───────────── PowerPoint ─────────────

    private static byte[] Slides(CompoundFile opened, string? password)
    {
        if (!opened.Exists("PowerPoint Document"))
            throw new ForeignException(ForeignProblem.Unsupported, opened.Exists("PP40") || opened.Exists("PP97_DUALSTORAGE/PowerPoint Document") ? "Presentations from before PowerPoint 97 are not supported." : "This is not a PowerPoint presentation.");
        var file = new OldFile(opened);
        var presentation = PptFile.Open(file.Streams, password, out var status);
        Expect(status);
        return PptDeck.Convert(presentation!, package => OldProperties.Copy(file.Streams, package));
    }

    // ───────────── all ─────────────

    private static CompoundFile Open(byte[] file)
    {
        if (!CompoundFile.IsCompound(file)) throw NotOld();
        try
        {
            return CompoundFile.Open(file);
        }
        catch (InvalidDataException e)
        {
            throw new ForeignException(ForeignProblem.Damaged, "The file is damaged.", e);
        }
    }

    private static ForeignException NotOld() => new(ForeignProblem.Unsupported, "This is not an old Office file.");

    private static void Expect(DecryptStatus status)
    {
        if (status == DecryptStatus.Ok) return;
        throw status switch
        {
            DecryptStatus.PasswordRequired => new ForeignException(ForeignProblem.Encrypted, "The file is protected with a password."),
            DecryptStatus.WrongPassword => new ForeignException(ForeignProblem.WrongPassword, "The password is wrong."),
            DecryptStatus.Unsupported => new ForeignException(ForeignProblem.Unsupported, "The file is protected in a way that is not supported."),
            _ => new ForeignException(ForeignProblem.Damaged, "The protection of the file is damaged."),
        };
    }
}
