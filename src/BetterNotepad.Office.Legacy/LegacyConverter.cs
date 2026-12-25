using System.Buffers.Binary;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Legacy.PowerPoint;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Legacy;

/// <summary>Why an old file was not converted.</summary>
public enum LegacyProblem
{
    /// <summary>Not a .doc / .xls / .ppt, one from before Office 97, or protected in a way that is not opened.</summary>
    Unsupported,
    /// <summary>The file needs a password and none was given.</summary>
    Encrypted,
    Damaged,
    WrongPassword,
    /// <summary>The converter itself could not run (not the file's fault).</summary>
    Failed,
}

/// <summary>An old file that cannot be converted; <see cref="Problem"/> says which text to show.</summary>
public sealed class LegacyException(LegacyProblem problem, string message, Exception? inner = null) : Exception(message, inner)
{
    public LegacyProblem Problem { get; } = problem;
}

/// <summary>What an old file holds.</summary>
public enum LegacyKind : byte
{
    Word,
    Excel,
    PowerPoint,
}

/// <summary>
/// Turns a .doc into docx, an .xls into xlsx and a .ppt into pptx, in a short-lived process of its own (<see cref="WorkerProcess"/>), so that a
/// broken file can neither freeze nor end the program. Macros and other active content are left out.
/// </summary>
public static class LegacyConverter
{
    /// <summary>Larger files are refused.</summary>
    public const long MaxLength = 256L << 20;

    /// <summary>How long one conversion may take.</summary>
    public static TimeSpan TimeLimit { get; set; } = TimeSpan.FromSeconds(60);

    /// <summary>The program that answers <see cref="LegacyWorker.Flag"/>: this one, unless a test says otherwise.</summary>
    public static string? WorkerProgram { get; set; } = Environment.ProcessPath;

    /// <param name="password">For a protected file. With null the password Excel uses for files that ask for none is tried.</param>
    /// <exception cref="LegacyException">The file is unsupported, protected or damaged.</exception>
    public static Task<byte[]> ToDocxAsync(Stream doc, string? password = null, CancellationToken cancel = default) => Convert(LegacyKind.Word, doc, password, cancel);

    /// <inheritdoc cref="ToDocxAsync(Stream, string?, CancellationToken)"/>
    public static Task<byte[]> ToXlsxAsync(Stream xls, string? password = null, CancellationToken cancel = default) => Convert(LegacyKind.Excel, xls, password, cancel);

    /// <inheritdoc cref="ToDocxAsync(Stream, string?, CancellationToken)"/>
    public static Task<byte[]> ToDocxAsync(Stream doc, CancellationToken cancel) => ToDocxAsync(doc, null, cancel);

    /// <inheritdoc cref="ToDocxAsync(Stream, string?, CancellationToken)"/>
    public static Task<byte[]> ToXlsxAsync(Stream xls, CancellationToken cancel) => ToXlsxAsync(xls, null, cancel);

    /// <inheritdoc cref="ToDocxAsync(Stream, string?, CancellationToken)"/>
    public static Task<byte[]> ToPptxAsync(Stream ppt, string? password = null, CancellationToken cancel = default) => Convert(LegacyKind.PowerPoint, ppt, password, cancel);

    private static async Task<byte[]> Convert(LegacyKind kind, Stream input, string? password, CancellationToken cancel)
    {
        ArgumentNullException.ThrowIfNull(input);
        var file = await ReadAll(input, cancel).ConfigureAwait(false);
        if (!CompoundFile.IsCompound(file)) throw NotOld();
        return await WorkerProcess.Convert(WorkerProgram ?? throw new LegacyException(LegacyProblem.Failed, "The converter could not be started."),
            kind, file, password, TimeLimit, cancel).ConfigureAwait(false);
    }

    private static async Task<byte[]> ReadAll(Stream input, CancellationToken cancel)
    {
        var all = new MemoryStream();
        var buffer = new byte[81920];
        int n;
        while ((n = await input.ReadAsync(buffer, cancel).ConfigureAwait(false)) > 0)
        {
            if (all.Length + n > MaxLength) throw new LegacyException(LegacyProblem.Unsupported, "The file is too large to convert.");
            all.Write(buffer, 0, n);
        }
        return all.ToArray();
    }

    /// <summary>The conversion itself, in this process and on this thread. It may hang or exhaust the stack: only the worker and tests call it.</summary>
    internal static byte[] ConvertHere(LegacyKind kind, byte[] file, string? password = null)
    {
        try
        {
            var opened = Open(file);
            return kind switch
            {
                LegacyKind.Word => Word(opened, password),
                LegacyKind.Excel => Sheet(opened, password),
                LegacyKind.PowerPoint => Slides(opened, password),
                _ => throw new LegacyException(LegacyProblem.Unsupported, "Unknown kind of file."),
            };
        }
        catch (Exception e) when (e is not LegacyException)
        {
            // the parser answers damaged input with every kind of exception, running out of memory included
            throw new LegacyException(LegacyProblem.Damaged, "The file is damaged and cannot be converted.", e);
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
        if (!file.Exists("WordDocument")) throw new LegacyException(LegacyProblem.Unsupported, "This is not a Word document.");
        var head = file.Read("WordDocument");
        if (head.Length < 68) throw new LegacyException(LegacyProblem.Damaged, "The document is cut short.");
        var version = BinaryPrimitives.ReadUInt16LittleEndian(head.AsSpan(2));
        if (BinaryPrimitives.ReadUInt16LittleEndian(head) != 0xA5EC || version < 0x00C0)
            throw new LegacyException(LegacyProblem.Unsupported, "Documents from before Word 97 are not supported.");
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
            throw new LegacyException(LegacyProblem.Unsupported, file.Exists("Book") ? "Workbooks from before Excel 97 are not supported." : "This is not an Excel workbook.");
        var data = file.Read("Workbook").AsSpan();
        if (data.Length < 8 || BinaryPrimitives.ReadUInt16LittleEndian(data) != 0x0809) throw new LegacyException(LegacyProblem.Damaged, "The workbook does not start as one.");
        if (BinaryPrimitives.ReadUInt16LittleEndian(data[4..]) != 0x0600) throw new LegacyException(LegacyProblem.Unsupported, "Workbooks from before Excel 97 are not supported.");
    }

    // ───────────── PowerPoint ─────────────

    private static byte[] Slides(CompoundFile opened, string? password)
    {
        if (!opened.Exists("PowerPoint Document"))
            throw new LegacyException(LegacyProblem.Unsupported, opened.Exists("PP40") || opened.Exists("PP97_DUALSTORAGE/PowerPoint Document") ? "Presentations from before PowerPoint 97 are not supported." : "This is not a PowerPoint presentation.");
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
            throw new LegacyException(LegacyProblem.Damaged, "The file is damaged.", e);
        }
    }

    private static LegacyException NotOld() => new(LegacyProblem.Unsupported, "This is not an old Office file.");

    private static void Expect(DecryptStatus status)
    {
        if (status == DecryptStatus.Ok) return;
        throw status switch
        {
            DecryptStatus.PasswordRequired => new LegacyException(LegacyProblem.Encrypted, "The file is protected with a password."),
            DecryptStatus.WrongPassword => new LegacyException(LegacyProblem.WrongPassword, "The password is wrong."),
            DecryptStatus.Unsupported => new LegacyException(LegacyProblem.Unsupported, "The file is protected in a way that is not supported."),
            _ => new LegacyException(LegacyProblem.Damaged, "The protection of the file is damaged."),
        };
    }
}
