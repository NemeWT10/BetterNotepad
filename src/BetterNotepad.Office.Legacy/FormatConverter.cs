using BetterNotepad.Office.Formats;

namespace BetterNotepad.Office.Legacy;

/// <summary>
/// Reads and writes every format that is not Office Open XML in a short-lived process of its own (<see cref="WorkerProcess"/>), so that a
/// broken file can neither freeze nor end the program, and what a conversion loads and allocates is gone with it.
/// </summary>
public static class FormatConverter
{
    /// <summary>Larger files are refused.</summary>
    public const long MaxLength = 256L << 20;

    /// <summary>How long one conversion may take.</summary>
    public static TimeSpan TimeLimit { get; set; } = TimeSpan.FromSeconds(60);

    /// <summary>The program that answers <see cref="FormatWorker.Flag"/>: this one, unless a test says otherwise.</summary>
    public static string? WorkerProgram { get; set; } = Environment.ProcessPath;

    /// <summary>A file → the docx / xlsx / pptx a tab works on.</summary>
    /// <exception cref="ForeignException">The file is unsupported, protected or damaged.</exception>
    public static Task<ForeignResult> ReadAsync(ForeignFormat format, byte[] file, ForeignOptions options, CancellationToken cancel = default) => Run(write: false, format, file, options, cancel);

    /// <summary>A docx / xlsx / pptx → a file of the format. Nothing is saved: the losses are asked about first.</summary>
    /// <exception cref="ForeignException">It cannot be written.</exception>
    public static Task<ForeignResult> WriteAsync(ForeignFormat format, byte[] package, ForeignOptions options, CancellationToken cancel = default) => Run(write: true, format, package, options, cancel);

    private static Task<ForeignResult> Run(bool write, ForeignFormat format, byte[] file, ForeignOptions options, CancellationToken cancel)
    {
        ArgumentNullException.ThrowIfNull(file);
        if (file.Length > MaxLength) throw TooLarge();
        return WorkerProcess.Convert(WorkerProgram ?? throw new ForeignException(ForeignProblem.Failed, "The converter could not be started."),
            new WorkerRequest(write, format, file, options), TimeLimit, cancel);
    }

    /// <summary>
    /// Running out of memory says that there is too much in it. A small file that asks for gigabytes is damaged; what is written comes from
    /// a document that is open and cannot be.
    /// </summary>
    internal static bool IsLarge(WorkerRequest r) => r.Write || r.File.Length >= 1 << 20;

    internal static ForeignException TooLarge(Exception? inner = null) => new(ForeignProblem.TooLarge, "There is too much in it to convert it here.", inner);

    /// <summary>The conversion itself, in this process and on this thread. It may hang or exhaust the stack: only the worker and tests call it.</summary>
    internal static ForeignResult ConvertHere(WorkerRequest r)
    {
        try
        {
            var converter = ForeignConverters.For(r.Format);
            return r.Write ? converter.Write(r.Format, r.File, r.Options) : converter.Read(r.Format, r.File, r.Options);
        }
        catch (OutOfMemoryException e) when (IsLarge(r))
        {
            throw TooLarge(e);
        }
        catch (Exception e) when (e is not ForeignException)
        {
            // the parsers answer damaged input with every kind of exception, running out of memory included
            throw r.Write ? new ForeignException(ForeignProblem.Failed, "The document could not be written: " + e.Message, e)
                : new ForeignException(ForeignProblem.Damaged, "The file is damaged and cannot be converted.", e);
        }
    }

    /// <summary>The formats this library brings itself.</summary>
    internal static void RegisterOwn()
    {
        ForeignConverters.Register(static () => new LegacyConverter(), ForeignFormat.Word, ForeignFormat.Excel, ForeignFormat.PowerPoint);
        ForeignConverters.Register(static () => new Rtf.RtfConverter(), ForeignFormat.Rtf);
        ForeignConverters.Register(static () => new ExcelBinary.XlsbConverter(), ForeignFormat.Xlsb);
    }
}
