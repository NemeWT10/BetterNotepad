using BetterNotepad.Office.Formats;
using BetterNotepad.OpenDocument;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// The app started as a worker (<c>--convert-office …</c>): it converts one file of a format that is not Office Open XML, or writes one, and exits, so a file that upsets
/// the parser cannot take the app with it. Program.Main comes here before any window, setting or module is loaded; nothing in
/// this class may touch them.
/// </summary>
internal static class OfficeWorker
{
    public const string Flag = "--convert-office";

    /// <summary>Reads the file from stdin, answers on stdout, writes nothing to disk. Returns the process exit code.</summary>
    public static int Run(string[] args) => BetterNotepad.Office.Legacy.FormatWorker.Run(args, Register);

    /// <summary>Converters of libraries of their own; each is loaded only when its format is asked for.</summary>
    private static void Register()
    {
        ForeignPictures.Paint = OfficePictures.Paint;
        ForeignConverters.Register(() => new OpenDocumentConverter(), ForeignFormat.Odt, ForeignFormat.Ott, ForeignFormat.Fodt, ForeignFormat.Ods, ForeignFormat.Ots, ForeignFormat.Fods, ForeignFormat.Odp, ForeignFormat.Otp, ForeignFormat.Fodp);
    }
}
