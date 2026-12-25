namespace BetterNotepad.Modules.Office;

/// <summary>
/// The app started as a worker (<c>--convert-office …</c>): it converts one old .doc / .xls / .ppt file and exits, so a file that upsets
/// the parser cannot take the app with it. Program.Main comes here before any window, setting or module is loaded; nothing in
/// this class may touch them.
/// </summary>
internal static class OfficeWorker
{
    public const string Flag = "--convert-office";

    /// <summary>Reads the file from stdin, answers on stdout, writes nothing to disk. Returns the process exit code.</summary>
    public static int Run(string[] args) => BetterNotepad.Office.Legacy.LegacyWorker.Run(args);
}
