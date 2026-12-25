using System.IO;
using BetterNotepad.Documents;

namespace BetterNotepad.Modules.Office;

/// <summary>What is done with an address that stands in a file.</summary>
public enum LinkAnswer
{
    /// <summary>A web or mail address: for the system.</summary>
    Web,
    /// <summary>A document this app shows: into a tab.</summary>
    Tab,
    /// <summary>A document on another computer: only after the user agreed, asking for it already tells that computer who asks.</summary>
    Network,
    /// <summary>A program, a script, something unknown: nothing happens but a word about it.</summary>
    Refused,
}

/// <summary>
/// Links come from files other people made and are not trusted: what may be opened is listed, everything else is refused. Only looks at
/// the text of an address, never at a disk or network. No UI (linked into the unit tests).
/// </summary>
public static class LinkRules
{
    /// <param name="folder">Where the document is saved: a link may name a file beside it.</param>
    /// <returns>The address for the system, or the full path.</returns>
    public static (LinkAnswer Answer, string Target) Judge(string? address, string? folder)
    {
        address = address?.Trim() ?? "";
        if (address.Length == 0 || address.Any(char.IsControl)) return (LinkAnswer.Refused, address);
        var absolute = Uri.TryCreate(address, UriKind.Absolute, out var uri) ? uri : null;
        if (absolute is { Scheme: "http" or "https" or "mailto" }) return (LinkAnswer.Web, absolute.AbsoluteUri);

        string path;
        if (absolute is { IsFile: true }) path = absolute.LocalPath;
        else if (absolute is not null && !(address.Length > 1 && address[1] == ':')) return (LinkAnswer.Refused, address); // javascript:, ms-…:, any other program's own
        else
        {
            var end = address.IndexOf('#'); // a place inside the document
            path = end > 0 ? address[..end] : address;
            // relative addresses are written like those of the web; a drive letter means a path as it is
            if (!Path.IsPathFullyQualified(path)) path = Uri.UnescapeDataString(path);
        }
        path = path.Replace('/', '\\');
        // \\?\ and \\.\ go past every check Windows makes
        if (path.StartsWith(@"\\?", StringComparison.Ordinal) || path.StartsWith(@"\\.", StringComparison.Ordinal) || path.IndexOfAny(Path.GetInvalidPathChars()) >= 0) return (LinkAnswer.Refused, address);
        var network = path.StartsWith(@"\\", StringComparison.Ordinal);
        if (!network && !Path.IsPathFullyQualified(path))
        {
            if (folder is null || path.StartsWith('\\') || path.Contains(':')) return (LinkAnswer.Refused, address);
            path = Path.Combine(folder, path);
        }
        // a second colon names a hidden stream of a file
        if (path.IndexOf(':', network ? 0 : 2) >= 0) return (LinkAnswer.Refused, address);
        path = Path.GetFullPath(path);
        network = path.StartsWith(@"\\", StringComparison.Ordinal); // the document itself may be on another computer
        // "report.docx.exe", "report.docx " and "report.docx." are judged by what Windows makes of them
        if (path.EndsWith('.') || path.EndsWith(' ') || !IsDocument(path)) return (LinkAnswer.Refused, path);
        return (network ? LinkAnswer.Network : LinkAnswer.Tab, path);
    }

    private static bool IsDocument(string path) =>
        FileTypes.KindFor(path) is DocumentKind.Word or DocumentKind.Sheet or DocumentKind.Slides or DocumentKind.Pdf or DocumentKind.Image or DocumentKind.Markdown or DocumentKind.Csv
        || Path.GetExtension(path).ToLowerInvariant() is ".txt" or ".log";
}
