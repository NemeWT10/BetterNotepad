using System.Globalization;
using System.IO;
using System.Text;
using BetterNotepad.Core;

namespace BetterNotepad.Modules.Sys;

/// <summary>
/// The few facts the light tray mode (<see cref="TrayStub"/>) needs, kept in a small text file next to the session so it
/// can start without reading the settings (and the libraries that takes): is the tray on, how many windows the session
/// holds, the global hotkeys as Windows key codes, the icon's tooltip, the update mode and the time of the last check.
/// The full program rewrites it whenever one of these changes (<see cref="SystemModule.SyncTrayState"/>); the stub only
/// moves the last-check time forward. A missing or unreadable file simply means: start the full program.
/// </summary>
internal sealed class TrayState
{
    private const string Header = "BetterNotepad tray state 1";

    public bool TrayEnabled;

    /// <summary>Windows in the saved session; more than one means some must be shown at startup.</summary>
    public int Windows = 1;

    public uint SummonModifiers, SummonKey, GhostModifiers, GhostKey;

    /// <summary>The summon chord as shown to the user ("Win+Shift+N"), for the tooltip.</summary>
    public string SummonText = "";

    public string UpdateMode = "ask";

    public DateTime? LastCheckUtc;

    public static string FilePath => Path.Combine(AppEnv.LocalDir, "tray.state");

    public string Format()
    {
        var sb = new StringBuilder();
        sb.Append(Header).Append('\n');
        sb.Append("tray=").Append(TrayEnabled ? '1' : '0').Append('\n');
        sb.Append("windows=").Append(Windows.ToString(CultureInfo.InvariantCulture)).Append('\n');
        sb.Append("summon=").Append(SummonModifiers.ToString(CultureInfo.InvariantCulture)).Append(' ').Append(SummonKey.ToString(CultureInfo.InvariantCulture)).Append('\n');
        sb.Append("ghost=").Append(GhostModifiers.ToString(CultureInfo.InvariantCulture)).Append(' ').Append(GhostKey.ToString(CultureInfo.InvariantCulture)).Append('\n');
        sb.Append("summonText=").Append(SummonText.Replace('\n', ' ')).Append('\n');
        sb.Append("update=").Append(UpdateMode).Append('\n');
        sb.Append("lastCheck=").Append((LastCheckUtc?.Ticks ?? 0).ToString(CultureInfo.InvariantCulture)).Append('\n');
        return sb.ToString();
    }

    /// <summary>Null for anything that is not a complete state of this format.</summary>
    public static TrayState? Parse(string? text)
    {
        if (string.IsNullOrEmpty(text)) return null;
        var lines = text.Split('\n');
        if (lines[0].TrimEnd('\r') != Header) return null;
        var s = new TrayState();
        var seen = 0;
        for (var i = 1; i < lines.Length; i++)
        {
            var line = lines[i].TrimEnd('\r');
            var eq = line.IndexOf('=');
            if (eq <= 0) continue;
            var value = line[(eq + 1)..];
            switch (line[..eq])
            {
                case "tray":
                    s.TrayEnabled = value == "1";
                    seen |= 1;
                    break;
                case "windows":
                    if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out s.Windows)) return null;
                    seen |= 2;
                    break;
                case "summon":
                    if (!Pair(value, out s.SummonModifiers, out s.SummonKey)) return null;
                    break;
                case "ghost":
                    if (!Pair(value, out s.GhostModifiers, out s.GhostKey)) return null;
                    break;
                case "summonText":
                    s.SummonText = value;
                    break;
                case "update":
                    s.UpdateMode = value;
                    seen |= 4;
                    break;
                case "lastCheck":
                    if (!long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var ticks) || ticks < 0 || ticks > DateTime.MaxValue.Ticks) return null;
                    s.LastCheckUtc = ticks == 0 ? null : new DateTime(ticks, DateTimeKind.Utc);
                    break;
            }
        }
        return seen == 7 ? s : null;
    }

    private static bool Pair(string value, out uint a, out uint b)
    {
        a = b = 0;
        var space = value.IndexOf(' ');
        return space > 0
            && uint.TryParse(value.AsSpan(0, space), NumberStyles.None, CultureInfo.InvariantCulture, out a)
            && uint.TryParse(value.AsSpan(space + 1), NumberStyles.None, CultureInfo.InvariantCulture, out b);
    }

    public static TrayState? Load()
    {
        try
        {
            var path = FilePath;
            return File.Exists(path) ? Parse(File.ReadAllText(path, Encoding.UTF8)) : null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return null;
        }
    }

    private static string? _written;

    /// <summary>Writes the file when its content differs from what this process wrote last. Never throws.</summary>
    public void Save()
    {
        try
        {
            var text = Format();
            if (text == _written) return;
            var path = FilePath;
            var temp = path + ".tmp";
            File.WriteAllText(temp, text, new UTF8Encoding(false));
            File.Move(temp, path, overwrite: true);
            _written = text;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Log.Warn("tray state not written: " + ex.Message);
        }
    }
}

/// <summary>When the next automatic update check is due (shared by the full program and the light tray mode).</summary>
internal static class UpdateSchedule
{
    public static readonly TimeSpan CheckInterval = TimeSpan.FromHours(24);

    /// <summary>How long to wait before the next automatic check (at least 20 s after start, at most a day).</summary>
    public static TimeSpan NextDelay(DateTime? lastCheckUtc, DateTime nowUtc, DateTime notBeforeUtc)
    {
        var due = (lastCheckUtc ?? DateTime.MinValue) + CheckInterval;
        if (notBeforeUtc > due) due = notBeforeUtc;
        var wait = due - nowUtc;
        if (wait < TimeSpan.FromSeconds(20)) wait = TimeSpan.FromSeconds(20);
        if (wait > CheckInterval) wait = CheckInterval;
        return wait;
    }
}
