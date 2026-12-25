using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;

namespace BetterNotepad.Core.Commands;

/// <summary>Where a shortcut is active.</summary>
public enum CommandScope
{
    /// <summary>Anywhere in a window.</summary>
    Window,
    /// <summary>When a text editor has focus.</summary>
    Editor,
    /// <summary>When the page, grid or slide of a Word / Excel / PowerPoint tab has focus: these win over every other shortcut there.</summary>
    Content,
}

/// <summary>What a command acts on (filled by the window when it dispatches).</summary>
public sealed class CommandContext
{
    public object? Window { get; init; }
    public Document? Document { get; init; }
    public TabGroup? Group { get; init; }

    /// <summary>The focused editor (BetterNotepad.Editor.CodeEditor), when any.</summary>
    public object? Editor { get; init; }

    public bool EditorFocused => Editor is not null;

    /// <summary>The page, grid or slide of the active Word / Excel / PowerPoint tab has the keyboard (<see cref="CommandScope.Content"/>).</summary>
    public bool ContentFocused { get; init; }
}

/// <summary>
/// A user-visible command: palette entry, menu item, rebindable shortcut. TitleKey/CategoryKey are
/// localization keys. <see cref="Kinds"/> limits a command (and its shortcut) to some file types.
/// </summary>
public sealed class AppCommand
{
    public required string Id { get; init; }
    public required string TitleKey { get; init; }
    public string CategoryKey { get; init; } = "cmd.cat.general";
    public string? DefaultGesture { get; init; }
    public CommandScope Scope { get; init; } = CommandScope.Window;
    public DocumentKind[]? Kinds { get; init; }

    /// <summary>Extra words for palette search (both languages).</summary>
    public string? SearchTerms { get; init; }

    public bool ShowInPalette { get; init; } = true;
    public required Action<CommandContext> Execute { get; init; }
    public Func<CommandContext, bool>? CanExecute { get; init; }

    public string Title => Loc.T(TitleKey);
    public string Category => Loc.T(CategoryKey);

    public bool AppliesTo(CommandContext ctx)
    {
        if (Scope == CommandScope.Editor && !ctx.EditorFocused) return false;
        if (Scope == CommandScope.Content && !ctx.ContentFocused) return false;
        if (Kinds is not null && (ctx.Document is null || Array.IndexOf(Kinds, ctx.Document.Kind) < 0)) return false;
        return CanExecute?.Invoke(ctx) ?? true;
    }
}

public static class CommandRegistry
{
    private static readonly Dictionary<string, AppCommand> Map = new(StringComparer.Ordinal);
    private static readonly List<AppCommand> Ordered = new();

    public static void Register(AppCommand cmd)
    {
        if (Map.TryGetValue(cmd.Id, out var old)) Ordered.Remove(old);
        Map[cmd.Id] = cmd;
        Ordered.Add(cmd);
        Keymap.Invalidate();
    }

    public static IReadOnlyList<AppCommand> All => Ordered;

    public static AppCommand? Get(string id) => Map.GetValueOrDefault(id);

    public static bool TryExecute(string id, CommandContext ctx)
    {
        if (!Map.TryGetValue(id, out var cmd) || !(cmd.CanExecute?.Invoke(ctx) ?? true)) return false;
        cmd.Execute(ctx);
        return true;
    }
}

/// <summary>Resolves shortcuts: user overrides (settings) on top of command defaults.</summary>
public static class Keymap
{
    private static Dictionary<KeyChord, List<AppCommand>>? _byChord;

    public static void Invalidate() => _byChord = null;

    private static KeymapSettings Settings => SettingsService.I.Get<KeymapSettings>();

    public static KeyChord? GestureFor(string commandId)
    {
        if (Settings.Overrides.TryGetValue(commandId, out var custom))
            return string.IsNullOrEmpty(custom) ? null : KeyChord.Parse(custom);
        return KeyChord.Parse(CommandRegistry.Get(commandId)?.DefaultGesture);
    }

    public static string GestureText(string commandId) => GestureFor(commandId)?.ToString() ?? "";

    public static void SetGesture(string commandId, KeyChord? chord)
    {
        var def = KeyChord.Parse(CommandRegistry.Get(commandId)?.DefaultGesture);
        if (chord == def) Settings.Overrides.Remove(commandId);
        else Settings.Overrides[commandId] = chord?.ToString() ?? "";
        SettingsService.I.Touch(Settings, nameof(KeymapSettings.Overrides));
        Invalidate();
    }

    public static void ResetAll()
    {
        Settings.Overrides.Clear();
        SettingsService.I.Touch(Settings, nameof(KeymapSettings.Overrides));
        Invalidate();
    }

    private static Dictionary<KeyChord, List<AppCommand>> Build()
    {
        var map = new Dictionary<KeyChord, List<AppCommand>>();
        foreach (var cmd in CommandRegistry.All)
        {
            if (GestureFor(cmd.Id) is not { } chord) continue;
            if (!map.TryGetValue(chord, out var list)) map[chord] = list = new();
            list.Add(cmd);
        }
        return map;
    }

    /// <summary>The command a key press triggers here (kind-specific and editor commands win over general ones).</summary>
    public static AppCommand? Match(KeyChord chord, CommandContext ctx)
    {
        if (chord.IsAltGrConflict || chord.IsModifierOnly) return null;
        _byChord ??= Build();
        if (!_byChord.TryGetValue(chord, out var list)) return null;
        var match = list.Where(c => c.AppliesTo(ctx))
                   .OrderByDescending(c => c.Kinds is not null)
                   .ThenByDescending(c => c.Scope == CommandScope.Editor)
                   .FirstOrDefault();
        // on a page or in a grid the key keeps Word's or Excel's meaning also when the command cannot run right now: Ctrl+- while
        // a cell is edited must not zoom
        if (ctx is { ContentFocused: true, Document: { } doc } && match?.Scope != CommandScope.Content && list.Any(c => c.Scope == CommandScope.Content && c.Kinds?.Contains(doc.Kind) == true)) return null;
        return match;
    }

    /// <summary>Other commands sharing the chord in an overlapping context (shown as conflicts in settings).</summary>
    public static IEnumerable<AppCommand> Conflicts(string commandId, KeyChord chord)
    {
        var self = CommandRegistry.Get(commandId);
        _byChord ??= Build();
        if (!_byChord.TryGetValue(chord, out var list)) return [];
        return list.Where(c => c.Id != commandId && Overlaps(self, c));
    }

    /// <summary>Whether two commands with the same shortcut compete for it.</summary>
    internal static bool Overlaps(AppCommand? a, AppCommand b)
    {
        if (a is null) return true;
        // a Word / Excel / PowerPoint shortcut takes the place of the app's general one in its own tabs, and only there: that is by design
        static bool Office(AppCommand c) => c.Kinds is not null && c.Kinds.All(FileTypes.IsOffice);
        if (Office(a) != Office(b)) return a.Kinds is not null && b.Kinds is not null && a.Kinds.Intersect(b.Kinds).Any();
        if (a.Kinds is null || b.Kinds is null) return true;
        return a.Kinds.Intersect(b.Kinds).Any();
    }
}
