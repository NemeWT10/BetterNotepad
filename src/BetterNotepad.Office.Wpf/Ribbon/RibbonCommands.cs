using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>
/// State of a command at this moment. <c>default</c> = disabled, which is also what an unknown command gets: a button nobody connected cannot be pressed.
/// </summary>
/// <param name="Checked">null = mixed (a selection that is partly bold).</param>
/// <param name="Value">What a field shows or which choice is marked: font name, size (double), points (double), <see cref="RibbonColor"/>, the value of a choice. null = mixed or none.</param>
/// <param name="Text">What a field shows instead of <paramref name="Value"/>.</param>
public readonly record struct RibbonState(bool Enabled, bool? Checked = false, object? Value = null, string? Text = null)
{
    public static readonly RibbonState Disabled = default;
    public static readonly RibbonState Ready = new(true);

    public static RibbonState Toggle(bool? on) => new(true, on);

    public static RibbonState Of(object? value) => new(true, false, value);
}

/// <summary>What the ribbon needs from the document's module.</summary>
public interface IRibbonCommands
{
    /// <summary>Asked only for what is on screen, after <see cref="RibbonView.Refresh"/>; has to be quick.</summary>
    RibbonState State(string id);

    /// <summary>Runs a command; the types of the values: <see cref="RibbonDefinition.Commands"/>.</summary>
    void Execute(string id, object? value);

    /// <summary>Content of galleries and lists that depend on the document.</summary>
    IReadOnlyList<RibbonChoice> Choices(string id);

    /// <summary>The pointer rests on a choice: show the document as if it were chosen; null = back to how it was.</summary>
    void Preview(string id, object? value);
}

/// <summary>One choice of a gallery or list.</summary>
/// <param name="Value">Handed to the command.</param>
/// <param name="Look">How it paints itself; null = its icon or just the label.</param>
public sealed record RibbonChoice(object Value, string Label, ChoiceLook? Look = null)
{
    /// <summary>Second, quieter text (what a function does).</summary>
    public string? Detail { get; init; }

    /// <summary>Choices of one heading stand together.</summary>
    public string? Heading { get; init; }

    public string? Icon { get; init; }
}

/// <summary>A color picked in the palette.</summary>
/// <param name="Color">null = automatic / none.</param>
/// <param name="ThemeSlot">"lt1", "dk1", "lt2", "dk2", "accent1"…"accent6" when a theme color was picked, so the document can keep following its theme.</param>
/// <param name="Tint">Change of the theme color's lightness as Excel stores it: 0.4 = 40 % lighter, -0.25 = 25 % darker.</param>
public sealed record RibbonColor(Rgba? Color, string? ThemeSlot = null, double Tint = 0)
{
    public static readonly RibbonColor None = new((Rgba?)null);
}

/// <summary>Connects command ids to functions; the simplest way to be an <see cref="IRibbonCommands"/>.</summary>
public sealed class RibbonCommands : IRibbonCommands
{
    private static readonly RibbonState Ready = RibbonState.Ready;
    private readonly Dictionary<string, (Action<object?> Run, Func<RibbonState>? State)> _commands = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Func<IReadOnlyList<RibbonChoice>>> _choices = new(StringComparer.Ordinal);

    /// <summary>Shows a choice in the document while the pointer is on it (command id, value or null).</summary>
    public Action<string, object?>? OnPreview { get; set; }

    /// <summary>Commands that cannot do anything yet: they are off wherever they are shown and do nothing when a key runs them.</summary>
    public Func<string, bool>? Blocked { get; init; }

    /// <summary>Runs every command: the place to deal with what goes wrong in one.</summary>
    public Action<Action>? Around { get; init; }

    /// <summary>A command without a value.</summary>
    public RibbonCommands Add(string id, Action run, Func<bool>? enabled = null)
    {
        _commands[id] = (_ => run(), enabled is null ? null : () => new RibbonState(enabled()));
        return this;
    }

    /// <summary>A command that is on, off or mixed.</summary>
    public RibbonCommands Toggle(string id, Action run, Func<bool?> on, Func<bool>? enabled = null)
    {
        _commands[id] = (_ => run(), () => new RibbonState(enabled?.Invoke() ?? true, on()));
        return this;
    }

    /// <summary>A command with a value: font, size, color, spacing… A value of another type (or null) is not passed on.</summary>
    public RibbonCommands Add<T>(string id, Action<T> run, Func<RibbonState>? state = null)
    {
        _commands[id] = (v => { if (v is T t) run(t); }, state);
        return this;
    }

    /// <summary>A check box: true or false sets it, nothing (a key, a menu entry) turns it over.</summary>
    public RibbonCommands Switch(string id, Action<bool> set, Func<bool?> on, Func<bool>? enabled = null)
    {
        _commands[id] = (v => set(v as bool? ?? on() != true), () => new RibbonState(enabled?.Invoke() ?? true, on()));
        return this;
    }

    /// <summary>The content of a gallery or list; read again each time it is shown.</summary>
    public RibbonCommands Choices(string id, Func<IReadOnlyList<RibbonChoice>> choices)
    {
        _choices[id] = choices;
        return this;
    }

    public bool Has(string id) => _commands.ContainsKey(id);

    /// <summary>Commands of a ribbon nobody connected yet (for a test of the module).</summary>
    public IReadOnlyList<string> Missing(RibbonDefinition ribbon) => [.. ribbon.Commands().Select(static c => c.Id).Where(id => !Has(id))];

    RibbonState IRibbonCommands.State(string id) => _commands.TryGetValue(id, out var c) && Blocked?.Invoke(id) != true ? c.State?.Invoke() ?? Ready : RibbonState.Disabled;

    void IRibbonCommands.Execute(string id, object? value)
    {
        if (!_commands.TryGetValue(id, out var c) || Blocked?.Invoke(id) == true) return;
        if (Around is { } around) around(() => c.Run(value));
        else c.Run(value);
    }

    IReadOnlyList<RibbonChoice> IRibbonCommands.Choices(string id) => _choices.TryGetValue(id, out var c) ? c() : [];

    void IRibbonCommands.Preview(string id, object? value) => OnPreview?.Invoke(id, value);
}

/// <summary>Texts of the ribbon. The app connects <see cref="Text"/> to its PL / EN resources (<see cref="RibbonTexts.All"/>); English is the fallback.</summary>
public sealed class RibbonLabels
{
    /// <summary>Key ("ribbon.word.bold") → text; null = not known.</summary>
    public Func<string, string?> Text { get; init; } = static key => RibbonTexts.All.TryGetValue(key, out var t) ? t.En : null;

    /// <summary>Command id → the shortcut as the user has it now, null = the usual one.</summary>
    public Func<string, string?>? Keys { get; init; }

    /// <summary>For numbers in fields.</summary>
    public CultureInfo Culture { get; init; } = CultureInfo.CurrentCulture;

    public string this[string id] => Text(RibbonTexts.Prefix + id) ?? id;

    /// <summary>A text that is not the ribbon's own (names in the equation gallery): its full key in the app's table, or the English name.</summary>
    public string Of(string key, string english) => Text(key) ?? english;

    public string? Tip(string id) => Text(RibbonTexts.Prefix + id + ".tip");
}
