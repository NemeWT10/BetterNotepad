using System.Windows;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>What the ribbon remembers between uses, shared by all documents of a kind; the app may keep it in its settings.</summary>
public sealed class RibbonMemory
{
    /// <summary>Last colors picked outside of the palette's fixed ones, newest first.</summary>
    public List<Rgba> Colors { get; } = [];

    /// <summary>Last fonts used, newest first.</summary>
    public List<string> Fonts { get; } = [];

    /// <summary>Last symbols inserted, newest first.</summary>
    public List<string> Symbols { get; } = [];

    /// <summary>What each color button applies when its icon is clicked: command id → <see cref="RibbonColor"/>, or the name of a highlighter color.</summary>
    public Dictionary<string, object> Last { get; } = new(StringComparer.Ordinal);

    public event Action? Changed;

    internal static void Push<T>(List<T> list, T item, int keep)
    {
        list.Remove(item);
        list.Insert(0, item);
        if (list.Count > keep) list.RemoveRange(keep, list.Count - keep);
    }

    internal void Raise() => Changed?.Invoke();
}

/// <summary>
/// Opens popups made from data and runs what is chosen in them. The ribbon has one; a document view can make its own for context menus and
/// forms at the caret, in the same style and with the same command ids.
/// </summary>
public sealed class MenuHost
{
    private readonly Action<string, object?>? _run;

    public MenuHost(FrameworkElement owner, IRibbonCommands commands, RibbonLabels labels, RibbonMemory? memory = null, Action<string, object?>? run = null)
    {
        Owner = owner;
        Popups = new PopupStack(owner);
        Commands = commands;
        Labels = labels;
        Memory = memory ?? new RibbonMemory();
        _run = run;
    }

    public PopupStack Popups { get; }

    internal FrameworkElement Owner { get; }

    public IRibbonCommands Commands { get; set; }

    public RibbonLabels Labels { get; set; }

    public RibbonMemory Memory { get; }

    /// <summary>Colors and fonts of the document's theme, for the palette and the font list.</summary>
    public Theme Theme { get; set; } = Theme.Default;

    /// <summary>Closes the popups (the keyboard goes back to the document) and runs a command.</summary>
    public void Run(string id, object? value)
    {
        Popups.CloseAll();
        Remember(id, value);
        if (_run is { } run) run(id, value);
        else Commands.Execute(id, value);
    }

    private void Remember(string id, object? value)
    {
        switch (value)
        {
            case RibbonColor c:
                Memory.Last[id] = c;
                if (c is { Color: { } rgb, ThemeSlot: null } && !ColorPanel.IsStandard(rgb)) RibbonMemory.Push(Memory.Colors, rgb, 10);
                Memory.Raise();
                break;
            case string s when id.EndsWith(".highlight", StringComparison.Ordinal):
                if (s != "none") Memory.Last[id] = s;
                Memory.Raise();
                break;
            case string s when id.EndsWith(".font", StringComparison.Ordinal):
                RibbonMemory.Push(Memory.Fonts, s, 6);
                Memory.Raise();
                break;
            case string s when id.EndsWith("symbol.insert", StringComparison.Ordinal):
                RibbonMemory.Push(Memory.Symbols, s, 20);
                Memory.Raise();
                break;
        }
    }

    /// <summary>Opens a popup under an anchor (or at a part of it, or beside it as a submenu).</summary>
    public void Open(RibbonPopup popup, FrameworkElement anchor, Rect? area = null, int level = 0, bool beside = false, Action? closed = null)
    {
        var content = PopupContent.Make(popup, this, level);
        Popups.Open(content, anchor, area, level, beside, closed: closed, padding: content.EdgeRoom);
    }

    /// <summary>A context menu at a point of a view.</summary>
    public void OpenAt(RibbonPopup popup, FrameworkElement view, Point at) => Open(popup, view, new Rect(at, new Size(0, 0)));

    /// <summary>A small form (a few fields and buttons) under an anchor or at a place in it.</summary>
    public FormPanel OpenForm(FormSpec form, FrameworkElement anchor, Rect? area = null)
    {
        var panel = new FormPanel(form, this);
        Popups.Open(panel, anchor, area, padding: 14);
        return panel;
    }
}

/// <summary>Moves the keyboard between self-drawn elements by where they are on screen.</summary>
internal static class Spatial
{
    /// <summary>The nearest box in a direction: what lies straight ahead beats what is closer but off to the side. -1 = nothing there.</summary>
    public static int Next(IReadOnlyList<Rect> boxes, int from, FocusNavigationDirection direction)
    {
        var a = boxes[from];
        var best = -1;
        var bestCost = double.MaxValue;
        for (var i = 0; i < boxes.Count; i++)
        {
            if (i == from) continue;
            var b = boxes[i];
            var (ahead, aside) = direction switch
            {
                FocusNavigationDirection.Left => (a.Left - b.Right, Gap(a.Top, a.Bottom, b.Top, b.Bottom)),
                FocusNavigationDirection.Right => (b.Left - a.Right, Gap(a.Top, a.Bottom, b.Top, b.Bottom)),
                FocusNavigationDirection.Up => (a.Top - b.Bottom, Gap(a.Left, a.Right, b.Left, b.Right)),
                _ => (b.Top - a.Bottom, Gap(a.Left, a.Right, b.Left, b.Right)),
            };
            if (ahead < -1) continue;
            // from a wide row down into a grid one lands at its left end, where reading starts
            var center = direction is FocusNavigationDirection.Left or FocusNavigationDirection.Right ? Math.Abs(a.Top + a.Height / 2 - b.Top - b.Height / 2)
                : a.Width > 3 * b.Width ? Math.Abs(a.Left - b.Left) : Math.Abs(a.Left + a.Width / 2 - b.Left - b.Width / 2);
            var cost = Math.Max(0, ahead) + aside * 12 + center * 0.05;
            if (cost >= bestCost) continue;
            bestCost = cost;
            best = i;
        }
        return best;

        // 0 when the two ranges overlap
        static double Gap(double a1, double a2, double b1, double b2) => Math.Max(0, Math.Max(a1, b1) - Math.Min(a2, b2) + 1);
    }

    /// <summary>Moves the focus among <paramref name="elements"/>; false = nothing there.</summary>
    public static bool Move(FrameworkElement space, IReadOnlyList<FrameworkElement> elements, FocusNavigationDirection direction, bool wrap = false)
    {
        var from = -1;
        for (var i = 0; i < elements.Count; i++)
            if (elements[i].IsKeyboardFocusWithin) from = i;
        if (elements.Count == 0) return false;
        if (from < 0) return elements[0].Focus();
        var boxes = elements.Select(e => e.TransformToAncestor(space).TransformBounds(new Rect(e.RenderSize))).ToList();
        var next = Next(boxes, from, direction);
        if (next < 0 && wrap) next = direction is FocusNavigationDirection.Up or FocusNavigationDirection.Left ? elements.Count - 1 : 0;
        return next >= 0 && elements[next].Focus();
    }

    public static FocusNavigationDirection? Of(Key key) => key switch
    {
        Key.Left => FocusNavigationDirection.Left, Key.Right => FocusNavigationDirection.Right, Key.Up => FocusNavigationDirection.Up, Key.Down => FocusNavigationDirection.Down, _ => null,
    };
}
