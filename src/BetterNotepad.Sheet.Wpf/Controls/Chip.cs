using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>A small quiet note over the sheet with something to click: "Changed to a date · Undo". It never takes the keyboard and never waits for an answer.</summary>
internal sealed class Chip : Border
{
    private readonly StackPanel _row = new() { Orientation = Orientation.Horizontal };

    public Chip(string text, IReadOnlyList<(string Label, Action Run)> actions, string dismiss, Action dismissed)
    {
        (Text, Actions) = (text, actions);
        (CornerRadius, BorderThickness, Padding, Height, Focusable) = (new CornerRadius(10), new Thickness(1), new Thickness(8, 0, 2, 0), 21, false);
        SetResourceReference(BackgroundProperty, "Brush.Surface");
        SetResourceReference(BorderBrushProperty, "Brush.BorderStrong");
        SnapsToDevicePixels = true;
        Cursor = Cursors.Arrow;
        var label = Kit.Label(text, "TextDim", 11.5);
        _row.Children.Add(label);
        foreach (var (name, run) in actions)
        {
            var dot = Kit.Label(" · ", "TextFaint", 11.5);
            _row.Children.Add(dot);
            var link = Kit.Flat(Kit.Label(name, "AccentText", 11.5), null, run, height: 18);
            (link.Padding, link.Cursor) = (new Thickness(3, 0, 3, 0), Cursors.Hand);
            AutomationProperties.SetName(link, name);
            _row.Children.Add(link);
        }
        _row.Children.Add(Kit.Flat(Kit.Label("✕", "TextFaint", 10), dismiss, dismissed, 18, 18));
        Child = _row;
        AutomationProperties.SetName(this, text);
        AutomationProperties.SetLiveSetting(this, AutomationLiveSetting.Polite);
        Loaded += (_, _) => OfficeMotion.Appear(this, 4);
    }

    public string Text { get; }

    public IReadOnlyList<(string Label, Action Run)> Actions { get; }
}
