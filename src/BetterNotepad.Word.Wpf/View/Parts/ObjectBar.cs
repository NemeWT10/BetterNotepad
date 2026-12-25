using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Word.Wpf.View.Parts;

/// <summary>
/// The bar next to a selected picture: how it stands in the text (drawn), size, crop, caption, replace, edit. One click each, nothing
/// hidden in a dialog.
/// </summary>
internal sealed class ObjectBar : Border
{
    private readonly Dictionary<ObjectSpot, ToolButton> _spots = [];

    public ObjectBar(ObjectKind kind, WordViewLabels labels, Action<ObjectSpot> place, Action<string> run, Action<FrameworkElement> sizes, Action<FrameworkElement> more)
    {
        Kind = kind;
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        Spot(ObjectSpot.Inline, "wrap.inline", "bar.inline");
        Spot(ObjectSpot.Left, "wrap.left", "bar.left");
        Spot(ObjectSpot.Center, "wrap.center", "bar.center");
        Spot(ObjectSpot.Right, "wrap.right", "bar.right");
        Spot(ObjectSpot.Free, "wrap.free", "bar.free");
        Spot(ObjectSpot.Behind, "wrap.behind", "bar.behind");
        row.Children.Add(Look.Line(true));
        FrameworkElement? size = null, dots = null;
        size = Tool("width", "bar.size", () => sizes(size!));
        if (kind == ObjectKind.Picture)
        {
            Tool("crop", "bar.crop", () => run("word.picture.crop"));
            Tool("caption", "bar.caption", () => run("word.caption"));
            row.Children.Add(Look.Line(true));
            Tool("picture.replace", "bar.replace", () => run("word.picture.replace"));
            Tool("picture.edit", "bar.edit", () => run("word.picture.edit"));
        }
        else if (kind == ObjectKind.Chart)
        {
            Tool("caption", "bar.caption", () => run("word.caption"));
            Tool("chart.data", "bar.data", () => run("word.chart.data"));
        }
        dots = Tool("more", "bar.more", () => more(dots!));
        Child = Look.Panel(row, 4, 12);

        ToolButton Tool(string icon, string text, Action action)
        {
            var b = Look.Tool(icon, labels[text], action);
            row.Children.Add(b);
            return b;
        }

        void Spot(ObjectSpot spot, string icon, string text) => _spots[spot] = Tool(icon, text, () => place(spot));
    }

    public ObjectKind Kind { get; }

    /// <summary>Lights the button of the place the object has now.</summary>
    public void Show(ObjectSpot now)
    {
        foreach (var (spot, b) in _spots) b.IsChecked = spot == now;
    }
}
