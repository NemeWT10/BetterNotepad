using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Office.Wpf.Viewing;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>What stands in the panel at the right: format, selection, animations, comments… It shows the state of the presentation and is asked to do so again after every change.</summary>
internal abstract class SidePart : Grid
{
    /// <summary>Changes with the selection ("Format picture"), so it is asked at every refresh.</summary>
    public abstract string Title { get; }

    /// <summary>The part scrolls by itself (a list that fills the height).</summary>
    public virtual bool ScrollsItself => false;

    public abstract void Refresh();

    /// <summary>The panel is closed or shows something else.</summary>
    public virtual void Closed()
    {
    }
}

/// <summary>The frame around a <see cref="SidePart"/>: title, close button, scrolling.</summary>
internal sealed class SidePanel : DockPanel
{
    private readonly TextBlock _title = Look.Text("", 14, semi: true);

    public SidePanel(SidePart part, string close, Action closing)
    {
        Part = part;
        SetResourceReference(BackgroundProperty, "Brush.Bg");
        var head = new DockPanel { Margin = new Thickness(14, 9, 8, 6) };
        var x = Look.Tool("close", close, closing, 26);
        SetDock(x, Dock.Right);
        head.Children.Add(x);
        _title.TextTrimming = TextTrimming.CharacterEllipsis;
        head.Children.Add(_title);
        SetDock(head, Dock.Top);
        Children.Add(head);
        Children.Add(part.ScrollsItself ? part : new ScrollViewer { Content = part, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, Focusable = false });
        Refresh();
    }

    public SidePart Part { get; }

    public void Refresh()
    {
        Part.Refresh();
        if (_title.Text != Part.Title) _title.Text = Part.Title;
    }
}
