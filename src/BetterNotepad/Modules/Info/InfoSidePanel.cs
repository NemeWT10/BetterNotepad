using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Core.Localization;
using BetterNotepad.Documents;
using BetterNotepad.UI;
using BetterNotepad.UI.Controls;

namespace BetterNotepad.Modules.Info;

/// <summary>
/// File details at the right edge of a tab that shows the file itself: the Info tab's content (size, dates, hashes, metadata
/// with "Clear metadata") for the file as it is on disk. Exists only while it is open.
/// </summary>
internal sealed class InfoSidePanel : Border
{
    private readonly Grid _body = new();
    private readonly TextBlock _title = new() { FontSize = 13, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center };
    private readonly Button _close = new() { Width = 30, Height = 30 };

    public InfoSidePanel()
    {
        Width = 372;
        BorderThickness = new Thickness(1, 0, 0, 0);
        Visibility = Visibility.Collapsed;
        SetResourceReference(BackgroundProperty, "Brush.Chrome");
        SetResourceReference(BorderBrushProperty, "Brush.Border");
        var head = new Grid { Height = 46, Margin = new Thickness(18, 0, 8, 0) };
        head.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        head.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        _title.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
        _title.SetResourceReference(TextBlock.FontFamilyProperty, "Font.Display");
        head.Children.Add(_title);
        _close.SetResourceReference(StyleProperty, "IconButton");
        _close.Content = new Icon { Glyph = Glyphs.Close, FontSize = 10 };
        _close.Click += (_, _) => Close();
        Grid.SetColumn(_close, 1);
        head.Children.Add(_close);
        var line = new Border { Height = 1, VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(-18, 0, -8, 0) };
        line.SetResourceReference(BackgroundProperty, "Brush.Border");
        Grid.SetColumnSpan(line, 2);
        head.Children.Add(line);
        DockPanel.SetDock(head, Dock.Top);
        Child = new DockPanel { Children = { head, _body } };
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Escape) return;
            Close();
            e.Handled = true;
        };
        ApplyTexts();
    }

    public bool IsOpen => Visibility == Visibility.Visible;

    public InfoView? View { get; private set; }

    /// <summary>Closed by its button or Esc: the content gets the keyboard back.</summary>
    public event Action? Closed;

    /// <summary>"Clear metadata" rewrote the file.</summary>
    public event Action? Stripped;

    /// <summary>Opens for a file, or reads it again when it is open. <paramref name="readOnly"/>: the metadata cannot be cleared now.</summary>
    public void Open(string path, bool readOnly)
    {
        Clear();
        var view = View = new InfoView(new FileInfoDocument(path, DocumentKind.Info) { IsLocked = readOnly }) { Embedded = true, Background = Brushes.Transparent };
        view.Stripped += () => Stripped?.Invoke();
        _body.Children.Add(view);
        if (IsOpen) return;
        Visibility = Visibility.Visible;
        Motion.SlideIn(this, fromX: 18, ms: 240);
    }

    public void Close()
    {
        if (!IsOpen) return;
        Visibility = Visibility.Collapsed;
        Clear();
        Closed?.Invoke();
    }

    public void ApplyTexts()
    {
        _title.Text = Loc.T("info.panel.title");
        _close.ToolTip = Loc.T("info.panel.close");
    }

    private void Clear()
    {
        _body.Children.Clear();
        View?.Dispose();
        View = null;
    }
}
