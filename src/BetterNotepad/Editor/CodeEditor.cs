using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Editor.Highlighting;
using BetterNotepad.UI.Themes;
using ICSharpCode.AvalonEdit;
using ICSharpCode.AvalonEdit.Editing;
using ICSharpCode.AvalonEdit.Rendering;

namespace BetterNotepad.Editor;

/// <summary>
/// AvalonEdit with BetterNotepad's look and settings. One per view; several editors may share one
/// <see cref="TextDocument.Buffer"/> (same file shown twice).
/// </summary>
public class CodeEditor : TextEditor
{
    private TextDocument? _model;

    /// <summary>Width of the vertical scrollbar that lies over the right edge of the text area (Base.xaml).</summary>
    private const double ScrollBarRoom = 14;

    public CodeEditor()
    {
        var o = Options;
        o.EnableRectangularSelection = true;
        o.EnableTextDragDrop = true;
        o.CutCopyWholeLine = true;
        o.AllowScrollBelowDocument = true;
        o.EnableHyperlinks = true;
        o.EnableEmailHyperlinks = false;
        o.RequireControlModifierForHyperlinkClick = true;
        o.EnableImeSupport = true;
        o.HighlightCurrentLine = true;
        o.InheritWordWrapIndentation = true;
        o.EnableVirtualSpace = false;

        HorizontalScrollBarVisibility = ScrollBarVisibility.Auto;
        VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
        Padding = new Thickness(0, 6, 0, 0); // air below the tab strip before the first line
        TextArea.SelectionCornerRadius = 3;
        TextArea.SelectionBorder = null;
        TextArea.SelectionForeground = null;
        TextArea.TextView.Margin = new Thickness(6, 0, ScrollBarRoom, 0); // text never runs under the overlaid scrollbar
        TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
        TextOptions.SetTextRenderingMode(this, TextRenderingMode.ClearType);
        SnapsToDevicePixels = true;
        UseLayoutRounding = true;

        // our own gutter (bookmarks | line numbers | fold chevrons), multi-caret and decorations
        ShowLineNumbers = false;
        Features = new EditorFeatures(this);
        TextArea.TextView.BackgroundRenderers.Add(new EmptyHintRenderer(this));

        Loaded += OnLoaded;
        Unloaded += OnUnloaded;
        PreviewMouseWheel += OnPreviewMouseWheel;

        // filled by the window each time it opens (commands, shortcuts, enabled state)
        ContextMenu = new ContextMenu();
        ContextMenuOpening += (_, e) =>
        {
            if (Window.GetWindow(this) is UI.Windows.MainWindow w) w.FillEditorMenu(this, ContextMenu);
            else e.Handled = true;
        };
    }

    /// <summary>The document model this editor shows.</summary>
    public TextDocument? Model => _model;

    /// <summary>Multi-caret, folding, bookmarks, occurrences, bracket match, indent guides.</summary>
    public EditorFeatures Features { get; }

    public void Attach(TextDocument model)
    {
        _model = model;
        Document = model.Buffer;
        IsReadOnly = model.IsLocked;
        ApplySettings();
        ApplyLanguage();
        Features.Attach();
    }

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        ThemeManager.I.Changed += OnThemeChanged;
        HighlightingProvider.Invalidated += ApplyLanguage;
        SettingsService.I.Changed += OnSettingsChanged;
        Core.Localization.Loc.LanguageChanged += OnUiLanguageChanged;
        if (_model is not null)
        {
            _model.PropertyChanged += OnModelChanged;
            _model.LanguageChanged += ApplyLanguage;
        }
        ApplyTheme();
        ApplySettings();
        ApplyLanguage();
    }

    private void OnUnloaded(object sender, RoutedEventArgs e)
    {
        ThemeManager.I.Changed -= OnThemeChanged;
        HighlightingProvider.Invalidated -= ApplyLanguage;
        SettingsService.I.Changed -= OnSettingsChanged;
        Core.Localization.Loc.LanguageChanged -= OnUiLanguageChanged;
        if (_model is not null)
        {
            _model.PropertyChanged -= OnModelChanged;
            _model.LanguageChanged -= ApplyLanguage;
        }
    }

    private void OnModelChanged(object? sender, PropertyChangedEventArgs e)
    {
        switch (e.PropertyName)
        {
            case nameof(TextDocument.IsLocked):
                IsReadOnly = _model!.IsLocked;
                break;
            case nameof(TextDocument.Kind) or nameof(TextDocument.IsLarge):
                ApplySettings();
                ApplyLanguage();
                break;
        }
    }

    private void OnUiLanguageChanged() => TextArea.TextView.InvalidateLayer(KnownLayer.Background); // empty-tab hint

    private void OnThemeChanged()
    {
        ApplyTheme();
        ApplyLanguage();
    }

    private void OnSettingsChanged(SettingsSection section, string? property)
    {
        if (section is EditorSettings) ApplySettings();
    }

    public void ApplyTheme()
    {
        var p = ThemeManager.I.Current;
        Background = Brush(p.EditorBg);
        Foreground = Brush(p.EditorText);
        LineNumbersForeground = Brush(p.LineNumber);
        TextArea.SelectionBrush = Brush(p.Selection);
        TextArea.Caret.CaretBrush = Brush(p.Caret);
        TextArea.TextView.CurrentLineBackground = Brush(p.CurrentLine);
        TextArea.TextView.CurrentLineBorder = new Pen(Brushes.Transparent, 0);
        TextArea.TextView.LinkTextForegroundBrush = Brush(ThemeManager.I.Syntax[SyntaxToken.Link].Color);
        TextArea.TextView.LinkTextUnderline = true;
        TextArea.TextView.NonPrintableCharacterBrush = Brush(p.Whitespace);
        Features.ApplyTheme();
        TextArea.TextView.Redraw();
    }

    private static SolidColorBrush Brush(Color c)
    {
        var b = new SolidColorBrush(c);
        b.Freeze();
        return b;
    }

    public void ApplySettings()
    {
        var s = SettingsService.I.Get<EditorSettings>();
        var isCode = _model is null || Languages.Get(_model.LanguageId).IsCode;
        var o = Options;
        o.IndentationSize = s.TabSize;
        o.ConvertTabsToSpaces = s.InsertSpaces;
        o.HighlightCurrentLine = s.HighlightCurrentLine;
        o.ShowTabs = s.ShowWhitespace;
        o.ShowSpaces = s.ShowWhitespace;
        o.ShowBoxForControlCharacters = true;
        WordWrap = isCode ? s.WordWrapCode : s.WordWrapText;
        if (_model?.IsLarge == true) WordWrap = false;
        FontFamily = new FontFamily($"{s.FontFamily}, Cascadia Mono, Cascadia Code, Consolas, Courier New");
        FontSize = s.FontSize * 96.0 / 72.0 * s.Zoom;
        Features.ApplySettings(s);
    }

    public void ApplyLanguage()
    {
        if (_model is null) return;
        SyntaxHighlighting = _model.IsLarge ? null : HighlightingProvider.ForLanguage(_model.LanguageId);
        Features.ApplyLanguage();
    }

    /// <summary>Ctrl+wheel zooms (persisted for all editors); a plain wheel scrolls by the size of the notch.</summary>
    private void OnPreviewMouseWheel(object sender, MouseWheelEventArgs e)
    {
        if (e.Handled) return;
        if (Keyboard.Modifiers == ModifierKeys.Control)
        {
            e.Handled = true;
            Zoom(e.Delta > 0 ? 0.1 : -0.1);
            return;
        }
        // nothing to scroll (e.g. the small preview in the settings): leave the wheel to whoever is around
        if (Keyboard.Modifiers != ModifierKeys.None || Document is null || (ExtentHeight <= ViewportHeight && VerticalOffset <= 0)) return;
        e.Handled = true;
        ScrollByWheel(e.Delta);
    }

    private double _wheelCarry;

    /// <summary>
    /// One notch = the system's wheel lines; a touchpad or a free-spinning wheel sends fractions of a notch and moves that fraction
    /// (AvalonEdit alone scrolls a full step for every event, however small).
    /// </summary>
    private void ScrollByWheel(int delta)
    {
        var view = TextArea.TextView;
        var lines = SystemParameters.WheelScrollLines;
        var notch = lines < 0 ? Math.Max(view.DefaultLineHeight, ViewportHeight - view.DefaultLineHeight) : lines * view.DefaultLineHeight;
        var step = notch * delta / 120.0; // > 0 = up
        if (delta % 120 == 0) _wheelCarry = 0;
        else
        {
            // whole pixels keep the text crisp; the rest waits for the next event
            _wheelCarry += step;
            step = Math.Truncate(_wheelCarry);
            _wheelCarry -= step;
            if (step == 0) return;
        }
        var target = step > 0 && WordWrap ? OffsetAbove(view, step) : view.VerticalOffset - step;
        var scroll = (System.Windows.Controls.Primitives.IScrollInfo)view;
        scroll.SetVerticalOffset(Math.Max(0, target));
        scroll.ScrollOwner?.InvalidateScrollInfo(); // the scrollbar reads the new position (the view does not report a set offset itself)
    }

    /// <summary>
    /// Offset that really shows <paramref name="step"/> pixels more above the view. With word wrap the lines above are only
    /// estimated at one row until they are built; scrolling into them by the estimate made the text jump by whole paragraphs.
    /// </summary>
    private static double OffsetAbove(TextView view, double step)
    {
        view.EnsureVisualLines();
        if (view.VisualLines.Count == 0) return view.VerticalOffset - step;
        var first = view.VisualLines[0];
        var anchor = first.FirstDocumentLine;
        var clipped = view.VerticalOffset - first.VisualTop;
        var missing = step - clipped;
        var line = anchor.PreviousLine;
        for (var i = 0; i < 400 && missing > 0 && line is not null; i++)
        {
            var built = view.GetOrConstructVisualLine(line); // measures it: the height tree now knows its real height
            missing -= built.Height;
            line = built.FirstDocumentLine.PreviousLine;
        }
        return view.GetVisualTopByDocumentLine(anchor.LineNumber) + clipped - step;
    }

    public static void Zoom(double delta)
    {
        var s = SettingsService.I.Get<EditorSettings>();
        s.Zoom = Math.Round(s.Zoom + delta, 2);
    }

    public static void ResetZoom() => SettingsService.I.Get<EditorSettings>().Zoom = 1.0;

    /// <summary>Moves the caret to a 1-based line (and column) and centers it.</summary>
    public void GoTo(int line, int column = 1)
    {
        if (Document is null) return;
        line = Math.Clamp(line, 1, Document.LineCount);
        var docLine = Document.GetLineByNumber(line);
        column = Math.Clamp(column, 1, docLine.Length + 1);
        TextArea.Caret.Location = new ICSharpCode.AvalonEdit.Document.TextLocation(line, column);
        TextArea.ClearSelection();
        ScrollTo(line, column, VisualYPosition.LineMiddle, ViewportHeight / 2, 0.3);
        TextArea.Caret.BringCaretToView();
        Focus();
    }

    public TextArea Area => TextArea;
}
