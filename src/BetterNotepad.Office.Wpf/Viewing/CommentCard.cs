using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>One remark in a card: who, when, what.</summary>
internal sealed record CommentEntry(int Id, string Author, string Initials, DateTime? Date, string Text);

/// <summary>
/// A comment with its answers in the column beside the page. Quiet until it is chosen: then it shows its buttons and a field for an
/// answer.
/// </summary>
internal sealed class CommentCard : Border
{
    public const double CardWidth = 236;

    private static readonly Color[] People = [Color.FromRgb(0x5B, 0x7B, 0xFF), Color.FromRgb(0x1F, 0x9E, 0x89), Color.FromRgb(0xD9, 0x7A, 0x2B), Color.FromRgb(0xC0, 0x4F, 0x8B), Color.FromRgb(0x7A, 0x5C, 0xD6), Color.FromRgb(0x3F, 0x8F, 0xC4)];

    private readonly ViewLabels _labels;
    private readonly ICommentActions _actions;
    private readonly bool _canEdit;
    private readonly StackPanel _entries = new();
    private readonly StackPanel _tools = new() { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, VerticalAlignment = VerticalAlignment.Top, Margin = new Thickness(0, -3, -4, 0) };
    private TextBox? _answer;
    private bool _chosen;

    /// <summary>What the card asks the view to do.</summary>
    internal interface ICommentActions
    {
        void Choose(int id);
        void Reply(int id, string text);
        void Change(int id, string text);
        void Resolve(int id, bool resolved);
        void Delete(int id);
        /// <summary>Text for a new comment, null = given up.</summary>
        void FinishDraft(string? text);
    }

    public CommentCard(IReadOnlyList<CommentEntry> entries, bool resolved, bool canEdit, ViewLabels labels, ICommentActions actions)
    {
        (_labels, _actions, _canEdit) = (labels, actions, canEdit);
        Entries = entries;
        IsResolved = resolved;
        Width = CardWidth;
        CornerRadius = new CornerRadius(10);
        BorderThickness = new Thickness(1);
        Padding = new Thickness(11, 9, 11, 10);
        Cursor = Cursors.Arrow;
        SnapsToDevicePixels = true;
        TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
        SetResourceReference(BackgroundProperty, "Brush.Surface");
        SetResourceReference(BorderBrushProperty, "Brush.Border");
        var grid = new Grid();
        grid.Children.Add(_entries);
        grid.Children.Add(_tools);
        Child = grid;
        foreach (var e in entries) _entries.Children.Add(Entry(e, _entries.Children.Count > 0));
        if (resolved) Opacity = 0.78;
        MouseLeftButtonDown += (_, e) =>
        {
            e.Handled = true;
            if (!_chosen) _actions.Choose(Id);
        };
        MouseEnter += (_, _) => ShowTools(true);
        MouseLeave += (_, _) => ShowTools(_chosen);
        if (canEdit && entries.Count > 0)
        {
            _tools.Children.Add(Look.Tool(resolved ? "undo" : "check", labels[resolved ? "comment.reopen" : "comment.resolve"], () => _actions.Resolve(Id, !IsResolved), 24));
            _tools.Children.Add(Look.Tool("comment.delete", labels["comment.delete"], () => _actions.Delete(Id), 24));
        }
        ShowTools(false);
    }

    public IReadOnlyList<CommentEntry> Entries { get; }
    public int Id => Entries.Count > 0 ? Entries[0].Id : -1;
    public bool IsResolved { get; }

    private void ShowTools(bool on) => _tools.Visibility = on && _tools.Children.Count > 0 ? Visibility.Visible : Visibility.Hidden;

    /// <summary>The card belongs to the text at the caret: a line in the accent color, the field for an answer.</summary>
    public bool IsChosen
    {
        get => _chosen;
        set
        {
            if (_chosen == value) return;
            _chosen = value;
            SetResourceReference(BorderBrushProperty, value ? "Brush.Accent" : "Brush.Border");
            ShowTools(value || IsMouseOver);
            if (value && _canEdit && !IsResolved && Entries.Count > 0) AddAnswer();
            else if (!value && _answer is { Text.Length: 0 } a)
            {
                _entries.Children.Remove(a);
                _answer = null;
            }
        }
    }

    private void AddAnswer()
    {
        if (_answer is not null) return;
        _answer = Look.Field("", _labels["comment.reply"], lines: true);
        _answer.Margin = new Thickness(0, 9, 0, 0);
        _answer.MaxHeight = 120;
        Submit(_answer, text => _actions.Reply(Id, text), () => _answer.Text = "");
        _entries.Children.Add(_answer);
    }

    /// <summary>Enter sends, Shift+Enter makes a new line, Esc gives up.</summary>
    private static void Submit(TextBox field, Action<string> send, Action cancel) => field.PreviewKeyDown += (_, e) =>
    {
        if (e.Key == Key.Enter && !Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
        {
            e.Handled = true;
            if (field.Text.Trim() is { Length: > 0 } text) send(text);
        }
        else if (e.Key == Key.Escape)
        {
            e.Handled = true;
            cancel();
        }
    };

    /// <summary>A card for a comment that is being written.</summary>
    public static CommentCard Draft(string author, string initials, ViewLabels labels, ICommentActions actions)
    {
        var card = new CommentCard([], false, true, labels, actions);
        card._entries.Children.Add(card.Head(author, initials, null, false));
        var field = Look.Field("", labels["comment.write"], lines: true);
        field.Margin = new Thickness(0, 8, 0, 0);
        field.MinHeight = 58;
        field.MaxHeight = 200;
        Submit(field, actions.FinishDraft, () => actions.FinishDraft(null));
        card._entries.Children.Add(field);
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 8, 0, 0) };
        buttons.Children.Add(Look.Button(labels["cancel"], () => actions.FinishDraft(null)));
        var ok = Look.Button(labels["comment.add"], () => actions.FinishDraft(field.Text.Trim() is { Length: > 0 } t ? t : null), primary: true);
        ok.Margin = new Thickness(7, 0, 0, 0);
        buttons.Children.Add(ok);
        card._entries.Children.Add(buttons);
        card._answer = field;
        card._chosen = true;
        card.SetResourceReference(BorderBrushProperty, "Brush.Accent");
        return card;
    }

    public void FocusField() => _answer?.Focus();

    private FrameworkElement Entry(CommentEntry e, bool answer)
    {
        var all = new StackPanel { Margin = new Thickness(0, answer ? 10 : 0, 0, 0) };
        if (answer)
        {
            var line = Look.Line(false);
            line.Margin = new Thickness(0, 0, 0, 9);
            all.Children.Add(line);
        }
        all.Children.Add(Head(e.Author, e.Initials, e.Date, answer));
        var text = Look.Text(e.Text, 12.5);
        text.TextWrapping = TextWrapping.Wrap;
        text.Margin = new Thickness(0, 6, 0, 0);
        text.LineHeight = 17.5;
        all.Children.Add(text);
        if (!_canEdit) return all;
        text.MouseLeftButtonDown += (_, m) =>
        {
            if (m.ClickCount < 2) return;
            m.Handled = true;
            var field = Look.Field(e.Text, "", lines: true);
            field.Margin = text.Margin;
            field.MaxHeight = 220;
            var at = all.Children.IndexOf(text);
            all.Children.RemoveAt(at);
            all.Children.Insert(at, field);
            void Back()
            {
                all.Children.Remove(field);
                if (!all.Children.Contains(text)) all.Children.Insert(at, text);
            }
            Submit(field, t =>
            {
                Back();
                if (t != e.Text) _actions.Change(e.Id, t);
            }, Back);
            field.Focus();
            field.CaretIndex = field.Text.Length;
        };
        text.ToolTip = _labels["comment.edit"];
        return all;
    }

    private FrameworkElement Head(string author, string initials, DateTime? date, bool answer)
    {
        var row = new DockPanel();
        if (initials.Length == 0) initials = author.Length > 0 ? author[..1].ToUpper(CultureInfo.CurrentCulture) : "?";
        var hash = 0;
        foreach (var c in author) hash = hash * 31 + c & 0xFFFFFF;
        var dot = new Border
        {
            Width = answer ? 20 : 24, Height = answer ? 20 : 24, CornerRadius = new CornerRadius(12), Background = Skin.Solid(People[hash % People.Length]), Margin = new Thickness(0, 0, 8, 0),
            Child = new TextBlock { Text = initials.Length > 2 ? initials[..2] : initials, Foreground = Brushes.White, FontSize = answer ? 9 : 10, FontFamily = Txt.Ui, FontWeight = FontWeights.SemiBold, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center },
        };
        row.Children.Add(dot);
        var names = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
        var name = Look.Text(author.Length > 0 ? author : _labels["comment.nobody"], Txt.Label, semi: true);
        name.TextTrimming = TextTrimming.CharacterEllipsis;
        names.Children.Add(name);
        if (date is { } d) names.Children.Add(Look.Text(When(d), 10.5, "Brush.TextDim"));
        row.Children.Add(names);
        return row;
    }

    private string When(DateTime d)
    {
        var days = (DateTime.Today - d.Date).Days;
        var time = d.ToString("t", _labels.Culture);
        return days switch { 0 => _labels.Format("comment.today", time), 1 => _labels.Format("comment.yesterday", time), _ => d.ToString(d.Year == DateTime.Today.Year ? "d MMMM" : "d MMM yyyy", _labels.Culture) + ", " + time };
    }
}
