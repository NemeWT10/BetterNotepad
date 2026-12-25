using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>Rows supplied by the document: functions with what they do, dates, names, languages.</summary>
internal sealed class ChoiceRows : VirtualRows
{
    private readonly MenuHost _host;
    private readonly string _command;
    private readonly List<(RibbonChoice? Choice, string Name)> _rows = [];
    private readonly bool _details;
    private readonly int _marked = -1;

    private ChoiceRows(ChoicesPart part, MenuHost host)
    {
        (_host, _command) = (host, part.Command);
        var value = host.Commands.State(part.Command).Value;
        string? heading = null;
        foreach (var c in host.Commands.Choices(part.Command))
        {
            if (c.Heading is { } h && h != heading) _rows.Add((null, heading = h));
            if (value is not null && Equals(value, c.Value)) _marked = _rows.Count;
            _rows.Add((c, c.Label));
            _details |= c.Detail is not null;
        }
        ListWidth = part.CellWidth;
    }

    public static ChoiceRows Make(ChoicesPart part, MenuHost host) => new(part, host);

    protected override double ListWidth { get; }
    protected override double RowHeight => _details ? 44 : 30;
    protected override int Count => _rows.Count;
    protected override int Marked => _marked;
    protected override bool IsHeading(int row) => _rows[row].Choice is null;
    protected override string NameOf(int row) => _rows[row].Name;
    protected override void Choose(int row) => _host.Run(_command, _rows[row].Choice!.Value);
    protected override void Rested(int row) => _host.Commands.Preview(_command, row < 0 ? null : _rows[row].Choice?.Value);

    protected override void DrawRow(DrawingContext dc, int row, Rect box, Skin skin, TextScale scale)
    {
        var c = _rows[row].Choice!;
        double x = 10, mid = box.Y + box.Height / 2;
        if (c.Icon is { } icon)
        {
            IconArt.Draw(dc, icon, new Point(scale.Snap(x), scale.Snap(mid - 8)), 16, skin, scale.Dpi);
            x += 26;
        }
        if (c.Look is { RowWidth: > 0 } look)
        {
            look.Draw(dc, c.Label, new Rect(scale.Snap(x), box.Y + 5, look.RowWidth, box.Height - 10), skin, scale);
            x += look.RowWidth + 12;
        }
        Txt.Line(dc, Txt.Make(c.Label, Txt.Tab, skin.Text, scale, maxWidth: box.Width - x - 8), x, c.Detail is null ? mid : mid - 8, scale);
        if (c.Detail is { } d) Txt.Line(dc, Txt.Make(d, Txt.Small, skin.Dim, scale, maxWidth: box.Width - x - 8), x, mid + 9, scale);
    }
}

/// <summary>The font sizes Office offers.</summary>
internal sealed class SizeRows : VirtualRows
{
    private static readonly double[] Sizes = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
    private readonly MenuHost _host;
    private readonly string _command;

    private SizeRows(MenuHost host, string command)
    {
        (_host, _command) = (host, command);
        Marked = host.Commands.State(command).Value is double v ? Array.IndexOf(Sizes, v) : -1;
    }

    public static SizeRows Make(MenuHost host, string command) => new(host, command);

    protected override double ListWidth => 72;
    protected override double RowHeight => 26;
    protected override int Count => Sizes.Length;
    protected override int Marked { get; }
    protected override string NameOf(int row) => Sizes[row].ToString("0.#", _host.Labels.Culture);
    protected override void Choose(int row) => _host.Run(_command, Sizes[row]);
    protected override void Rested(int row) => _host.Commands.Preview(_command, row < 0 ? null : Sizes[row]);
    protected override void DrawRow(DrawingContext dc, int row, Rect box, Skin skin, TextScale scale) => Txt.Line(dc, Txt.Make(NameOf(row), Txt.Tab, skin.Text, scale), 12, box.Y + box.Height / 2, scale);
}

/// <summary>The font names of this computer, read once and off the UI thread when a font list opens for the first time.</summary>
public static class FontCatalog
{
    private static Task<IReadOnlyList<string>>? _all;

    /// <summary>Where the names come from.</summary>
    public static Func<IEnumerable<string>> Source { get; set; } = static () => System.Windows.Media.Fonts.SystemFontFamilies.Select(static f => f.Source).Where(static n => !n.StartsWith("Global ", StringComparison.Ordinal));

    /// <summary>Further fonts the app can draw although Windows does not list them.</summary>
    public static Func<IEnumerable<string>>? Extra { get; set; }

    public static Task<IReadOnlyList<string>> All() => _all ??= Task.Run<IReadOnlyList<string>>(static () =>
    {
        var names = new SortedSet<string>(Source(), StringComparer.CurrentCultureIgnoreCase);
        if (Extra?.Invoke() is { } more) names.UnionWith(more);
        return [.. names];
    });

    /// <summary>Reads the names again next time (fonts were installed).</summary>
    public static void Forget() => _all = null;
}

/// <summary>Font names, each in its own font: recent ones and the theme's first, then all. Typing in the ribbon's field narrows it.</summary>
internal sealed class FontList : VirtualRows
{
    // faces prepared so far; opening the font files is what takes time, so rows start in the plain font and change when theirs is ready
    private static readonly Dictionary<string, (Typeface Face, bool Symbol)> Faces = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Forgets the prepared faces (the last Office tab was closed).</summary>
    public static void Trim() => Faces.Clear();

    private readonly MenuHost _host;
    private readonly string _command;
    private readonly string? _value;
    private readonly List<(string Name, bool Heading)> _rows = [];
    private IReadOnlyList<string> _all = [];
    private string _filter = "";
    private int _marked = -1;
    private bool _preparing;

    public FontList(MenuHost host, string command)
    {
        (_host, _command) = (host, command);
        _value = host.Commands.State(command).Value as string;
        var all = FontCatalog.All();
        if (all.IsCompletedSuccessfully) _all = all.Result;
        else all.ContinueWith(t =>
        {
            if (!t.IsCompletedSuccessfully) return;
            _all = t.Result;
            Fill();
        }, TaskScheduler.FromCurrentSynchronizationContext());
        Fill();
    }

    protected override double ListWidth => 290;
    protected override int Count => _rows.Count;
    protected override int Marked => _marked;
    protected override bool IsHeading(int row) => _rows[row].Heading;
    protected override string NameOf(int row) => _rows[row].Name;
    protected override void Choose(int row) => _host.Run(_command, _rows[row].Name);
    protected override void Rested(int row) => _host.Commands.Preview(_command, row < 0 ? null : _rows[row].Name);

    /// <summary>Shows only the fonts that contain the text; empty = everything.</summary>
    public void Filter(string text)
    {
        text = text.Trim();
        if (text == _filter) return;
        _filter = text;
        Fill();
        if (text.Length > 0 && _rows.FindIndex(static r => !r.Heading) is >= 0 and var i) Show(i);
    }

    /// <summary>The first font that starts with the text, for completing what is typed.</summary>
    public string? Complete(string text) => text.Length == 0 ? null : _all.FirstOrDefault(n => n.StartsWith(text, StringComparison.CurrentCultureIgnoreCase));

    private void Fill()
    {
        _rows.Clear();
        _marked = -1;
        var l = _host.Labels;
        if (_filter.Length == 0)
        {
            Section(l["fonts.theme"], [_host.Theme.MajorLatin, _host.Theme.MinorLatin]);
            Section(l["fonts.recent"], _host.Memory.Fonts);
            Section(l["fonts.all"], _all);
        }
        else
        {
            var starts = _all.Where(n => n.StartsWith(_filter, StringComparison.CurrentCultureIgnoreCase)).ToList();
            foreach (var n in starts.Concat(_all.Where(n => !n.StartsWith(_filter, StringComparison.CurrentCultureIgnoreCase) && n.Contains(_filter, StringComparison.CurrentCultureIgnoreCase)))) _rows.Add((n, false));
            if (_rows.Count == 0) _rows.Add((l["fonts.none"], true));
        }
        // the row in the full list is the marked one, not its copy further up
        if (_value is not null) _marked = _rows.FindLastIndex(r => !r.Heading && string.Equals(r.Name, _value, StringComparison.OrdinalIgnoreCase));
        Reset();

        void Section(string heading, IEnumerable<string> names)
        {
            var at = _rows.Count;
            foreach (var n in names.Distinct()) _rows.Add((n, false));
            if (_rows.Count > at) _rows.Insert(at, (heading, true));
        }
    }

    protected override void DrawRow(DrawingContext dc, int row, Rect box, Skin skin, TextScale scale)
    {
        var name = _rows[row].Name;
        double mid = box.Y + box.Height / 2, room = box.Width - 20;
        if (!Faces.TryGetValue(name, out var face))
        {
            Txt.Line(dc, Txt.Make(name, 14, skin.Text, scale, maxWidth: room), 10, mid, scale);
            Prepare();
            return;
        }
        if (face.Symbol)
        {
            // a symbol font cannot write its own name: the name stays readable, a sample follows
            var plain = Txt.Make(name, 14, skin.Text, scale, maxWidth: room);
            Txt.Line(dc, plain, 10, mid, scale);
            Txt.Line(dc, Txt.Make("AaBb", face.Face, 14, skin.Dim, scale, Math.Max(1, room - plain.Width - 14)), 24 + plain.Width, mid, scale);
            return;
        }
        // tall scripts are cut at the row, never drawn into the next one
        dc.PushClip(new RectangleGeometry(box));
        Txt.Line(dc, Txt.Make(name, face.Face, 15, skin.Text, scale, room), 10, mid, scale);
        dc.Pop();
    }

    /// <summary>Opens the faces of the visible rows in idle moments, a few at a time.</summary>
    private void Prepare()
    {
        if (_preparing) return;
        _preparing = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            _preparing = false;
            var until = Environment.TickCount64 + 8;
            var (first, last) = Visible;
            for (var i = first; i <= last && i < _rows.Count; i++)
            {
                if (_rows[i].Heading || Faces.ContainsKey(_rows[i].Name)) continue;
                var face = new Typeface(new FontFamily(_rows[i].Name + ", Segoe UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
                var symbol = false;
                try
                {
                    symbol = face.TryGetGlyphTypeface(out var g) && g.Symbol;
                }
                catch (Exception ex) when (ex is System.IO.IOException or System.IO.FileFormatException or UnauthorizedAccessException or NotSupportedException or ArgumentException)
                {
                    face = new Typeface(Txt.Ui, FontStyles.Normal, FontWeights.Normal, FontStretches.Normal); // a damaged font file
                }
                Faces[_rows[i].Name] = (face, symbol);
                if (Environment.TickCount64 > until) break;
            }
            InvalidateVisual();
        });
    }
}

/// <summary>Characters that are not on the keyboard, by subject.</summary>
internal static class Symbols
{
    private static readonly (string Heading, string Characters)[] Sets =
    [
        ("symbols.common", "§ ¶ © ® ™ † ‡ • … – — „ ” « » ‘ ’ ° ′ ″ ‰ № ª º ¡ ¿ ✓ ✗ ☐ ☑"),
        ("symbols.math", "± × ÷ · ≠ ≈ ≡ ≤ ≥ ∞ √ ∑ ∏ ∫ ∂ ∆ ∇ ∈ ∉ ⊂ ∪ ∩ ∅ ∀ ∃ ¬ ∧ ∨ ½ ¼ ¾ ¹ ² ³"),
        ("symbols.greek", "α β γ δ ε ζ η θ ι κ λ μ ν ξ π ρ σ τ υ φ χ ψ ω Γ Δ Θ Λ Ξ Π Σ Φ Ψ Ω"),
        ("symbols.arrows", "← ↑ → ↓ ↔ ↕ ⇐ ⇑ ⇒ ⇓ ⇔ ■ □ ▲ △ ▼ ▽ ◆ ◇ ○ ● ★ ☆ ♠ ♣ ♥ ♦"),
        ("symbols.currency", "€ £ ¥ ¢ $ ₿ ₴ ₹ ₩ ₺ ₽"),
    ];

    public static CellGrid Grid(MenuHost host, string command)
    {
        var choices = new List<RibbonChoice>();
        foreach (var s in host.Memory.Symbols) choices.Add(Make(s, "symbols.recent"));
        foreach (var (heading, characters) in Sets)
            foreach (var s in characters.Split(' ')) choices.Add(Make(s, heading));
        return new CellGrid(host, command, choices, 10, 34, 34);

        RibbonChoice Make(string s, string heading) => new(s, s, new GlyphLook()) { Heading = host.Labels[heading] };
    }

    /// <summary>A single character, large.</summary>
    internal sealed record GlyphLook : ChoiceLook
    {
        private static readonly Typeface Plain = new(new FontFamily("Segoe UI, Segoe UI Symbol, Cambria Math"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);

        public override void Draw(DrawingContext dc, string label, Rect box, Skin skin, TextScale scale)
        {
            var t = Txt.Make(label, Plain, 17, skin.Text, scale);
            Txt.Line(dc, t, box.X + (box.Width - t.Width) / 2, box.Y + box.Height / 2, scale);
        }
    }
}

/// <summary>Rows × columns of a new table, chosen by moving over a grid.</summary>
internal sealed class TableSizeGrid : FrameworkElement, IFocusTarget
{
    private const int Columns = 10, Rows = 8;
    private const double Pitch = 21, Head = 28;
    private readonly MenuHost _host;
    private readonly string _command;
    private int _c, _r;

    public TableSizeGrid(MenuHost host, string command)
    {
        (_host, _command) = (host, command);
        Focusable = true;
        FocusVisualStyle = null;
        Cursor = System.Windows.Input.Cursors.Hand;
        IsEnabled = host.Commands.State(command).Enabled;
    }

    private string Caption => _c == 0 ? _host.Labels["tablesize"] : string.Format(CultureInfo.CurrentCulture, _host.Labels["tablesize.format"], _c, _r);

    /// <summary>Marks a size (columns, rows), 0 = none.</summary>
    internal void Mark(int columns, int rows)
    {
        if (columns == _c && rows == _r) return;
        (_c, _r) = (columns, rows);
        InvalidateVisual();
        _host.Commands.Preview(_command, _c == 0 ? null : new TableSize(_r, _c));
    }

    public void TakeFocus() => Focus();

    protected override Size MeasureOverride(Size availableSize) => new(Columns * Pitch + 1, Rows * Pitch + 1 + Head);

    protected override HitTestResult HitTestCore(PointHitTestParameters hitTestParameters) => new PointHitTestResult(this, hitTestParameters.HitPoint);

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        if (!IsEnabled) dc.PushOpacity(0.38);
        Txt.Line(dc, Txt.Make(Caption, Txt.Label, skin.Text, scale, semi: true), 2, 12, scale);
        for (var r = 0; r < Rows; r++)
            for (var c = 0; c < Columns; c++)
            {
                var on = c < _c && r < _r;
                var box = new Rect(scale.Snap(c * Pitch) + 1.5, scale.Snap(Head + r * Pitch) + 0.5, Pitch - 4, Pitch - 4);
                dc.DrawRoundedRectangle(on ? skin.AccentSoft : null, skin.Pen(on ? skin.AccentText : skin.BorderStrong, 1), box, 3, 3);
            }
        if (!IsEnabled) dc.Pop();
    }

    protected override void OnMouseMove(System.Windows.Input.MouseEventArgs e)
    {
        base.OnMouseMove(e);
        var p = e.GetPosition(this);
        if (p.Y < Head) Mark(0, 0);
        else Mark(Math.Clamp((int)(p.X / Pitch) + 1, 1, Columns), Math.Clamp((int)((p.Y - Head) / Pitch) + 1, 1, Rows));
    }

    protected override void OnMouseLeave(System.Windows.Input.MouseEventArgs e)
    {
        base.OnMouseLeave(e);
        Mark(0, 0);
    }

    protected override void OnMouseLeftButtonUp(System.Windows.Input.MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        e.Handled = true;
        Take();
    }

    private void Take()
    {
        if (_c > 0) _host.Run(_command, new TableSize(_r, _c));
    }

    protected override void OnKeyDown(System.Windows.Input.KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled) return;
        if (e.Key is System.Windows.Input.Key.Enter or System.Windows.Input.Key.Space && _c > 0)
        {
            e.Handled = true;
            Take();
            return;
        }
        // down from the last row goes on to the rows below the grid
        if (Spatial.Of(e.Key) is not { } dir || dir == System.Windows.Input.FocusNavigationDirection.Down && _r == Rows) return;
        e.Handled = true;
        if (_c == 0)
        {
            Mark(1, 1);
            return;
        }
        Mark(Math.Clamp(_c + (dir == System.Windows.Input.FocusNavigationDirection.Right ? 1 : dir == System.Windows.Input.FocusNavigationDirection.Left ? -1 : 0), 1, Columns),
            Math.Clamp(_r + (dir == System.Windows.Input.FocusNavigationDirection.Down ? 1 : dir == System.Windows.Input.FocusNavigationDirection.Up ? -1 : 0), 1, Rows));
    }

    protected override System.Windows.Automation.Peers.AutomationPeer OnCreateAutomationPeer() => new NamedPeer(this, System.Windows.Automation.Peers.AutomationControlType.Table, Caption);
}
