using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Sheet.Formats;

namespace BetterNotepad.Sheet.Wpf.Controls;

/// <summary>Number formats: kinds at the left, usual codes of the kind with the cell's own value, and the code itself to change by hand.</summary>
internal sealed class NumberPicker : StackPanel
{
    internal static readonly string[] Kinds = ["general", "number", "currency", "accounting", "date", "time", "percent", "fraction", "scientific", "text", "custom"];
    private readonly SheetCulture _culture;
    private readonly bool _date1904;
    private readonly CellValue _value;
    private readonly string _start;
    private readonly ListBox _kinds, _codes;
    private readonly TextBox _code;
    private readonly TextBlock _sample = new() { FontFamily = Kit.Ui, FontSize = 13, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };
    private string[] _shown = [];
    private bool _filling;

    public NumberPicker(SheetLabels labels, SheetCulture culture, string code, CellValue value, bool date1904)
    {
        (_culture, _value, _date1904) = (culture, value, date1904);
        _start = FormatCodes.ToLocal(code, culture);
        _kinds = FormFields.List(Kinds.Select(k => (object)labels["format.kind." + k]), -1, 140, 190);
        _codes = FormFields.List([], -1, 250, 190);
        _code = Kit.Field();
        (_code.Height, _code.Text) = (32, _start);
        _sample.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");

        var lists = new StackPanel { Orientation = Orientation.Horizontal };
        lists.Children.Add(_kinds);
        _codes.Margin = new Thickness(8, 0, 0, 0);
        lists.Children.Add(_codes);
        Children.Add(lists);
        Children.Add(Row(labels["format.code"], _code, Kit.Secondary("−", () => Decimals(-1)), Kit.Secondary("+", () => Decimals(1)), labels["format.decimals"]));
        Children.Add(Row(labels["format.sample"], _sample));

        _kinds.SelectionChanged += (_, _) => ShowCodes(take: !_filling);
        _codes.SelectionChanged += (_, _) =>
        {
            if (!_filling && _codes.SelectedIndex >= 0) _code.Text = FormatCodes.ToLocal(_shown[_codes.SelectedIndex], _culture);
        };
        _code.TextChanged += (_, _) => ShowSample();
        _filling = true;
        _kinds.SelectedIndex = KindOf(code);
        _filling = false;
        ShowSample();
    }

    /// <summary>The chosen code in the file's form; null = left as it was.</summary>
    public string? Code => _code.Text == _start ? null : _code.Text.Trim() is { Length: > 0 } t ? FormatCodes.ToFile(t, _culture) : "General";

    internal ListBox KindList => _kinds;

    internal ListBox CodeList => _codes;

    internal TextBox CodeBox => _code;

    internal string Sample => _sample.Text;

    private static Grid Row(string label, UIElement field, Button? less = null, Button? more = null, string? tip = null)
    {
        var g = new Grid { Margin = new Thickness(0, 8, 0, 0), Height = 32 };
        g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(90) });
        g.ColumnDefinitions.Add(new ColumnDefinition());
        g.Children.Add(Kit.Label(label, "TextDim", 13));
        Grid.SetColumn(field, 1);
        g.Children.Add(field);
        foreach (var b in new[] { less, more }.OfType<Button>())
        {
            (b.MinWidth, b.Width, b.Height, b.Margin, b.ToolTip) = (32, 38, 32, new Thickness(6, 0, 0, 0), tip);
            System.Windows.Automation.AutomationProperties.SetName(b, tip + " " + b.Content);
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            Grid.SetColumn(b, g.ColumnDefinitions.Count - 1);
            g.Children.Add(b);
        }
        return g;
    }

    private static int KindOf(string code)
    {
        if (code == "General") return 0;
        var kind = Array.IndexOf(Kinds, NumberFormats.Get(code).Category.ToString().ToLowerInvariant());
        return kind < 0 ? Kinds.Length - 1 : kind;
    }

    private string[] CodesOf(string kind)
    {
        var behind = _culture.CurrencyBehind;
        string Money(string digits, string symbol) => behind ? $"{digits}\\ {symbol}" : $"{symbol}{digits}";
        var own = $"\"{_culture.Currency}\"";
        return kind switch
        {
            "number" => ["0", "0.00", "#,##0", "#,##0.00", "#,##0.00;[Red]-#,##0.00", "0;[Red]-0"],
            "currency" => [Money("#,##0.00", own), Money("#,##0", own), Money("#,##0.00", own) + ";[Red]-" + Money("#,##0.00", own), "#,##0.00\\ [$€-1]", "[$$-409]#,##0.00", "[$£-809]#,##0.00",
                "#,##0.00\\ [$CHF]"],
            "accounting" => [NumberFormats.BuiltIn(44, _culture), NumberFormats.BuiltIn(42, _culture), NumberFormats.BuiltIn(43, _culture)],
            "date" => [NumberFormats.BuiltIn(14, _culture), "yyyy\\-mm\\-dd", "dd\\.mm\\.yyyy", "d\\ mmmm\\ yyyy", "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "d\\ mmm", "mmm\\ yyyy", "mmmm\\ yyyy",
                "yyyy\\-mm\\-dd\\ hh:mm"],
            "time" => ["hh:mm", "hh:mm:ss", "[$-F400]h:mm:ss\\ AM/PM", "h:mm\\ AM/PM", "mm:ss.0", "[h]:mm:ss"],
            "percent" => ["0%", "0.00%", "0.0%"],
            "fraction" => ["# ?/?", "# ??/??", "# ?/2", "# ?/4", "# ?/8", "# ??/16", "# ?/10", "# ??/100"],
            "scientific" => ["0.00E+00", "##0.0E+0", "0E+00"],
            "text" => ["@"],
            "custom" => ["0", "0.00", "#,##0", "#,##0.00", "#,##0\\ \"szt.\"", "00\\-000", "000\\ 000\\ 000", "0.0,\\ \"k\"", ";;;"],
            _ => ["General"],
        };
    }

    private void ShowCodes(bool take)
    {
        var filling = _filling;
        _filling = true;
        _shown = CodesOf(Kinds[Math.Max(0, _kinds.SelectedIndex)]);
        _codes.Items.Clear();
        foreach (var c in _shown) _codes.Items.Add(_kinds.SelectedIndex == Kinds.Length - 1 ? FormatCodes.ToLocal(c, _culture) : Show(c));
        _codes.SelectedIndex = take ? 0 : Array.IndexOf(_shown, FormatCodes.ToFile(_code.Text, _culture));
        _filling = filling;
        if (take) _code.Text = FormatCodes.ToLocal(_shown[0], _culture);
    }

    /// <summary>The value of the cell in a format; a number that suits it when the cell has none.</summary>
    private string Show(string code)
    {
        var f = NumberFormats.Get(code);
        if (f.IsText) return _value.Kind == ValueKind.Text ? _value.Text ?? "" : "Abc";
        var v = _value.Kind == ValueKind.Number ? _value.Number : f.IsDate ? SheetDates.ToSerial(new DateTime(2026, 3, 14, 13, 5, 9), _date1904) : f.Category == FormatCategory.Percent ? 0.125
            : f.Category == FormatCategory.Fraction ? 1.75 : 1234.5;
        return f.Format(v, _culture, _date1904).Text;
    }

    private void Decimals(int by) => _code.Text = FormatCodes.ToLocal(FormatCodes.WithDecimals(_code.Text == FormatCodes.ToLocal("General", _culture) ? "0"
        : FormatCodes.ToFile(_code.Text, _culture), by), _culture);

    private void ShowSample() => _sample.Text = Show(FormatCodes.ToFile(_code.Text.Trim() is { Length: > 0 } t ? t : FormatCodes.ToLocal("General", _culture), _culture));
}
