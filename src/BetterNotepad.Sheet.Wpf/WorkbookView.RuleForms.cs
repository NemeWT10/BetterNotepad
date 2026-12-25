using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Formats;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Forms with conditions: what may be typed into cells, and rules of conditional formatting.</summary>
public sealed partial class WorkbookView
{
    /// <summary>
    /// What was typed as a condition ("5,5", "2026-01-31", "abc", "=B2*2") in the file's form; formulas are written for the active cell and
    /// kept for the first cell of the ranges. null = cannot be read.
    /// </summary>
    private string? Condition(string typed, CellRef origin)
    {
        typed = typed.Trim();
        if (typed.Length == 0) return null;
        if (typed[0] == '=')
            try
            {
                var a = Selection!.Active;
                // Excel knows no parts of tables here
                return References.Offset(FormulaText.ToFile(typed[1..], Locale, null, static _ => false), origin.Row - a.Row, origin.Column - a.Column);
            }
            catch (FormulaException)
            {
                return null;
            }
        return InputParser.Parse(typed, NumberFormats.Get("General"), _book!.Culture, _book.Date1904).Value switch
        {
            { Kind: ValueKind.Number } v => v.Number.ToString("R", CultureInfo.InvariantCulture), { Kind: ValueKind.Bool } v => v.Bool ? "TRUE" : "FALSE", _ => Quoted(typed),
        };
    }

    private static string Quoted(string text) => "\"" + text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";

    /// <summary>A condition as it is typed, for the active cell.</summary>
    private string ShownCondition(string? formula, CellRef origin, ValidationKind kind = ValidationKind.Any)
    {
        if (string.IsNullOrEmpty(formula)) return "";
        if (double.TryParse(formula, NumberStyles.Float, CultureInfo.InvariantCulture, out var n))
        {
            var c = _book!.Culture;
            return kind is ValidationKind.Date or ValidationKind.Time ? NumberFormats.Get(kind == ValidationKind.Date ? c.ShortDate : "hh:mm:ss").Format(n, c, _book.Date1904).Text
                : InputText.Number(n, c);
        }
        if (formula.Length > 1 && formula[0] == '"' && formula[^1] == '"' && !formula[1..^1].Replace("\"\"", "", StringComparison.Ordinal).Contains('"')) return formula[1..^1].Replace("\"\"",
            "\"", StringComparison.Ordinal);
        var a = Selection!.Active;
        return "=" + _book!.FormulaForUser(References.Offset(formula, a.Row - origin.Row, a.Column - origin.Column));
    }

    private static CellRef OriginOf(Seq<CellRange> ranges)
    {
        int row = int.MaxValue, column = int.MaxValue;
        foreach (var r in ranges) (row, column) = (Math.Min(row, r.Top), Math.Min(column, r.Left));
        return new CellRef(row, column);
    }

    private static TextBox FieldOf(string text = "", double width = 240)
    {
        var t = Kit.Field();
        (t.Width, t.Height, t.FontSize, t.Text) = (width, 32, 13, text);
        return t;
    }

    // ───────────── validation ─────────────

    private void OpenValidation()
    {
        var sheet = Sheet!;
        var a = Selection!.Active;
        var ranges = Selected;
        var origin = OriginOf(ranges);
        var old = sheet.ValidationAt(a.Row, a.Column);
        var kinds = Enum.GetValues<ValidationKind>();
        var ops = Enum.GetValues<CompareOp>();
        var from = old is null ? default : OriginOf(old.Ranges);
        var one = ShownCondition(old?.Formula1, from, old?.Kind ?? default);
        // the file keeps a typed list with commas, whatever the user's separator is
        if (old is { Kind: ValidationKind.List, Formula1: ['"', ..] }) one = one.Replace(",", ListSeparator + " ", StringComparison.Ordinal);
        TextBox first = FieldOf(one), second = FieldOf(ShownCondition(old?.Formula2, from, old?.Kind ?? default));
        var kind = FormFields.Combo(kinds.Select(k => _l["valid." + k]), (int)(old?.Kind ?? ValidationKind.Any), 240);
        var op = FormFields.Combo(ops.Select(o => _l["op." + o]), (int)(old?.Operator ?? CompareOp.Between), 240);
        var help = FormFields.Note(width: 380);
        void Show()
        {
            var k = kinds[Math.Max(0, kind.SelectedIndex)];
            op.IsEnabled = k is not (ValidationKind.Any or ValidationKind.List or ValidationKind.Custom);
            first.IsEnabled = k != ValidationKind.Any;
            second.IsEnabled = op.IsEnabled && op.SelectedIndex is 0 or 1;
            var about = k switch { ValidationKind.List => "list", ValidationKind.Custom => "custom", ValidationKind.Any => "any", _ => "value" };
            help.Text = _l.Format("valid.help." + about, ListSeparator);
        }
        kind.SelectionChanged += (_, _) => Show();
        op.SelectionChanged += (_, _) => Show();
        Show();
        bool Needs(IReadOnlyDictionary<string, object> v, int n) => kinds[(int)v["kind"]] is var k && k != ValidationKind.Any
            && (n == 1 || k is not (ValidationKind.List or ValidationKind.Custom) && (int)v["op"] is 0 or 1);
        string? Value(IReadOnlyDictionary<string, object> v, int n)
        {
            var typed = ((string)v[n == 1 ? "first" : "second"]).Trim();
            var k = kinds[(int)v["kind"]];
            if (typed.Length > 0 && typed[0] != '=')
            {
                if (k == ValidationKind.List) return Quoted(string.Join(',', typed.Split(ListSeparator, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)));
                if (k == ValidationKind.Custom) typed = "=" + typed;
            }
            // "abc" is no limit for a number
            return Condition(typed, origin) is { } f && (k is ValidationKind.List or ValidationKind.Custom || f[0] != '"') ? f : null;
        }
        OpenForm(new FormSpec(_l["validation"], [], _l["ok"], v => Try(() =>
        {
            string? Text(string key) => ((string)v[key]).Trim() is { Length: > 0 } t ? t : null;
            Editor.SetValidation(sheet, new DataValidation(kinds[(int)v["kind"]], ranges)
            {
                Operator = ops[(int)v["op"]], Formula1 = Needs(v, 1) ? Value(v, 1) : null, Formula2 = Needs(v, 2) ? Value(v, 2) : null, AllowBlank = (bool)v["blank"], DropDown = (bool)v["arrow"],
                    ShowPrompt = (bool)v["prompts"], ShowError = (bool)v["errors"],
                Alert = (ValidationAlert)(int)v["alert"], PromptTitle = Text("promptTitle"), Prompt = Text("prompt"), ErrorTitle = Text("errorTitle"), Error = Text("error"),
            });
        }))
        {
            Pages =
            [
                new(_l["valid.settings"], [Pick("kind", _l["valid.kind"], kind), Pick("op", _l["valid.op"], op), new FormCustom("first", _l["valid.first"], first, () => first.Text),
                    new FormCustom("second", _l["valid.second"], second, () => second.Text), Note(help),
                    new FormCheck("blank", _l["valid.blank"], old?.AllowBlank ?? true), new FormCheck("arrow", _l["valid.arrow"], old?.DropDown ?? true)]),
                new(_l["valid.message"], [new FormCheck("prompts", _l["valid.prompts"], old?.ShowPrompt ?? true), new FormText("promptTitle", _l["valid.title"], old?.PromptTitle ?? ""),
                    new FormText("prompt", _l["valid.text"], old?.Prompt ?? "")]),
                new(_l["valid.error"], [new FormCheck("errors", _l["valid.errors"], old?.ShowError ?? true),
                    new FormChoice("alert", _l["valid.alert"], [_l["valid.stop"], _l["valid.warning"], _l["valid.info"]], (int)(old?.Alert ?? default)),
                    new FormText("errorTitle", _l["valid.title"], old?.ErrorTitle ?? ""), new FormText("error", _l["valid.text"], old?.Error ?? "")]),
            ],
            Check = v => Needs(v, 1) && Value(v, 1) is null || Needs(v, 2) && Value(v, 2) is null ? _l["valid.bad"] : null,
            Other = old is null ? null : (_l["valid.remove"], ClearValidation),
        });
    }

    // ───────────── new rules ─────────────

    private static DiffStyle Look(uint? fill, uint? ink, bool border = false)
    {
        var red = border ? new BorderLine(LineKind.Thin, SheetColor.Rgb(0x9C0006)) : default;
        return new DiffStyle
        {
            Fill = fill is { } f ? new CellFill { Pattern = FillPattern.Solid, Background = SheetColor.Rgb(f) } : null, FontColor = ink is { } i ? SheetColor.Rgb(i) : SheetColor.None,
            Border = border ? new CellBorder { Left = red, Right = red, Top = red, Bottom = red } : null,
        };
    }

    private static readonly (string Name, DiffStyle Style)[] Looks = [("red", Look(0xFFC7CE, 0x9C0006)), ("yellow", Look(0xFFEB9C, 0x9C5700)), ("green", Look(0xC6EFCE, 0x006100)),
        ("redFill", Look(0xFFC7CE, null)), ("redText", Look(null, 0x9C0006)), ("redBorder", Look(null, null, true))];
    private static readonly string[] Periods = ["yesterday", "today", "tomorrow", "last7Days", "lastWeek", "thisWeek", "nextWeek", "lastMonth", "thisMonth", "nextMonth"];
    private static readonly string[] Findings = ["contains", "not", "begins", "ends"];

    /// <summary>A comparison with typed values; null when one of them cannot be read.</summary>
    private ConditionalFormat? Comparison(CompareOp op, CellRef origin, params string[] typed)
    {
        var formulas = typed.Select(t => Condition(t, origin)).ToArray();
        return formulas.Any(static f => f is null) ? null : new ConditionalFormat(RuleKind.CellIs, default) { Operator = op, Formulas = formulas.Select(static f => f!).ToArray() };
    }

    private void OpenRule(string id)
    {
        if (id == "new")
        {
            OpenNewRule();
            return;
        }
        var origin = OriginOf(Selected);
        var cell = origin.ToString();
        List<FormField> fields = [];
        Func<IReadOnlyDictionary<string, object>, ConditionalFormat?> make;
        switch (id)
        {
            case "greater" or "less" or "equal":
                fields.Add(new FormText("one", _l["cf.value"]));
                make = v => Comparison(id switch { "greater" => CompareOp.Greater, "less" => CompareOp.Less, _ => CompareOp.Equal }, origin, (string)v["one"]);
                break;
            case "between":
                fields.Add(new FormText("one", _l["cf.from"]));
                fields.Add(new FormText("two", _l["cf.to"]));
                make = v => Comparison(CompareOp.Between, origin, (string)v["one"], (string)v["two"]);
                break;
            case "text":
                fields.Add(Pick("how", "cf.how", Findings.Select(k => _l["cf.text." + k]), 0));
                fields.Add(new FormText("text", _l["cf.text.value"]));
                make = v => (string)v["text"] is { Length: > 0 } text ? TextRule((int)v["how"], text, cell) : null;
                break;
            case "date":
                fields.Add(Pick("period", "cf.period", Periods.Select(k => _l["period." + k]), 1));
                make = v => new ConditionalFormat(RuleKind.TimePeriod, default) { TimePeriod = Periods[(int)v["period"]], Formulas = new[] { PeriodFormula(Periods[(int)v["period"]], cell) } };
                break;
            case "duplicates":
                fields.Add(new FormChoice("unique", _l["cf.cells"], [_l["cf.duplicate"], _l["cf.unique"]], 0));
                make = static v => new ConditionalFormat((int)v["unique"] == 1 ? RuleKind.UniqueValues : RuleKind.DuplicateValues, default);
                break;
            case "above" or "below":
                make = _ => new ConditionalFormat(RuleKind.AboveAverage, default) { Below = id == "below" };
                break;
            default: // top10, bottom10percent…
                var percent = id.EndsWith("percent", StringComparison.Ordinal);
                fields.Add(new FormNumber("rank", _l[percent ? "cf.percent" : "cf.count"], 10, RibbonUnit.None, 1, percent ? 100 : 1000));
                make = v => new ConditionalFormat(RuleKind.Top10, default) { Rank = (int)Math.Round((double)v["rank"]), Percent = percent, Bottom = id[0] == 'b' };
                break;
        }
        fields.Add(Pick("look", "cf.look", Looks.Select(k => _l["look." + k.Name]), 0));
        OpenForm(new FormSpec(_l["cf." + id], fields, _l["ok"], v => AddRule(make(v)! with { Style = Looks[(int)v["look"]].Style })) { Check = v => make(v) is null ? _l["valid.bad"] : null });
    }

    /// <summary>Text rules carry the formula Excel writes beside them.</summary>
    private static ConditionalFormat TextRule(int how, string text, string cell)
    {
        var q = Quoted(text);
        var (kind, formula) = how switch
        {
            1 => (RuleKind.NotContainsText, $"ISERROR(SEARCH({q},{cell}))"), 2 => (RuleKind.BeginsWith, $"LEFT({cell},LEN({q}))={q}"), 3 => (RuleKind.EndsWith, $"RIGHT({cell},LEN({q}))={q}"),
                _ => (RuleKind.ContainsText, $"NOT(ISERROR(SEARCH({q},{cell})))"),
        };
        return new ConditionalFormat(kind, default) { Text = text, Formulas = new[] { formula } };
    }

    private static string PeriodFormula(string period, string c) => period switch
    {
        "today" => $"FLOOR({c},1)=TODAY()", "yesterday" => $"FLOOR({c},1)=TODAY()-1", "tomorrow" => $"FLOOR({c},1)=TODAY()+1", "last7Days" => $"AND(TODAY()-FLOOR({c},1)<=6,FLOOR({c},1)<=TODAY())",
        "lastWeek" => $"AND(TODAY()-ROUNDDOWN({c},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({c},0)<(WEEKDAY(TODAY())+7))",
            "thisWeek" => $"AND(TODAY()-ROUNDDOWN({c},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({c},0)-TODAY()<=7-WEEKDAY(TODAY()))",
        "nextWeek" => $"AND(ROUNDDOWN({c},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({c},0)-TODAY()<(15-WEEKDAY(TODAY())))",
            "lastMonth" => $"AND(MONTH({c})=MONTH(EDATE(TODAY(),0-1)),YEAR({c})=YEAR(EDATE(TODAY(),0-1)))",
        "nextMonth" => $"AND(MONTH({c})=MONTH(EDATE(TODAY(),0+1)),YEAR({c})=YEAR(EDATE(TODAY(),0+1)))", _ => $"AND(MONTH({c})=MONTH(TODAY()),YEAR({c})=YEAR(TODAY()))",
    };

    private void OpenNewRule()
    {
        var origin = OriginOf(Selected);
        var cell = origin.ToString();
        var ops = Enum.GetValues<CompareOp>();
        var kind = FormFields.Combo([_l["cf.kind.value"], _l["cf.kind.formula"], _l["cf.kind.blank"], _l["cf.kind.filled"], _l["cf.kind.error"], _l["cf.kind.good"]], 0, 240);
        var op = FormFields.Combo(ops.Select(o => _l["op." + o]), 0, 240);
        TextBox one = FieldOf(), two = FieldOf();
        void Show() => (op.IsEnabled, one.IsEnabled, two.IsEnabled) = (kind.SelectedIndex == 0, kind.SelectedIndex <= 1, kind.SelectedIndex == 0 && op.SelectedIndex <= 1);
        kind.SelectionChanged += (_, _) => Show();
        op.SelectionChanged += (_, _) => Show();
        Show();
        ColorField ground = ColorOf(SheetColor.Rgb(0xFFEB9C), "color.none"), ink = ColorOf(SheetColor.None, "color.auto");
        ConditionalFormat? Made(IReadOnlyDictionary<string, object> v)
        {
            var typed = ((string)v["one"]).Trim();
            ConditionalFormat Of(RuleKind k, string formula) => new(k, default) { Formulas = new[] { formula } };
            return (int)v["kind"] switch
            {
                0 => (int)v["op"] <= 1 ? Comparison(ops[(int)v["op"]], origin, typed, (string)v["two"]) : Comparison(ops[(int)v["op"]], origin, typed),
                1 => typed.TrimStart('=').Length > 0 && Condition("=" + typed.TrimStart('='), origin) is { } f ? Of(RuleKind.Expression, f) : null,
                2 => Of(RuleKind.ContainsBlanks, $"LEN(TRIM({cell}))=0"), 3 => Of(RuleKind.NotContainsBlanks, $"LEN(TRIM({cell}))>0"), 4 => Of(RuleKind.ContainsErrors, $"ISERROR({cell})"),
                    _ => Of(RuleKind.NotContainsErrors, $"NOT(ISERROR({cell}))"),
            };
        }
        OpenForm(new FormSpec(_l["cf.new"],
        [
            Pick("kind", _l["cf.kind"], kind), Pick("op", _l["valid.op"], op), new FormCustom("one", _l["valid.first"], one, () => one.Text),
                new FormCustom("two", _l["valid.second"], two, () => two.Text), new FormNote(_l["cf.formula.note"]),
            Color("fill", "format.fill.color", ground), Color("ink", "format.color", ink), new FormCheck("bold", _l["format.bold"], false), new FormCheck("italic", _l["format.italic"], false),
        ], _l["ok"], v =>
        {
            SheetColor f = (SheetColor)v["fill"], i = (SheetColor)v["ink"];
            AddRule(Made(v)! with { Style = new DiffStyle { Fill = f.IsSet ? new CellFill { Pattern = FillPattern.Solid, Background = f } : null, FontColor = i, Bold = (bool)v["bold"] ? true
                : null, Italic = (bool)v["italic"] ? true : null } });
        })
        {
            Check = v => Made(v) is null ? _l["valid.bad"] : null,
        });
    }

    // ───────────── all rules of the sheet ─────────────

    /// <summary>The rules in their order: which cells they are for, which one wins, taking them away.</summary>
    private void OpenRules()
    {
        var sheet = Sheet!;
        var rules = ((IEnumerable<ConditionalFormat>)sheet.Rules).OrderBy(static r => r.Priority).ToList();
        if (rules.Count == 0)
        {
            Say("cf.manage.none");
            return;
        }
        var list = FormFields.List([], -1, 430, 190);
        var area = FieldOf(width: 300);
        var stop = new CheckBox { Content = _l["cf.stop"], Style = FilterPopup.CheckStyle(), Height = 24 };
        stop.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        var filling = false;
        string Where(ConditionalFormat r) => string.Join(ListSeparator + " ", ((IEnumerable<CellRange>)r.Ranges).Select(Short));
        void Fill(int select)
        {
            filling = true;
            list.Items.Clear();
            foreach (var r in rules) list.Items.Add($"{RuleText(r)}   ({Where(r)})");
            list.SelectedIndex = Math.Clamp(select, -1, rules.Count - 1);
            filling = false;
            Show();
        }
        void Show()
        {
            filling = true;
            var r = list.SelectedIndex >= 0 ? rules[list.SelectedIndex] : null;
            area.Text = r is null ? "" : Where(r);
            stop.IsChecked = r?.StopIfTrue == true;
            filling = false;
        }
        void Move(int by)
        {
            int i = list.SelectedIndex, to = i + by;
            if (i < 0 || to < 0 || to >= rules.Count) return;
            (rules[i], rules[to]) = (rules[to], rules[i]);
            Fill(to);
        }
        void Delete()
        {
            if (list.SelectedIndex is not (>= 0 and var i)) return;
            rules.RemoveAt(i);
            Fill(Math.Min(i, rules.Count - 1));
        }
        list.SelectionChanged += (_, _) =>
        {
            if (!filling) Show();
        };
        area.TextChanged += (_, _) =>
        {
            if (!filling && list.SelectedIndex >= 0 && AreaOf(area.Text) is { } a) rules[list.SelectedIndex] = rules[list.SelectedIndex] with { Ranges = a };
        };
        stop.Click += (_, _) =>
        {
            if (list.SelectedIndex >= 0) rules[list.SelectedIndex] = rules[list.SelectedIndex] with { StopIfTrue = stop.IsChecked == true };
        };
        var tools = new StackPanel { Orientation = Orientation.Horizontal };
        foreach (var (label, run) in new (string, Action)[] { ("cf.up", () => Move(-1)), ("cf.down", () => Move(1)), ("cf.delete", Delete) })
        {
            var b = Kit.Secondary(_l[label], run);
            b.Margin = new Thickness(0, 0, 8, 0);
            tools.Children.Add(b);
        }
        Fill(0);
        OpenForm(new FormSpec(_l["cf.manage"],
        [
            new FormNote(_l["cf.manage.note"]), new FormCustom("rules", "", list, () => rules.ToArray()) { Wide = true }, new FormCustom("tools", "", tools, static () => "") { Wide = true },
                new FormCustom("area", _l["cf.area"], area, () => area.Text), new FormCustom("stop", "", stop, static () => ""),
        ], _l["ok"], v => Try(() => Editor.SetRules(sheet, (ConditionalFormat[])v["rules"])))
        {
            Check = v => rules.Count > 0 && AreaOf((string)v["area"]) is null ? _l["error.name"] : null,
        });
    }

    /// <summary>What a rule says: "greater than 5", "contains “x”", "color scale".</summary>
    internal string RuleText(ConditionalFormat r)
    {
        // in a list formulas stand as for the first cell of their range
        var a = Selection!.Active;
        string F(int i) => i < r.Formulas.Count ? ShownCondition(References.Offset(r.Formulas[i], r.Origin.Row - a.Row, r.Origin.Column - a.Column), r.Origin) : "";
        return r.Kind switch
        {
            RuleKind.CellIs => $"{_l["op." + r.Operator]} {F(0)}" + (r.Operator is CompareOp.Between or CompareOp.NotBetween ? $" {_l["and"]} {F(1)}" : ""),
            RuleKind.Expression => _l["cf.kind.formula"] + ": " + F(0),
            RuleKind.ContainsText => $"{_l["cf.text.contains"]}: {r.Text}", RuleKind.NotContainsText => $"{_l["cf.text.not"]}: {r.Text}",
                RuleKind.BeginsWith => $"{_l["cf.text.begins"]}: {r.Text}", RuleKind.EndsWith => $"{_l["cf.text.ends"]}: {r.Text}",
            RuleKind.TimePeriod => _l["period." + r.TimePeriod], RuleKind.Top10 => $"{_l[r.Bottom ? "cf.lowest" : "cf.highest"]}: {r.Rank}{(r.Percent ? "%" : "")}",
                RuleKind.AboveAverage => _l[r.Below ? "cf.below" : "cf.above"], RuleKind.UniqueValues => _l["cf.unique"], RuleKind.DuplicateValues => _l["cf.duplicate"],
            RuleKind.ColorScale => _l["cf.scale"], RuleKind.DataBar => _l["cf.bar"], RuleKind.IconSet => _l["cf.icon"], RuleKind.ContainsBlanks => _l["cf.kind.blank"],
                RuleKind.NotContainsBlanks => _l["cf.kind.filled"], RuleKind.ContainsErrors => _l["cf.kind.error"], _ => _l["cf.kind.good"],
        };
    }
}
