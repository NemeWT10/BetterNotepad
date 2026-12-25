using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Input;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf;
using SortKey = BetterNotepad.Sheet.SortKey;

namespace BetterNotepad.Office.Tests.Sheet.Behaviour;

/// <summary>One place that looks otherwise than in Excel after a step.</summary>
internal sealed record Difference(string File, int Number, string Step, string Place, string Excel, string Ours)
{
    public override string ToString() => $"{File}:{Number} [{Step.Replace('\t', ' ')}] {Place}\n      Excel: {Excel}\n      ours : {Ours}";
}

/// <summary>
/// Does in the view what Excel did step by step, and compares the sheets after each step with what was recorded there. The files hold the
/// steps ("> operation TAB arguments") and below each what changed: "+ place = content", "- place", "= answer", "! refused".
/// </summary>
internal sealed partial class StepRunner : IDisposable
{
    private readonly ViewHarness _h;
    private readonly string _name;
    private readonly bool _english;
    private bool _looks, _page;
    private readonly HashSet<string> _beside = [];

    public StepRunner(string name, bool english = false)
    {
        (_name, _english) = (name, english);
        _h = new ViewHarness(Workbook.New(english ? SheetCulture.English : SheetCulture.Polish), polish: !english);
        _h.View.ExcelLikeInput = true;
        Editor.RenameSheet(_h.Book.Sheets[0], "S1");
    }

    private WorkbookEditor Editor => _h.Book.Editor;
    private WorkbookView View => _h.View;
    public Workbook Book => _h.Book;

    public void Dispose() => _h.Dispose();

    /// <summary>All steps of a file; gives what differs and did not differ already before the step.</summary>
    public List<Difference> Run(IEnumerable<string> lines, Action<string>? afterStep = null)
    {
        var found = new List<Difference>();
        var excel = new SortedDictionary<string, string>(StringComparer.Ordinal);
        var known = new Dictionary<string, (string, string)>();
        string? step = null, answer = null, error = null;
        var number = 0;
        var quiet = false;
        foreach (var line in lines.Append("> end"))
        {
            if (line.StartsWith("+ ", StringComparison.Ordinal))
            {
                var at = line.IndexOf(" = ", StringComparison.Ordinal);
                excel[line[2..at]] = line[(at + 3)..];
            }
            else if (line.StartsWith("- ", StringComparison.Ordinal)) excel.Remove(line[2..]);
            else if (line.StartsWith("= ", StringComparison.Ordinal)) answer = line[2..];
            else if (line.StartsWith("! ", StringComparison.Ordinal)) error = line[2..];
            else if (line.StartsWith("> ", StringComparison.Ordinal))
            {
                if (step is not null) Do();
                (step, answer, error) = (line[2..], null, null);
                number++;
            }
        }
        return found;

        void Do()
        {
            var a = step!.Split('\t').Select(static x => x.Replace("\\n", "\n")).ToArray();
            if (a[0] == "quiet") quiet = a[1] == "1";
            else if (a[0] == "looks") _looks = a[1] == "1";
            else if (a[0] == "page") _page = a[1] == "1";
            else
            {
                string? ours, refused = null;
                _h.Messages.Clear();
                try
                {
                    ours = Step(a);
                    if (_h.Messages.Count > 0 && a[0] is not ("duplicates" or "replace")) refused = _h.Messages[^1];
                }
                catch (Exception e) when (e is SheetEditException or FormulaException)
                {
                    (ours, refused) = (null, e.Message);
                }
                if (error is null != refused is null) found.Add(new Difference(_name, number, step, "refused", error ?? "done", refused ?? "done"));
                else if (answer is not null && ours is not null && !Same(answer, ours)) found.Add(new Difference(_name, number, step, "answer", answer, ours));
                afterStep?.Invoke(step);
            }
            if (quiet) return;
            var now = State();
            var differs = new Dictionary<string, (string, string)>();
            var theirs = Rules(excel, told: true);
            now = Rules(now, told: false);
            foreach (var place in theirs.Keys.Union(now.Keys))
            {
                string x = theirs.GetValueOrDefault(place, ""), y = now.GetValueOrDefault(place, "");
                if (_english && x.EndsWith('"') && x.LastIndexOf("] \"", StringComparison.Ordinal) is > 0 and var shown) x = x[..(shown + 1)]; // the recording Excel shows its own language
                if (Same(x, y) || y.Length == 0 && _beside.Contains(place) && x.StartsWith(" [General] edges:", StringComparison.Ordinal) || x.Length == 0 && y.StartsWith(" [General] edges:", StringComparison.Ordinal)) continue;
                differs[place] = (x, y);
                if (!known.TryGetValue(place, out var old) || old != (x, y)) found.Add(new Difference(_name, number, step, place, x, y));
            }
            known = differs;
        }
    }

    /// <summary>
    /// Rules cell by cell: Excel cuts them into many when cells are copied and moved, here one rule gets more ranges. What counts is
    /// which conditions a cell has, in which order. Charts and the names of print areas are looked at elsewhere.
    /// </summary>
    private static SortedDictionary<string, string> Rules(SortedDictionary<string, string> state, bool told)
    {
        var next = new SortedDictionary<string, string>(StringComparer.Ordinal);
        var cells = new SortedDictionary<string, string>(StringComparer.Ordinal);
        foreach (var (place, content) in state.OrderBy(static p => p.Key.Contains("~rule ") ? int.Parse(p.Key[(p.Key.LastIndexOf(' ') + 1)..]) : 0))
        {
            if (place.Contains("Print_")) continue;
            if (place.Contains("~chart "))
            {
                var ends = content.LastIndexOf(" at ", StringComparison.Ordinal); // charts are put elsewhere there
                next[place] = ends < 0 ? content : content[..ends];
                continue;
            }
            if (!place.Contains("~rule "))
            {
                // formulas of checks are told in the language of Excel, lists with its separator
                next[place] = told && place.Contains("~check ") ? content.StartsWith("3/1 ", StringComparison.Ordinal) && content[4] != '=' ? content.Replace(';', ',') : content.IndexOf('=') is > 0 and var f ? content[..(f + 1)] + Local(content[(f + 1)..]) : content : content;
                continue;
            }
            var sheet = place[..place.IndexOf('~')];
            var space = content.IndexOf(' ');
            var ranges = content[..space].Split(',').Select(static r => CellRange.Parse(r)!.Value).ToArray();
            var origin = OriginOf(ranges);
            var parts = content[(space + 1)..].Split(" Formula");
            foreach (var r in ranges)
                for (var row = r.Top; row <= Math.Min(r.Bottom, r.Top + 50); row++)
                    for (var c = r.Left; c <= Math.Min(r.Right, r.Left + 50); c++)
                    {
                        var own = parts[0] + string.Concat(parts.Skip(1).Select(p => " F" + p[..3] + (p.Length > 3 ? References.Offset(told ? Local(p[3..]) : p[3..], row - origin.Row, c - origin.Column) : "")));
                        var at = $"{sheet}~rules of {new CellRef(row, c)}";
                        cells[at] = cells.TryGetValue(at, out var first) ? first + " / " + own : own;
                    }
        }
        foreach (var (at, content) in cells) next[at] = content;
        return next;
    }

    [GeneratedRegex(@"(?<![\w.])-?\d+(\.\d+)?(E[+-]?\d+)?(?![\w.])")]
    private static partial Regex Numbers();

    [GeneratedRegex(@"#REF![$A-Z0-9]+(:[$A-Z0-9]+)?")]
    private static partial Regex Gone();

    [GeneratedRegex(@"(?<![A-Z$])(\$?[A-Z]{1,3}\$?\d+):\1(?!\d)")]
    private static partial Regex Alone();

    [GeneratedRegex(@"'([\w.]+)'!")]
    private static partial Regex Quotes();

    [GeneratedRegex(@" ""#+""$")]
    private static partial Regex TooNarrow();

    /// <summary>Equal, apart from the last digits of a computed number; a column too narrow for its number is no difference.</summary>
    internal static bool Same(string excel, string ours)
    {
        if (excel == ours) return true;
        excel = excel.Replace("#ADR!", "#REF!");
        // a deleted sheet leaves #REF!A1 there and #REF! here; Excel quotes K and W, which mean rows and columns in its other notation
        if (Gone().Replace(excel, "#REF!") is var x0 && Alone().Replace(Quotes().Replace(x0, "$1!"), "$1") is var x1 && Alone().Replace(Quotes().Replace(ours, "$1!"), "$1") is var o1 && (x1 != excel || o1 != ours)) return Same(x1, o1);
        if (excel.EndsWith("] \"\"", StringComparison.Ordinal) && ours.LastIndexOf("] \"", StringComparison.Ordinal) is > 0 and var hidden) return Same(excel[..^3], ours[..(hidden + 1)]); // a hidden column shows nothing there
        if (TooNarrow().IsMatch(excel))
        {
            var cut = ours.LastIndexOf(" \"", StringComparison.Ordinal);
            return Same(TooNarrow().Replace(excel, ""), cut < 0 ? ours : ours[..cut]);
        }
        // General shows as many digits as there is room for
        if (excel.EndsWith('"') && excel.Contains("[General]") && ours.Contains("[General] \"") && excel.LastIndexOf(" \"", StringComparison.Ordinal) is var a && ours.LastIndexOf(" \"", StringComparison.Ordinal) is var b && a > 0 && b > 0
            && double.TryParse(excel[(a + 2)..^1].Replace(',', '.').Replace(" ", ""), CultureInfo.InvariantCulture, out var shown) && double.TryParse(ours[(b + 2)..^1].Replace(',', '.').Replace(" ", ""), CultureInfo.InvariantCulture, out var full)
            && Math.Abs(shown - full) <= 1e-3 * Math.Abs(full) && excel[a..] != ours[b..]) return Same(excel[..a], ours[..b]);
        if (Numbers().Replace(excel, "0") != Numbers().Replace(ours, "0")) return false;
        return Numbers().Matches(excel).Zip(Numbers().Matches(ours)).All(static m => m.First.Value == m.Second.Value
            || double.Parse(m.First.Value, CultureInfo.InvariantCulture) is var x && double.Parse(m.Second.Value, CultureInfo.InvariantCulture) is var y && Math.Abs(x - y) <= 1e-13 * Math.Max(Math.Abs(x), Math.Abs(y)) + 1e-300);
    }

    // ───────────── what the sheets look like ─────────────

    private static string Show(CellValue v) => v.Kind switch
    {
        ValueKind.Empty => "", ValueKind.Bool => v.Bool ? "TRUE" : "FALSE", ValueKind.Error => CellValue.ErrorText(v.Error, false), ValueKind.Number => v.Number.ToString("R", CultureInfo.InvariantCulture),
        _ => Quoted(v.Text),
    };

    private static string Quoted(string t) => "\"" + t.Replace("\\", "\\\\").Replace("\r", "").Replace("\n", "\\n").Replace("\t", "\\t") + "\"";

    private static string English(string formula, string? table = null) => FormulaText.ToDisplay(formula, FormulaLocale.English, table);

    private static string At(CellRange r) => r.IsSingle ? r.TopLeft.ToString() : r.ToString();

    private static string List(IEnumerable<CellRange> ranges) => string.Join(",", ranges.Select(At));

    private SortedDictionary<string, string> State()
    {
        var state = new SortedDictionary<string, string>(StringComparer.Ordinal);
        _beside.Clear();
        foreach (var s in Book.Sheets)
        {
            var name = s.Name;
            var used = s.FormattedRange ?? new CellRange(0, 0, 0, 0);
            if (_looks) used = used with { Top = Math.Max(0, used.Top - 1), Left = Math.Max(0, used.Left - 1), Bottom = used.Bottom + 1, Right = used.Right + 1 };
            List<string> hidden = [], levels = [];
            for (var r = used.Top; r <= used.Bottom; r++)
            {
                if (s.IsRowHidden(r)) hidden.Add($"{r + 1}");
                if (s.RowOutline(r) > 0) levels.Add($"{r + 1}:{s.RowOutline(r)}");
                for (var c = used.Left; c <= used.Right; c++)
                {
                    var v = s.Value(r, c);
                    var f = s.Formula(r, c);
                    // Excel shows an array formula in all its cells, a spilled one only in the first
                    if (v.IsEmpty && f is null && !_looks) continue;
                    var style = s.Style(r, c);
                    var look = $"[{CodeOf(style)}]";
                    if (_looks)
                    {
                        look += Looks(style, s, r, c);
                        if (v.IsEmpty && f is null && (look == "[General]" || style == CellStyle.Default)) // only a line of the cell beside it
                        {
                            if (look != "[General]") _beside.Add($"{name}!{new CellRef(r, c)}");
                            continue;
                        }
                    }
                    if (style.QuotePrefix) look += " prefix";
                    if (f is null && s.ArrayAt(r, c) is { } a && s.Formula(a.Top, a.Left) is { } array && !IsDynamic(s, a)) f = array;
                    state[$"{name}!{new CellRef(r, c)}"] = (f is null ? "" : "=" + English(f, s.TableAt(r, c)?.Name) + " -> ") + Show(v) + " " + look + (v.Kind == ValueKind.Number && !_english ? $" \"{s.Text(r, c).Text.Replace('\u00A0', ' ')}\"" : "");
                }
            }
            if (hidden.Count > 0) state[name + "~hidden rows"] = string.Join(",", hidden);
            if (levels.Count > 0) state[name + "~row levels"] = string.Join(",", levels);
            var columns = Enumerable.Range(used.Left, used.Columns).Where(s.IsColumnHidden).Select(CellRef.ColumnName).ToArray();
            if (columns.Length > 0) state[name + "~hidden columns"] = string.Join(",", columns);
            if (s.Merges.Count > 0) state[name + "~merged"] = string.Join(",", ((IEnumerable<CellRange>)s.Merges).Select(static m => m.ToString()).Order(StringComparer.InvariantCulture));
            foreach (var t in s.Tables) state[$"{name}~table {t.Name}"] = $"{t.Range} header:{t.HasHeader} totals:{t.HasTotals} columns:{string.Join('|', ((IEnumerable<TableColumn>)t.Columns).Select(static c => c.Name))}";
            if (s.Filter is { } filter) state[name + "~filter"] = At(filter.Range);
            var n = 0;
            foreach (var rule in ((IEnumerable<ConditionalFormat>)s.Rules).OrderBy(static r => r.Priority))
            {
                var text = $"{List(rule.Ranges)} type:{(rule.Kind == RuleKind.CellIs ? 1 : 2)} stop:{rule.StopIfTrue}";
                if (rule.Kind == RuleKind.CellIs) text += $" Operator:{(int)rule.Operator + 1}";
                for (var i = 0; i < rule.Formulas.Count; i++) text += $" Formula{i + 1}:={English(rule.Formulas[i])}";
                state[$"{name}~rule {++n}"] = text;
            }
            var checks = 0;
            foreach (var v in s.Protection is { Enabled: true } ? default : s.Validations) // Excel does not tell them on a protected sheet
                foreach (var r in v.Ranges)
                    for (var row = r.Top; row <= r.Bottom; row++)
                        for (var c = r.Left; c <= r.Right && checks++ < 200; c++)
                        {
                            var origin = OriginOf(v.Ranges);
                            string F(string? f) => f is null ? "" : f[0] == '"' ? f.Trim('"') : (double.TryParse(f, NumberStyles.Float, CultureInfo.InvariantCulture, out _) ? "" : "=") + English(References.Offset(f, row - origin.Row, c - origin.Column));
                            state[$"{name}~check {new CellRef(row, c)}"] = $"{(int)v.Kind}/{(int)v.Operator + 1} {F(v.Formula1)} {F(v.Formula2)}".Trim();
                        }
            var charts = 0;
            foreach (var d in s.Drawings)
                if (d.Kind == DrawingKind.Chart && d.Target is { } part) state[$"{name}~chart {++charts} series 1"] = Series(Book.ChartXml(part));
            foreach (var l in s.Hyperlinks) state[$"{name}~link {At(l.Range)}"] = $"{l.Target}#{l.Location}";
            foreach (var x in s.Notes) state[$"{name}~note {x.Cell}"] = Quoted(x.Text.Text);
            if (_page && s.PrintArea.Count > 0) state[name + "~print area"] = List(s.PrintArea);
            if (_page && s.PrintTitleRows is { } titles) state[name + "~print titles"] = $"${titles.First + 1}:${titles.Last + 1}";
        }
        state["~sheets"] = string.Join("|", Book.Sheets.Select(static s => s.Name + (s.Visibility == SheetVisibility.Visible ? "" : " (hidden)")));
        foreach (var x in Book.Names)
            if (!x.Hidden && !x.IsBuiltIn) state["~name " + (x.Sheet is null ? "" : ReferenceText.Prefix(null, x.Sheet.Name, null)) + x.Name] = "=" + English(x.Formula);
        return state;
    }

    /// <summary>What the first series of a chart reads, in the words of Excel's SERIES.</summary>
    private static string Series(string xml)
    {
        System.Xml.Linq.XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        if (System.Xml.Linq.XDocument.Parse(xml).Descendants(c + "ser").FirstOrDefault() is not { } series) return "";
        string Of(string child) => series.Element(c + child)?.Descendants(c + "f").FirstOrDefault()?.Value is { } f && !f.Contains("#REF!") ? f : "";
        return Of("val").Length == 0 ? "" : $"=SERIES({Of("tx")},{Of("cat")},{Of("val")},1)";
    }

    /// <summary>The regional formats have a name of their own in Excel, whatever the region writes.</summary>
    private string CodeOf(CellStyle s) => (s.BuiltInFormat ?? NumberFormats.MoneyId(s.NumberFormat)) switch
    {
        14 => "m/d/yyyy", 15 => "d-mmm-yy", 16 => "d-mmm", 17 => "mmm-yy", 18 => "h:mm AM/PM", 19 => "h:mm:ss AM/PM", 20 => "h:mm", 21 => "h:mm:ss", 22 => "m/d/yyyy h:mm",
        5 => "$#,##0_);($#,##0)", 6 => "$#,##0_);[Red]($#,##0)", 7 => "$#,##0.00_);($#,##0.00)", 8 => "$#,##0.00_);[Red]($#,##0.00)", _ => Book.Styles.CodeOf(s),
    };

    private static CellRef OriginOf(IEnumerable<CellRange> ranges) => new(ranges.Min(static r => r.Top), ranges.Min(static r => r.Left));

    private static bool IsDynamic(Worksheet s, CellRange a) => s.Store.TryGet(a.Top, a.Left, out var c) && c.Extra != 0 && s.Extras[c.Extra].Info is BetterNotepad.Sheet.Storage.ArrayFormula { Dynamic: true };

    private string Looks(CellStyle s, Worksheet sheet, int row, int column)
    {
        var look = "";
        static uint Bgr(Rgba c) => (uint)(c.B << 16 | c.G << 8 | c.R);
        if (s.Font.Bold) look += " bold";
        if (s.Font.Italic) look += " italic";
        if (s.Font.Underline != UnderlineKind.None) look += " under";
        if (Book.Palette.Resolve(s.Font.Color) is { } ink && Bgr(ink) != 0) look += $" ink:{Bgr(ink):X6}";
        if (s.Fill.Pattern != FillPattern.None) look += $" fill:{(Book.Palette.Resolve(s.Fill.Foreground) is { } f ? Bgr(f) : 0xFFFFFF):X6}";
        if (s.Alignment.Horizontal != HorizontalAlign.General) look += $" h:{s.Alignment.Horizontal switch { HorizontalAlign.Left => -4131, HorizontalAlign.Center => -4108, HorizontalAlign.Right => -4152, _ => (int)s.Alignment.Horizontal }}";
        if (s.Alignment.Wrap) look += " wrap";
        if (!s.Locked) look += " unlocked";
        // Excel names a line at both cells it runs between
        CellBorder Beside(int rows, int columns) => row + rows < 0 || column + columns < 0 ? CellStyle.Default.Border : sheet.Style(row + rows, column + columns).Border;
        var edges = (s.Border.Left.IsSet || Beside(0, -1).Right.IsSet ? "7" : "") + (s.Border.Top.IsSet || Beside(-1, 0).Bottom.IsSet ? "8" : "") + (s.Border.Bottom.IsSet || Beside(1, 0).Top.IsSet ? "9" : "") + (s.Border.Right.IsSet || Beside(0, 1).Left.IsSet ? "10" : "");
        return edges.Length > 0 ? look + " edges:" + edges : look;
    }

    // ───────────── the steps ─────────────

    private Worksheet Sheet => View.Sheet!;

    private (Worksheet Sheet, CellRange Range) Place(string address)
    {
        var at = address.LastIndexOf('!');
        return (at < 0 ? Sheet : Book.Sheet(address[..at])!, CellRange.Parse(address[(at + 1)..])!.Value);
    }

    /// <summary>Arrays, names, rules and checks take their formulas in the language of Excel, here Polish; it reads English functions of that name as unknown.</summary>
    private static string Local(string formula) => FormulaText.ToFile(formula, FormulaLocale.PolishDefault);

    private CellRange R(string address) => Place(address).Range;

    private SheetTable Table(string name) => Book.Table(name, out _)!;

    private static CellRange Rows(CellRange r) => new(r.Top, 0, r.Bottom, CellRef.MaxColumns - 1);

    private static CellRange Columns(CellRange r) => new(0, r.Left, CellRef.MaxRows - 1, r.Right);

    private void On(CellRange r) => View.Selection!.Select(r);

    private void OnSheet(string address)
    {
        var (s, r) = Place(address);
        View.ShowSheet(s);
        On(r);
    }

    private static uint Rgb(string hex) => 0xFF000000 | uint.Parse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture);

    private static double Number(string t) => double.Parse(t, NumberStyles.Float, CultureInfo.InvariantCulture);

    private string? Step(string[] a)
    {
        var s = Sheet;
        string Arg(int i) => i < a.Length ? a[i] : "";
        bool Flag(int i) => Arg(i) == "1";
        switch (a[0])
        {
            case "in" or "en":
                var into = R(a[1]);
                On(into);
                if (into.IsSingle) Editor.SetInput(s, into.Top, into.Left, a[2]);
                else if (WorkbookEditor.Shown(s, into) is { Count: > 0 } seen) Editor.SetInput(s, seen.ToArray(), seen[0].TopLeft, a[2]);
                return null;
            case "f" when Place(a[1]) is var (on, at) && !at.IsSingle || a[2][0] != '=': throw new InvalidOperationException("One formula for one cell.");
            case "f":
                var (fs, fr) = Place(a[1]);
                Editor.SetInput(fs, fr.Top, fr.Left, "=" + Book.FormulaForUser(FormulaText.ToFile(a[2][1..], FormulaLocale.English, (fs.TableAt(fr.Top, fr.Left) ?? (fr.Left > 0 ? fs.TableAt(fr.Top, fr.Left - 1) : null))?.Name, n => Book.Table(n, out _) is not null)));
                return null;
            case "array": Editor.SetArrayFormula(s, R(a[1]), Local(a[2][1..])); return null;
            case "number": Editor.SetValue(s, R(a[1]).Top, R(a[1]).Left, CellValue.Of(Number(a[2]))); return null;
            case "format": On(R(a[1])); View.SetNumberFormat(a[2]); return null;
            case "bold": Look(x => x with { Font = x.Font with { Bold = Flag(2) } }); return null;
            case "fill": Look(x => x with { Fill = CellFill.Solid(SheetColor.Rgb(Rgb(a[2]))) }); return null;
            case "ink": Look(x => x with { Font = x.Font with { Color = SheetColor.Rgb(Rgb(a[2])) } }); return null;
            case "wrap": Look(x => x with { Alignment = x.Alignment with { Wrap = Flag(2) } }); return null;
            case "halign": Look(x => x with { Alignment = x.Alignment with { Horizontal = a[2] switch { "-4131" => HorizontalAlign.Left, "-4108" => HorizontalAlign.Center, "-4152" => HorizontalAlign.Right, _ => HorizontalAlign.General } } }); return null;
            case "edges": On(R(a[1])); View.SetBorders(BorderEdges.Outline | BorderEdges.InsideHorizontal | BorderEdges.InsideVertical, new BorderLine(LineKind.Thin, SheetColor.Auto)); return null;
            case "unlock": Look(x => x with { Locked = false }); return null;
            case "clear":
                On(R(a[1]));
                if (a[2] == "contents") _h.Key(Key.Delete);
                else View.ClearSelected(a[2] switch { "all" => ClearParts.All, "formats" => ClearParts.Formats, "notes" => ClearParts.Notes, _ => ClearParts.Hyperlinks });
                return null;
            case "copy" or "cut":
                var home = s;
                OnSheet(a[1]);
                if (a[0] == "copy") View.Copy();
                else View.Cut();
                View.ShowSheet(home);
                OnSheet(a[2]);
                View.Paste();
                View.ShowSheet(home);
                return null;
            case "fillseries":
                var (from, to) = (R(a[1]), R(a[2]));
                if (a[3] == "0") View.DragFill(from, to.Top < from.Top || to.Left < from.Left ? to.TopLeft : new CellRef(to.Bottom, to.Right));
                else Editor.Fill(s, from, to, a[3] switch { "1" => FillMode.Copy, "2" => FillMode.Series, "3" => FillMode.FormatsOnly, "4" => FillMode.WithoutFormats, "5" => FillMode.Days, "6" => FillMode.Weekdays, "7" => FillMode.Months, "8" => FillMode.Years,
                    "9" => FillMode.Linear, _ => FillMode.Growth });
                return null;
            case "down" or "right" or "up" or "left": On(R(a[1])); View.Fill(Enum.Parse<FillDirection>(a[0], true)); return null;
            case "insert": On(R(a[1])); View.ShiftCells(insert: true, vertical: a[2] == "down"); return null;
            case "delete": On(R(a[1])); View.ShiftCells(insert: false, vertical: a[2] == "up"); return null;
            case "insertrows": On(Rows(R(a[1]))); View.InsertLines(true); return null;
            case "insertcolumns": On(Columns(R(a[1]))); View.InsertLines(false); return null;
            case "deleterows": On(Rows(R(a[1]))); View.DeleteLines(true); return null;
            case "deletecolumns": On(Columns(R(a[1]))); View.DeleteLines(false); return null;
            case "merge": On(R(a[1])); View.Merge(center: false, across: Flag(2)); return null;
            case "unmerge": On(R(a[1])); View.Unmerge(); return null;
            case "sort":
                var keys = new List<SortKey>();
                var byColumns = a[4] == "2";
                for (var i = 5; i + 2 < a.Length; i += 3)
                {
                    var on = a[i + 2];
                    var k = R(a[i]);
                    var key = new SortKey(byColumns ? k.Top : k.Left, a[i + 1] == "2");
                    keys.Add(on.StartsWith("fill:", StringComparison.Ordinal) ? key with { By = SortBy.CellColor, Color = SheetColor.Rgb(Rgb(on[5..])) } : on.StartsWith("ink:", StringComparison.Ordinal) ? key with { By = SortBy.FontColor, Color = SheetColor.Rgb(Rgb(on[4..])) }
                        : on.StartsWith("list:", StringComparison.Ordinal) ? key with { Order = on[5..].Split(';') } : key);
                }
                if (Editor.Sort(s, R(a[1]), keys, a[2] == "1", Flag(3), byColumns) is { Done: false }) throw new SheetEditException(EditError.MergedCells);
                return null;
            case "filter": Filter(s, R(a[1]), int.Parse(a[2]) - 1, Arg(3), Arg(4), Arg(5)); return null;
            case "filteron": On(R(a[1])); View.ToggleFilter(); return null;
            case "filteroff": if (s.Filter is not null) Editor.ToggleFilter(s, s.Filter.Range); return null;
            case "showall": Editor.ClearFilter(s); return null;
            case "refilter": Editor.ReapplyFilter(s); return null;
            case "duplicates": Editor.RemoveDuplicates(s, R(a[1]), [.. a[2].Split(',').Select(x => R(a[1]).Left + int.Parse(x) - 1)], a[3] == "1"); return null;
            case "split": Editor.TextToColumns(s, R(a[1]), (Flag(2) ? "\t" : "") + (Flag(3) ? ";" : "") + (Flag(4) ? "," : "") + (Flag(5) ? " " : "") + a[6], Flag(7)); return null;
            case "subtotal":
                var data = R(a[1]);
                View.AddSubtotals(s, data, data.Left + int.Parse(a[2]) - 1, 9, [.. a[4].Split(',').Select(x => data.Left + int.Parse(x) - 1)]);
                return null;
            case "replace": View.ReplaceIn(R(a[1]), a[2], a[3], whole: Flag(4), matchCase: Flag(5)); return null;
            case "group" or "ungroup": On(Rows(R(a[1]))); View.GroupSelected(a[0] == "group" ? 1 : -1); return null;
            case "hiderows" or "showrows": On(Rows(R(a[1]))); View.HideSelected(true, a[0] == "hiderows"); return null;
            case "hidecolumns" or "showcolumns": On(Columns(R(a[1]))); View.HideSelected(false, a[0] == "hidecolumns"); return null;
            case "table":
                var made = Editor.CreateTable(s, R(a[1]), Flag(3));
                Editor.RenameTable(s, made, a[2]);
                return null;
            case "totals": if (Table(a[1]).HasTotals != Flag(2)) Editor.SetTotalsRow(s, Table(a[1]), Flag(2)); return null;
            case "totalof": Editor.SetTotalsFunction(s, Table(a[1]), int.Parse(a[2]) - 1, a[3] switch { "1" => TotalsFunction.Sum, "2" => TotalsFunction.Average, "3" => TotalsFunction.Count, "4" => TotalsFunction.CountNumbers, "5" => TotalsFunction.Min, "6" => TotalsFunction.Max, _ => TotalsFunction.None }); return null;
            case "headers": Editor.SetHeaderRow(s, Table(a[1]), Flag(2)); return null;
            case "resize": Editor.ResizeTable(s, Table(a[1]), R(a[2])); return null;
            case "addrow" or "deleterow":
                var t = Table(a[1]);
                var row = Arg(2).Length > 0 ? t.Body.Top + int.Parse(a[2]) - 1 : t.Body.Bottom + 1;
                var line = t.Range with { Top = row, Bottom = row };
                if (a[0] == "deleterow") Editor.DeleteCells(s, line, up: true);
                else Editor.InsertCells(s, line, down: true);
                return null;
            case "addcolumn":
                var with = Table(a[1]);
                Editor.InsertCells(s, with.Range with { Left = with.Range.Left + int.Parse(a[2]) - 1, Right = with.Range.Left + int.Parse(a[2]) - 1 }, down: false);
                return null;
            case "unlist": Editor.TableToRange(s, Table(a[1])); return null;
            case "name": Editor.SetName(new DefinedName(a[1], Local(a[2][1..]))); return null;
            case "deletename": Editor.DeleteName(Book.Name(a[1])!); return null;
            case "rule":
                On(R(a[1]));
                View.AddRule(new ConditionalFormat(a[2] == "1" ? RuleKind.CellIs : RuleKind.Expression, default)
                {
                    Operator = a[2] == "1" ? (CompareOp)(int.Parse(a[3]) - 1) : default, Formulas = Seq<string>.Of(new[] { Arg(4), Arg(5) }.Where(static x => x.Length > 0).Select(static x => Local(x.TrimStart('=')))), StopIfTrue = Flag(7),
                    Style = new DiffStyle { Fill = new CellFill { Pattern = FillPattern.Solid, Background = SheetColor.Rgb(Rgb(a[6])) } },
                });
                // the object model puts a new rule behind the others, the user's commands before them
                Editor.SetRules(s, [.. ((IEnumerable<ConditionalFormat>)s.Rules).OrderBy(static r => r.Priority).Skip(1), ((IEnumerable<ConditionalFormat>)s.Rules).MinBy(static r => r.Priority)!]);
                return null;
            case "check":
                var kind = (ValidationKind)int.Parse(a[2]);
                string? Condition(string x) => x.Length == 0 ? null : x[0] == '=' ? Local(x[1..]) : kind == ValidationKind.List ? "\"" + x.Replace(';', ',') + "\"" : kind == ValidationKind.Date ? SheetDates.ToSerial(DateTime.Parse(x, CultureInfo.InvariantCulture), false).ToString(CultureInfo.InvariantCulture) : x;
                Editor.SetValidation(s, new DataValidation(kind, new[] { R(a[1]) }) { Operator = (CompareOp)(int.Parse(a[3]) - 1), Formula1 = Condition(a[4]), Formula2 = Condition(Arg(5)), ShowError = true, AllowBlank = true });
                return null;
            case "valid": return Editor.BrokenValidation(s, R(a[1]).Top, R(a[1]).Left, s.Value(R(a[1]).Top, R(a[1]).Left)) is null ? "True" : "False";
            case "link": Editor.SetHyperlink(s, new Hyperlink(R(a[1])) { Target = a[2], Display = Arg(4).Length > 0 ? a[4] : null }); return null;
            case "note": Editor.SetNote(s, R(a[1]).TopLeft, a[2]); return null;
            case "chart": On(R(a[1])); View.InsertChart("column.clustered"); return null;
            case "printarea": On(R(a[1])); View.SetPrintArea(); return null;
            case "printtitles": Editor.SetPrintTitles(s, (0, 0), null); return null;
            case "protect": Editor.SetProtection(s, new SheetProtection { Enabled = true, Objects = false, FormatCells = Flag(1), InsertRows = Flag(2), DeleteRows = Flag(3), Sort = Flag(4), AutoFilter = Flag(5) }); return null;
            case "unprotect": Editor.SetProtection(s, null); return null;
            case "sheet": View.ShowSheet(Book.Sheet(a[1])!); return null;
            case "addsheet": View.ShowSheet(Editor.AddSheet(Book.Sheets.Count, a[1])); return null;
            case "copysheet": View.ShowSheet(Editor.CopySheet(Book.Sheet(a[1])!, Book.Sheets.Count)); return null;
            case "movesheet": Editor.MoveSheet(Book.Sheet(a[1])!, int.Parse(a[2]) - 1); return null;
            case "renamesheet": Editor.RenameSheet(Book.Sheet(a[1])!, a[2]); return null;
            case "deletesheet": Editor.DeleteSheet(Book.Sheet(a[1])!); View.ShowSheet(Book.Sheets[0]); return null;
            case "text": return Quoted(s.Text(R(a[1]).Top, R(a[1]).Left).Text.Replace('\u00A0', ' '));
            case "shows": return Quoted(s.EditText(R(a[1]).Top, R(a[1]).Left));
            case "region": return At(WorkbookEditor.CurrentRegion(s, R(a[1]).Top, R(a[1]).Left));
            case "color": return Book.Look(s, R(a[1]).Top, R(a[1]).Left).Fill is { Pattern: FillPattern.Solid } fill && Book.Palette.Resolve(fill.Foreground) is { } c ? $"{c.B:X2}{c.G:X2}{c.R:X2}" : "none";
            case "goal":
                var (formula, changing) = (R(a[1]).TopLeft, R(a[3]).TopLeft);
                var reached = Editor.SeekGoal(s, formula, Number(a[2]), s, changing).Task.GetAwaiter().GetResult()!;
                Editor.SetValue(s, changing.Row, changing.Column, CellValue.Of(reached.Input));
                return null;
            case "flash": Editor.FillByExample(s, R(a[1]).TopLeft); return null;
            case "save" or "open" or "fits": return null;
        }
        throw new InvalidOperationException("Unknown step " + a[0]);

        void Look(Func<CellStyle, CellStyle> change)
        {
            On(R(a[1]));
            View.SetFormat(change);
        }
    }

    private void Filter(Worksheet s, CellRange range, int column, string first, string how, string second)
    {
        if (s.Filter is null) Editor.ToggleFilter(s, range);
        FilterCriteria? c = null;
        if (how is "3" or "4" or "5" or "6") c = new Top10Filter(Number(first), how is "5" or "6", how is "4" or "6");
        else if (how == "11") c = new DynamicFilter(first == "33" ? "aboveAverage" : "belowAverage");
        else if (how == "7") c = new ValueFilter(first.Trim('{', '}').Split(';'), false);
        else if (first.Length > 0)
        {
            var (op1, v1) = Read(first);
            c = second.Length > 0 && Read(second) is var (op2, v2) ? new CustomFilter(op1, v1, how != "2", op2, v2) : new CustomFilter(op1, v1);
        }
        Editor.SetFilterCriteria(s, null, column, c);

        static (CompareOp, string) Read(string t)
        {
            foreach (var (sign, op) in new[] { (">=", CompareOp.GreaterOrEqual), ("<=", CompareOp.LessOrEqual), ("<>", CompareOp.NotEqual), (">", CompareOp.Greater), ("<", CompareOp.Less), ("=", CompareOp.Equal) })
                if (t.StartsWith(sign, StringComparison.Ordinal)) return (op, t[sign.Length..]);
            return (CompareOp.Equal, t);
        }
    }
}
