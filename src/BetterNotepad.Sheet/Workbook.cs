using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>
/// An Excel workbook. <see cref="Open"/> reads only its structure; sheets follow with <see cref="LoadAsync"/>. Editing goes through
/// <see cref="Editor"/> (with undo), saving writes only what changed. Not thread-safe except for reading while sheets load.
/// </summary>
public sealed partial class Workbook : ICellSource, IDisposable
{
    private readonly List<Worksheet> _sheets = [];

    /// <summary>The file's parts; <see cref="UseSaved"/> puts another package in its place.</summary>
    public OfficePackage Package { get; private set; }
    internal string MainPart { get; private set; } = "xl/workbook.xml";
    internal StringTable Strings { get; } = new();
    /// <summary>What of workbook.xml has to be written.</summary>
    internal ChangeKind Dirty { get; set; }

    private Workbook(OfficePackage package, SheetCulture culture)
    {
        Package = package;
        Culture = culture;
        Styles = new StyleTable(culture);
        Palette = new Palette(Theme.Default);
        Editor = new WorkbookEditor(this);
    }

    /// <summary>An empty workbook with one sheet, named in the language of the culture's terms.</summary>
    public static Workbook New(SheetCulture culture) => Open(Writing.NewWorkbook.Package(culture.PolishTerms ? "Arkusz1" : "Sheet1", culture.Name != "en-US"), culture);

    public SheetCulture Culture { get; }

    /// <summary>The paper of sheets that name none: A4 (9), or Letter (1) where inches are used.</summary>
    public int UsualPaper
    {
        get
        {
            try
            {
                return new System.Globalization.RegionInfo(Culture.Name).IsMetric ? 9 : 1;
            }
            catch (ArgumentException)
            {
                return 9; // a language without a country
            }
        }
    }

    public StyleTable Styles { get; }

    /// <summary>Resolves theme and palette colors.</summary>
    public Palette Palette { get; internal set; }

    public Theme Theme => Palette.Theme;

    /// <summary>Days count from 1904 (old Mac files).</summary>
    public bool Date1904 { get; internal set; }

    /// <summary>The sheets in the order of their tabs, hidden ones included.</summary>
    public IReadOnlyList<Worksheet> Sheets => _sheets;

    internal List<Worksheet> SheetList => _sheets;

    /// <summary>The sheet in front.</summary>
    public Worksheet Active { get; set; } = null!;

    public Seq<DefinedName> Names { get; internal set; }

    /// <summary>What happened to places since the file was read; the formulas of charts take it in when they are written.</summary>
    internal Seq<StructureChange> ChartChanges { get; set; }

    /// <summary>Calculation was switched to manual in the file.</summary>
    public bool ManualCalculation { get; internal set; }

    /// <summary>The lock of the workbook; null = the file says nothing of one.</summary>
    public WorkbookProtection? Protection { get; internal set; }

    /// <summary>The file asks for computing everything when it is opened.</summary>
    internal bool FullCalculationOnLoad { get; set; }

    /// <summary>With manual calculation Excel computes before it saves, unless the file says no.</summary>
    internal bool CalculateOnSave { get; set; } = true;

    internal volatile bool MissingResults;

    /// <summary>
    /// The file has formulas without results (written by a program that does not calculate), or asks for calculation. Then
    /// <see cref="WorkbookEditor.CalculateLoaded"/> has to be called once all sheets are loaded; until then those cells are empty.
    /// </summary>
    public bool NeedsCalculation => FullCalculationOnLoad || MissingResults;

    /// <summary>All edits, undo and redo.</summary>
    public WorkbookEditor Editor { get; }

    /// <summary>Computes the formulas; made when first needed.</summary>
    public IRecalculator Recalculator
    {
        get => _recalculator ??= new EngineRecalculator(this);
        set => _recalculator = value;
    }

    private IRecalculator? _recalculator;

    /// <summary>How the user writes formulas: SUMA(A1;B1) or SUM(A1,B1).</summary>
    public FormulaLocale FormulaLocale => _formulaLocale ??= FormulaLocale.For(Culture.PolishTerms, Culture.DecimalSeparator == ",");

    private FormulaLocale? _formulaLocale;

    /// <summary>A formula (without "=") in the user's language and separators. <paramref name="table"/>: the table it stands in, for the short [@Price].</summary>
    public string FormulaForUser(string formula, string? table = null) => FormulaText.ToDisplay(formula, FormulaLocale, table);

    /// <summary>Name of the file with its extension, without the folder, for formulas asking for it; the app sets it after opening and after "save as".</summary>
    public string FileName
    {
        get;
        set
        {
            if (field == value) return;
            field = value;
            Recalculator.Reset();
        }
    } = "";

    public ISheetMeasurer? Measurer { get; set; }

    /// <summary>
    /// Pixels of the widest digit of the normal font at 100 %: column widths are counted in it. A guess by the font's name until a
    /// view that can measure sets it.
    /// </summary>
    public int DigitWidth
    {
        get => _digit > 0 ? _digit : _digit = ColumnWidths.DigitOf(Styles.NormalFont);
        set => _digit = value;
    }

    private int _digit;

    /// <summary>After an edit, undo, redo or a finished loading. Loading raises it on a background thread.</summary>
    public event EventHandler<WorkbookChangedEventArgs>? Changed;

    internal void RaiseChanged(IReadOnlyList<SheetChange> changes, string action, bool undo, IReadOnlyList<(Worksheet, StructureShift)>? shifts = null) => Changed?.Invoke(this, new WorkbookChangedEventArgs(changes, action, undo, shifts));

    public int IndexOf(Worksheet sheet) => _sheets.IndexOf(sheet);

    public Worksheet? Sheet(string name) => SheetIndex(name) is >= 0 and var i ? _sheets[i] : null;

    /// <summary>A name visible from a sheet: the sheet's own before the workbook's.</summary>
    public DefinedName? Name(string name, Worksheet? from = null)
    {
        DefinedName? found = null;
        foreach (var n in Names)
        {
            if (!string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)) continue;
            if (n.Sheet is null) found ??= n;
            else if (n.Sheet == from) return n;
        }
        return found;
    }

    public SheetTable? Table(string name, out Worksheet? sheet)
    {
        foreach (var s in _sheets)
        {
            foreach (var t in s.Tables)
                if (string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    sheet = s;
                    return t;
                }
        }
        sheet = null;
        return null;
    }

    public void Dispose()
    {
        _cancel.Cancel();
        HoldStill();
        Package.Dispose();
    }

    /// <summary>Errors only newer versions of Excel know, by the number cells of the file point at them with.</summary>
    internal Dictionary<int, CellError> RichErrors => _richErrors ??= Reading.RichErrors.Read(Package, MainPart);

    private Dictionary<int, CellError>? _richErrors;

    // ───────────── for the formula engine ─────────────

    public int SheetIndex(string name)
    {
        for (var i = 0; i < _sheets.Count; i++)
            if (string.Equals(_sheets[i].Name, name, StringComparison.OrdinalIgnoreCase)) return i;
        return -1;
    }

    string ICellSource.SheetName(int sheet) => _sheets[sheet].Name;

    int ICellSource.SheetCount => _sheets.Count;

    CellValue ICellSource.Value(int sheet, int row, int column) => Full(sheet).Value(row, column);

    private Worksheet Full(int sheet)
    {
        var s = _sheets[sheet];
        s.WaitLoaded();
        return s;
    }

    void ICellSource.ForEach(int sheet, CellRange range, CellVisitor visit)
    {
        var s = Full(sheet);
        for (var row = s.Store.NextRow(range.Top); row >= 0 && row <= range.Bottom; row = s.Store.NextRow(row + 1))
        {
            var cells = s.Store.Row(row);
            for (var i = CellStore.LowerBound(cells, range.Left); i < cells.Length && cells[i].Column <= range.Right; i++)
                if (cells[i].Kind != CellKind.Blank) visit(row, cells[i].Column, s.ValueOf(cells[i]));
        }
    }

    CellRange? ICellSource.Used(int sheet) => Full(sheet).UsedRange;

    /// <summary>What the file remembers of other workbooks.</summary>
    internal LinkedBooks? Linked { get; set; }

    bool ICellSource.KnowsLinked(string book, string? sheet) => Linked?.Knows(book, sheet) == true;

    CellValue[,]? ICellSource.ReadLinked(string book, string? sheet, CellRange range) => Linked?.Read(book, sheet, range);

    bool ICellSource.IsSheetName(string name, int sheet) => (uint)sheet < (uint)_sheets.Count && Name(name, _sheets[sheet])?.Sheet is not null;

    string? ICellSource.DefinedName(string name, int fromSheet) => Name(name, (uint)fromSheet < (uint)_sheets.Count ? _sheets[fromSheet] : null)?.Formula;

    TableInfo? ICellSource.TableByName(string name) => Table(name, out var s) is { } t ? Info(t, s!.Index) : null;

    bool ICellSource.IsRowHidden(int sheet, int row, bool onlyByFilter)
    {
        var s = Full(sheet);
        var p = s.Store.Properties(row);
        return onlyByFilter ? p.Has(RowFlags.Hidden) && p.Has(RowFlags.Filtered) : p.Has(RowFlags.Hidden);
    }

    string? ICellSource.Formula(int sheet, int row, int column)
    {
        var s = Full(sheet);
        return s.Formula(row, column) ?? (s.Store.TryGet(row, column, out var c) && c.Extra != 0 ? TableFormula(s, c, row) : null);
    }

    void ICellSource.SetResult(int sheet, int row, int column, CellValue value) => Editor.TakeResult(_sheets[sheet], row, column, PrecisionAsShown ? AsShown(_sheets[sheet], row, column, value) : value);

    FormulaMode ICellSource.Mode(int sheet, int row, int column, out CellRange area)
    {
        var s = Full(sheet);
        if (s.Store.TryGet(row, column, out var c) && c.Extra != 0 && s.Extras[c.Extra].Info is ArrayFormula a)
        {
            area = a.At(row, column);
            return a.Dynamic ? FormulaMode.Dynamic : FormulaMode.Array;
        }
        area = new CellRange(row, column, row, column);
        return FormulaMode.Normal;
    }

    void ICellSource.ForEachFormula(FormulaVisitor visit)
    {
        for (var i = 0; i < _sheets.Count; i++)
        {
            var s = Full(i);
            for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1))
                foreach (var c in s.Store.Row(row))
                    if (c.Extra != 0 && (s.FormulaOf(c, row, c.Column) ?? TableFormula(s, c, row)) is { } f) visit(i, row, c.Column, f);
        }
    }

    bool ICellSource.ForEachTemplate(TemplateVisitor visit)
    {
        for (var i = 0; i < _sheets.Count; i++)
        {
            var s = Full(i);
            foreach (var chunk in s.Store.Chunks)
                for (var r = 0; r < chunk.RowCount; r++)
                    foreach (var c in chunk.CellsOf(r))
                    {
                        if (c.Extra == 0) continue;
                        var e = s.Extras[c.Extra];
                        var row = chunk.Start + r;
                        if (e.Formula is { } own) visit(i, row, c.Column, null, own, row, c.Column);
                        else if (e.Info is FormulaTemplate t) visit(i, row, c.Column, t, t.Text, t.Row, t.Column);
                        else if (TableFormula(s, c, row) is { } table) visit(i, row, c.Column, null, table, row, c.Column);
                    }
        }
        return true;
    }

    void ICellSource.ForEachFormulaIn(int sheet, CellRange range, FormulaVisitor visit)
    {
        var s = Full(sheet);
        for (var row = s.Store.NextRow(range.Top); row >= 0 && row <= range.Bottom; row = s.Store.NextRow(row + 1))
        {
            var cells = s.Store.Row(row);
            for (var i = CellStore.LowerBound(cells, range.Left); i < cells.Length && cells[i].Column <= range.Right; i++)
                if (cells[i].Extra != 0 && (s.FormulaOf(cells[i], row, cells[i].Column) ?? TableFormula(s, cells[i], row)) is { } f) visit(sheet, row, cells[i].Column, f);
        }
    }

    /// <summary>A what-if table is computed like an array formula, unless the file leaves these out.</summary>
    private string? TableFormula(Worksheet s, in Cell c, int row) => TablesByHand ? null : (s.Extras[c.Extra].Info as ArrayFormula)?.TableFormula(row, c.Column);

    /// <summary>"Automatic except for data tables" (a setting of the file).</summary>
    internal bool TablesByHand { get; set; }

    CellRef? ICellSource.ArrayAnchor(int sheet, int row, int column)
    {
        var s = Full(sheet);
        return s.ArrayAt(row, column) is { } a && (a.Top != row || a.Left != column) && !s.HasFormula(row, column) ? a.TopLeft : null;
    }

    /// <summary>Formulas that depend on themselves are computed over and over (a setting of the file).</summary>
    internal Iteration? IterationSetting { get; set; }

    /// <summary>The same two numbers whether formulas iterate or not: goal seeking stops by them.</summary>
    internal Iteration SeekLimits { get; set; } = new(100, 0.001);

    Iteration? ICellSource.Iteration => IterationSetting;

    /// <summary>"Set precision as displayed" (a setting of the file): results are kept as their cells show them.</summary>
    internal bool PrecisionAsShown { get; set; }

    private CellValue AsShown(Worksheet s, int row, int column, in CellValue v)
    {
        if (v.Kind == ValueKind.Number) return CellValue.Of(NumberFormats.Get(Styles.CodeOf(s.Style(row, column))).RoundAsShown(v.Number));
        if (v.Kind != ValueKind.Array) return v;
        var rounded = (CellValue[,])v.Array.Clone();
        for (var r = 0; r < rounded.GetLength(0); r++)
            for (var c = 0; c < rounded.GetLength(1); c++) rounded[r, c] = AsShown(s, row + r, column + c, rounded[r, c]);
        return CellValue.Of(rounded);
    }

    CellAppearance ICellSource.Look(int sheet, int row, int column)
    {
        var s = Full(sheet);
        var style = s.Style(row, column);
        var align = style.Alignment.Horizontal.ToString();
        return new CellAppearance(Styles.CodeOf(style), ColumnWidths.ToCharacters(s.ColumnPixels(column), DigitWidth), style.Locked, char.ToLowerInvariant(align[0]) + align[1..]);
    }

    bool ICellSource.HasOwnContent(int sheet, int row, int column)
    {
        var s = Full(sheet);
        if (!s.Store.TryGet(row, column, out var c)) return false;
        if (c.Extra != 0 && s.Extras[c.Extra].HasFormula) return true;
        return c.Kind != CellKind.Blank && s.ArrayAt(row, column) is null;
    }

    TableInfo? ICellSource.TableAt(int sheet, int row, int column) => _sheets[sheet].TableAt(row, column) is { } t ? Info(t, sheet) : null;

    private static TableInfo Info(SheetTable t, int sheet) => new(t.Name, sheet, t.Range, [.. ((IEnumerable<TableColumn>)t.Columns).Select(c => c.Name)], t.HasHeader, t.HasTotals);

    string? ICellSource.FormatNumber(double value, string format) => NumberFormats.Get(format).Format(value, Culture, Date1904) is { Overflow: false } shown ? shown.Text : null;
}
