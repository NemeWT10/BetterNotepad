namespace BetterNotepad.Sheet.Formulas;

/// <summary>
/// What the formula engine sees of a workbook. Implemented by the workbook (and by small fakes in tests); sheets by index in tab
/// order. The engine never keeps cell values: it asks, computes and hands results back through <see cref="SetResult"/>.
/// </summary>
public interface ICellSource
{
    /// <summary>Index of a sheet by name (case-insensitive), -1 when there is none.</summary>
    int SheetIndex(string name);

    string SheetName(int sheet);

    int SheetCount { get; }

    /// <summary>The value of a cell; for a formula cell its last result.</summary>
    CellValue Value(int sheet, int row, int column);

    /// <summary>Calls back for every non-empty cell inside the range, row by row (whole-column ranges stay cheap).</summary>
    void ForEach(int sheet, CellRange range, CellVisitor visit);

    /// <summary>The used area of a sheet; null when it is empty.</summary>
    CellRange? Used(int sheet);

    /// <summary>The text of a defined name visible from a sheet ("Sheet1!$A$1:$B$5", a constant or a formula), null when unknown.</summary>
    string? DefinedName(string name, int fromSheet);

    /// <summary>True when the file remembers cells of a sheet of another workbook ("[1]Rates!B2": book "[1]").</summary>
    bool KnowsLinked(string book, string? sheet) => false;

    /// <summary>The remembered cells, null when there are none; whole columns only as far as something is known.</summary>
    CellValue[,]? ReadLinked(string book, string? sheet, CellRange range) => null;

    /// <summary>True when the name seen from a sheet is the sheet's own and not one of the whole workbook.</summary>
    bool IsSheetName(string name, int sheet) => false;

    /// <summary>A table (ListObject) by name for structured references, null when unknown.</summary>
    TableInfo? TableByName(string name);

    /// <summary>True when the row is hidden (by hand or by a filter): SUBTOTAL and AGGREGATE skip them.</summary>
    bool IsRowHidden(int sheet, int row, bool onlyByFilter);

    /// <summary>The formula text of a cell without "=", in the file's (English) form; null when it holds none.</summary>
    string? Formula(int sheet, int row, int column);

    /// <summary>
    /// Takes a computed result. An array is the result of a dynamic or array formula: the values go into the cells from the formula's
    /// cell on (an array formula's result comes sized to its range) and cells the formula filled before and no longer does are emptied.
    /// A single value for a dynamic formula likewise empties what it had spilled. A cell the user has typed into since no longer counts
    /// as filled by the formula and keeps its content.
    /// </summary>
    void SetResult(int sheet, int row, int column, CellValue value);

    /// <summary>Dates count from 1904 instead of 1900.</summary>
    bool Date1904 { get; }

    /// <summary>All pivot tables can be read; otherwise GETPIVOTDATA in a file keeps the results Excel saved.</summary>
    bool HasReadablePivots => false;

    /// <summary>What GETPIVOTDATA gives for the pivot table over a cell.</summary>
    CellValue PivotValue(int sheet, int row, int column, string? value, CellValue[] pairs, string? words) => CellValue.Of(CellError.Ref);

    /// <summary>A number written with an Excel format code, as a cell would show it (TEXT, DOLLAR, FIXED…); null when the format cannot show it (a date before 1900).</summary>
    string? FormatNumber(double value, string format);

    /// <summary>
    /// How the formula of a cell behaves. <paramref name="area"/>: the range of an array formula, or the cells a dynamic formula currently fills.
    /// Typed formulas are dynamic; formulas of a file are dynamic only where the file says so.
    /// </summary>
    FormulaMode Mode(int sheet, int row, int column, out CellRange area)
    {
        area = new CellRange(row, column, row, column);
        return FormulaMode.Normal;
    }

    /// <summary>Every cell holding a formula. Cells filled by an array or spill from another cell are not formulas.</summary>
    void ForEachFormula(FormulaVisitor visit)
    {
        for (var s = 0; s < SheetCount; s++)
        {
            if (Used(s) is not { } used) continue;
            var sheet = s;
            var found = new List<(int, int)>();
            ForEach(sheet, used, (int r, int c, in CellValue _) =>
            {
                if (Formula(sheet, r, c) is not null) found.Add((r, c));
            });
            foreach (var (r, c) in found) visit(sheet, r, c, Formula(sheet, r, c)!);
        }
    }

    /// <summary>
    /// The same without writing out the text of formulas that were filled over many cells: each is given as the template it shares, with the
    /// cell the template's text stands for. False when the source does not know templates; then <see cref="ForEachFormula"/> is used.
    /// </summary>
    bool ForEachTemplate(TemplateVisitor visit) => false;

    /// <summary>
    /// Every cell holding a formula inside a range, also formulas not computed yet. Worth implementing: without it large ranges are found
    /// through <see cref="ForEach"/>, which may leave out formulas without a value.
    /// </summary>
    void ForEachFormulaIn(int sheet, CellRange range, FormulaVisitor visit)
    {
        if (Used(sheet) is not { } used || !used.Intersects(range)) return;
        range = new CellRange(Math.Max(range.Top, used.Top), Math.Max(range.Left, used.Left), Math.Min(range.Bottom, used.Bottom), Math.Min(range.Right, used.Right));
        if ((long)range.Rows * range.Columns <= 1_000_000)
        {
            for (var r = range.Top; r <= range.Bottom; r++)
                for (var c = range.Left; c <= range.Right; c++)
                    if (Formula(sheet, r, c) is { } text) visit(sheet, r, c, text);
            return;
        }
        var found = new List<(int, int)>();
        ForEach(sheet, range, (int r, int c, in CellValue _) =>
        {
            if (Formula(sheet, r, c) is not null) found.Add((r, c));
        });
        foreach (var (r, c) in found) visit(sheet, r, c, Formula(sheet, r, c)!);
    }

    /// <summary>The workbook's setting for formulas that depend on themselves; null when it does not iterate (Excel's default).</summary>
    Iteration? Iteration => null;

    /// <summary>What CELL tells about the look of a cell.</summary>
    CellAppearance Look(int sheet, int row, int column) => CellAppearance.Default;

    /// <summary>True when the cell holds something of its own, which a spill may not cover.</summary>
    bool HasOwnContent(int sheet, int row, int column) => Formula(sheet, row, column) is not null || !Value(sheet, row, column).IsEmpty;

    /// <summary>The formula cell whose array or spill fills this cell; null for a cell with content of its own and for the formula cell itself.</summary>
    CellRef? ArrayAnchor(int sheet, int row, int column) => null;

    /// <summary>The table covering a cell, for structured references written without the table's name.</summary>
    TableInfo? TableAt(int sheet, int row, int column) => null;
}

/// <summary>How often a circle of formulas is computed at most, and the change below which it stops.</summary>
public readonly record struct Iteration(int MaxCount, double MaxChange);

/// <summary>The look of a cell as CELL reports it: column width in characters, horizontal alignment as in files ("left", "general"…).</summary>
public sealed record CellAppearance(string NumberFormat, double ColumnWidth, bool Locked, string Alignment)
{
    public static CellAppearance Default { get; } = new("General", 8.43, true, "general");
}

public enum FormulaMode : byte
{
    /// <summary>One result; a range where one value is wanted means the cell in the formula's row or column.</summary>
    Normal,
    /// <summary>Entered with Ctrl+Shift+Enter: one result shared over a fixed range.</summary>
    Array,
    /// <summary>A result of any size spills into the cells below and to the right.</summary>
    Dynamic,
}

public delegate void FormulaVisitor(int sheet, int row, int column, string formula);

/// <param name="template">The same object for all cells sharing the formula; null = the formula of this cell alone.</param>
/// <param name="text">The formula as it reads in the template's own cell.</param>
public delegate void TemplateVisitor(int sheet, int row, int column, object? template, string text, int templateRow, int templateColumn);

public delegate void CellVisitor(int row, int column, in CellValue value);

/// <summary>A table on a sheet: its whole range with header and totals rows.</summary>
public sealed record TableInfo(string Name, int Sheet, CellRange Range, IReadOnlyList<string> Columns, bool HasHeader, bool HasTotals);
