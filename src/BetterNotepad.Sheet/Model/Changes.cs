namespace BetterNotepad.Sheet;

[Flags]
public enum ChangeKind
{
    None = 0,
    /// <summary>Values or formulas, typed or recalculated.</summary>
    Values = 1,
    Formats = 2,
    /// <summary>Row heights, hidden rows, row outline.</summary>
    Rows = 4,
    Columns = 8,
    /// <summary>Cells went to other places (rows, columns or cells inserted, deleted): everything may have moved.</summary>
    Structure = 16,
    Merges = 32,
    Rules = 64,
    Validations = 128,
    Hyperlinks = 256,
    Notes = 512,
    Drawings = 1024,
    Tables = 2048,
    Filter = 4096,
    /// <summary>Zoom, frozen panes, grid lines, selection stored in the sheet.</summary>
    View = 8192,
    Page = 1 << 14,
    Protection = 1 << 15,
    Sparklines = 1 << 16,
    /// <summary>Name, color, visibility, order; sheets added or deleted.</summary>
    Sheets = 1 << 17,
    Names = 1 << 18,
    /// <summary>A sheet finished loading.</summary>
    Loaded = 1 << 19,
    /// <summary>Named styles, and with them what the numbers of cell formats stand for: anything kept by <see cref="Worksheet.StyleId"/> is out of date.</summary>
    Styles = 1 << 20,
    /// <summary>Whether formulas are computed by themselves.</summary>
    Calculation = 1 << 21,
    /// <summary>A pivot table was made, changed, refreshed, moved or deleted.</summary>
    Pivots = 1 << 22,
    /// <summary>Slicers and timelines: their look, what is chosen, what they are connected with.</summary>
    Slicers = 1 << 23,
}

/// <summary>What changed on a sheet and where (all cells when the place is not known).</summary>
public readonly record struct SheetChange(Worksheet Sheet, ChangeKind Kind, CellRange Range);

/// <summary>Raised once after every edit, undo or redo, when everything is recalculated and in place.</summary>
public sealed class WorkbookChangedEventArgs(IReadOnlyList<SheetChange> changes, string action, bool isUndo, IReadOnlyList<(Worksheet Sheet, StructureShift Shift)>? shifts = null) : EventArgs
{
    public IReadOnlyList<SheetChange> Changes { get; } = changes;

    /// <summary>
    /// Rows, columns and cells that were put in or taken out, in the order it happened (for an undo the way back): whoever remembers
    /// a place takes it through <see cref="StructureShift.Map(CellRange)"/> of each one for the sheet.
    /// </summary>
    public IReadOnlyList<(Worksheet Sheet, StructureShift Shift)> Shifts { get; } = shifts ?? [];

    /// <summary>What was done, a key for the app's texts ("Edit.Typing", "Edit.InsertRows").</summary>
    public string Action { get; } = action;

    public bool IsUndo { get; } = isUndo;

    /// <summary>All kinds together.</summary>
    public ChangeKind Kinds
    {
        get
        {
            var k = ChangeKind.None;
            foreach (var c in Changes) k |= c.Kind;
            return k;
        }
    }
}

/// <summary>How far reading a sheet is. Rows above <see cref="RowsReady"/> can be shown already.</summary>
public readonly record struct LoadProgress(Worksheet Sheet, int RowsReady, bool Finished);

public enum LoadState : byte { NotLoaded, Loading, Ready, Failed }

/// <summary>
/// Computes formulas. The workbook calls it after edits; results come back through <see cref="Formulas.ICellSource.SetResult"/>.
/// The workbook makes one with <see cref="Formulas.CalcEngine"/> when the first is needed; setting another is for tests.
/// </summary>
public interface IRecalculator
{
    /// <summary>Values or formulas of these cells changed: everything that depends on them (and changed formulas themselves, and volatile functions) is computed again.</summary>
    void Recalculate(IReadOnlyList<(int Sheet, CellRange Range)> changed);

    /// <summary>Formulas moved or were rewritten (rows inserted, sheets renamed, names changed): what is known about dependencies is out of date.</summary>
    void Reset();

    /// <summary>Everything is computed anew (F9).</summary>
    void RecalculateAll();

    /// <summary>
    /// Computes a formula that is not in a cell (a rule, a validation, a name). It is written for <paramref name="origin"/> and meant for
    /// <paramref name="at"/>: relative references move along.
    /// </summary>
    CellValue Evaluate(string formula, int sheet, CellRef origin, CellRef at, bool asArray = false);
}

/// <summary>Measures content with real fonts for automatic row heights and column widths; the view gives one.</summary>
public interface ISheetMeasurer
{
    /// <summary>Height a row needs for its content, in points; the default height for an empty one.</summary>
    double RowHeight(Worksheet sheet, int row);

    /// <summary>Width in pixels (at 100 %) the texts of a column need inside the rows, without cell padding; 0 when it is empty.</summary>
    double ColumnWidth(Worksheet sheet, int column, int fromRow, int toRow);
}

public enum EditError
{
    /// <summary>Part of an array formula cannot be changed.</summary>
    ArrayPart,
    /// <summary>The operation would cut through merged cells.</summary>
    MergedCells,
    /// <summary>Cells with content would leave the sheet.</summary>
    OutOfSheet,
    /// <summary>The operation would cut through a table, or tables would overlap.</summary>
    Table,
    /// <summary>The operation would change a part of a pivot table.</summary>
    Pivot,
    /// <summary>The cell has a note already, and only one of note and conversation is possible.</summary>
    HasNote,
    /// <summary>The cell has a conversation already.</summary>
    HasComment,
    /// <summary>The sheet is protected, and this cell or kind of change with it.</summary>
    Protected,
    /// <summary>The structure of the workbook is locked: its sheets stay as they are.</summary>
    Structure,
    InvalidName, NameTaken, LastVisibleSheet, InvalidFormula, NothingToDo, NotLoaded,
}

/// <summary>An edit that is not possible; the app shows the reason in the user's language.</summary>
public class SheetEditException(EditError error, string? message = null) : InvalidOperationException(message ?? error.ToString())
{
    public EditError Error { get; } = error;
}
