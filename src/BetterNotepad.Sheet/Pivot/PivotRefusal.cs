namespace BetterNotepad.Sheet.Pivots;

/// <summary>Why something cannot be done with a pivot table; the app has a sentence for each.</summary>
public enum PivotRefusal
{
    /// <summary>Nothing would change.</summary>
    NothingToDo,
    /// <summary>The source has no rows below its header.</summary>
    SourceEmpty,
    /// <summary>A column of the source has no name (<see cref="PivotException.Range"/> = its header cell).</summary>
    SourceHeaderMissing,
    /// <summary>The range, table or name the pivot table reads from is not there any more.</summary>
    SourceGone,
    /// <summary>The source is another workbook, a database or a web address: this program opens no connections.</summary>
    SourceOutside,
    /// <summary>OLAP cube or the data model of Excel.</summary>
    DataModel,
    /// <summary>Several ranges put together by the old assistant: shown and kept, not refreshed.</summary>
    SourceConsolidated,
    /// <summary>The report would lie over other cells with content (<see cref="PivotException.Range"/>); allowed with <see cref="WorkbookEditor.PivotsMayCover"/>.</summary>
    CoversCells,
    /// <summary>The report would lie over another pivot table (<see cref="PivotException.Name"/>).</summary>
    CoversPivot,
    /// <summary>The report would lie over a table (<see cref="PivotException.Name"/>), or over merged cells or a part of an array formula.</summary>
    CoversTable,
    CoversMerged,
    CoversArray,
    /// <summary>The report would need more rows or columns than a sheet has.</summary>
    OutOfSheet,
    /// <summary>The sheet is protected and does not allow using pivot tables.</summary>
    SheetProtected,
    /// <summary>The name is empty, too long or has characters that are not allowed.</summary>
    NameInvalid,
    /// <summary>Another field, item or table has this name.</summary>
    NameTaken,
    /// <summary>These items cannot be grouped: they are not all numbers or dates, or too few are chosen.</summary>
    CannotGroup,
    /// <summary>The limits or the step of a group make no sense.</summary>
    GroupLimits,
    /// <summary>A field that is grouped cannot have calculated items, and the other way round.</summary>
    GroupAndCalculatedItem,
    /// <summary>The formula of a calculated field or item cannot be read, or names something that is not there.</summary>
    FormulaInvalid,
    /// <summary>A calculated field can only stand among the values.</summary>
    CalculatedFieldOnlyValue,
    /// <summary>With calculated items in the data no field can stand twice among the values or there and in another area, and theirs cannot be a page filter (<see cref="PivotException.Name"/> = the field).</summary>
    CalculatedItemPlace,
    /// <summary>Averages, deviations, variances and subtotals with functions of their own do not go together with calculated items (<see cref="PivotException.Name"/> = the value or field).</summary>
    CalculatedItemFunction,
    /// <summary>At least one item has to stay visible.</summary>
    LastItem,
    /// <summary>More different items than a report can show in this area.</summary>
    TooManyItems,
    /// <summary>The file was saved without the data behind the table: refresh it first.</summary>
    NoRecords,
    /// <summary>Counting different values needs the data model.</summary>
    NeedsDataModel,
    /// <summary>A timeline needs a field with only dates.</summary>
    NeedsDates,
    /// <summary>The description of the pivot table in the file is damaged; its cells are shown as they are.</summary>
    Damaged,
    /// <summary>The cell is no value of a pivot table, so there are no details to show.</summary>
    NoDetails,
    /// <summary>This cell of a report cannot be typed into.</summary>
    CellNotEditable,
}

/// <summary>An operation on a pivot table that is not possible; nothing was changed.</summary>
public sealed class PivotException(PivotRefusal reason, CellRange? range = null, string? name = null) : SheetEditException(EditError.Pivot, reason.ToString())
{
    public PivotRefusal Reason { get; } = reason;
    /// <summary>The cells in the way.</summary>
    public CellRange? Range { get; } = range;
    /// <summary>The thing in the way, or the word that was not understood.</summary>
    public string? Name { get; } = name;
}
