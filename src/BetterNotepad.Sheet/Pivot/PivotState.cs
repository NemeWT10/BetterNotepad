namespace BetterNotepad.Sheet.Pivots;

/// <summary>A pivot table together with what its rows and columns on the sheet are.</summary>
internal sealed class PivotState(PivotTable table, PivotLines lines)
{
    public PivotTable Table { get; } = table;
    public PivotLines Lines { get; } = lines;
}

/// <summary>The rows and columns of a report, without its place.</summary>
internal sealed class PivotLines
{
    public required IReadOnlyList<PivotLine> Rows { get; init; }
    public required IReadOnlyList<PivotLine> Columns { get; init; }
    /// <summary>Rows above the first line with items, and the one of them the names of columns start in.</summary>
    public int HeaderRows { get; init; }
    public int FirstHeaderRow { get; init; }
    public int LabelColumns { get; init; }
    /// <summary>Rows and pairs of columns the page filters take.</summary>
    public int PageRows { get; init; }
    public int PageColumns { get; init; }

    /// <summary>What the style of the table has to know about its rows and columns.</summary>
    public static PivotLayout Look(PivotTable t, PivotLines l) => new()
    {
        StyleName = t.Style.Name, RowHeaders = t.Style.RowHeaders, ColumnHeaders = t.Style.ColumnHeaders, RowStripes = t.Style.RowStripes, ColumnStripes = t.Style.ColumnStripes, LastColumn = true,
        HeaderRows = l.HeaderRows, FirstHeaderRow = l.FirstHeaderRow, LabelColumns = l.LabelColumns, Rows = Look(l.Rows, t.RowFields.Count), Columns = Look(l.Columns, t.ColumnFields.Count),
        PageFields = t.PageFields.Count, PageFieldRows = l.PageRows,
        Buttons = t.Form == PivotForm.Compact && t.RowFields.Count > 1 && (t.RowFields[0] == PivotTable.Values || t.Fields[t.RowFields[0]] is { Compact: true, Outline: true }) && t.Options.ShowButtons,
    };

    private static PivotLookLine[] Look(IReadOnlyList<PivotLine> lines, int fields)
    {
        if (fields == 0) return [.. lines.Select(_ => new PivotLookLine(PivotLookKind.Data, 0))];
        return [.. lines.Select(l => l.Kind switch
        {
            PivotLineKind.GrandTotal => new PivotLookLine(PivotLookKind.Grand, 0), PivotLineKind.Blank => new PivotLookLine(PivotLookKind.Blank, l.Repeats), PivotLineKind.Subtotal => new PivotLookLine(PivotLookKind.Subtotal, l.Repeats),
            _ => new PivotLookLine(l.Level + 1 < fields ? PivotLookKind.Heading : PivotLookKind.Data, l.Repeats),
        })];
    }
}
