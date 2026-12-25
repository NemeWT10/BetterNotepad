using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>What a protected sheet lets through: contents of cells that are not locked, and what its protection allows by name.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>The protected sheet whose locked cells must not get other contents now.</summary>
    private Worksheet? _guarded;

    /// <summary>Sheets of a locked workbook stay as they are, also when another command (details of a pivot table) would make one.</summary>
    private void GuardStructure(string action)
    {
        if (_book.Protection is { Structure: true } && action is "Edit.AddSheet" or "Edit.CopySheet" or "Edit.DeleteSheet" or "Edit.RenameSheet" or "Edit.MoveSheet" or "Edit.HideSheet" or "Edit.ShowSheet" or "Edit.TabColor") throw new SheetEditException(EditError.Structure);
    }

    /// <summary>Called before an edit of a sheet begins; the contents themselves are watched in <see cref="Watch"/>.</summary>
    private void Guard(string action, Worksheet? s)
    {
        _guarded = null;
        if (s?.Protection is not { Enabled: true } p) return;
        var allowed = action switch
        {
            "Edit.Typing" or "Edit.Clear" or "Edit.Paste" or "Edit.Fill" or "Edit.Move" or "Edit.KeepAsTyped" or "Edit.TakeLikeExcel" or "Edit.ConvertToNumbers" or "Edit.TextToColumns" or "Edit.ArrayFormula" or "Edit.GoalSeek" or "Edit.AutoSum" or "Edit.Replace" => true,
            "Edit.Sort" => p.Sort,
            "Edit.Filter" or "Edit.ClearFilter" => p.AutoFilter,
            "Edit.InsertRows" => p.InsertRows, "Edit.InsertColumns" => p.InsertColumns,
            "Edit.DeleteRows" => p.DeleteRows, "Edit.DeleteColumns" => p.DeleteColumns,
            "Edit.RowHeight" or "Edit.FitRows" or "Edit.HideRows" or "Edit.ShowRows" => p.FormatRows,
            "Edit.ColumnWidth" or "Edit.FitColumns" or "Edit.HideColumns" or "Edit.ShowColumns" => p.FormatColumns,
            "Edit.Hyperlink" or "Edit.RemoveHyperlink" => p.InsertHyperlinks,
            "Edit.Format" or "Edit.Bold" or "Edit.Italic" or "Edit.Underline" or "Edit.Strike" or "Edit.Wrap" or "Edit.Align" or "Edit.Indent" or "Edit.NumberFormat" or "Edit.Style" or "Edit.Borders" or "Edit.Rule" or "Edit.Rules" or "Edit.ClearRules" => p.FormatCells,
            // the view knows which objects are locked; a page and the sheet's own look are not protected
            "Edit.Picture" or "Edit.Chart" or "Edit.Shape" or "Edit.MoveDrawing" or "Edit.Description" or "Edit.DeleteDrawing" or "Edit.OrderDrawing" or "Edit.ReplacePicture" or "Edit.Object" or "Edit.ShapeText" => true,
            "Edit.Note" or "Edit.DeleteNote" or "Edit.Comment" or "Edit.Reply" or "Edit.DeleteComment" or "Edit.CommentDone" or "Edit.CommentReopen" => p.Objects,
            "Edit.PageSetup" or "Edit.PageBreaks" or "Edit.PrintArea" or "Edit.PrintTitles" or "Edit.Freeze" or "Edit.View" or "Edit.Protection" or "Edit.TabColor" or "Edit.RenameSheet" or "Edit.DeleteSheet" or "Edit.CopySheet" => true,
            // of the workbook, not of the sheet
            "Edit.AddSheet" or "Edit.MoveSheet" or "Edit.HideSheet" or "Edit.ShowSheet" or "Edit.Name" or "Edit.DeleteName" or "Edit.CreateStyle" or "Edit.ChangeStyle" or "Edit.RenameStyle" or "Edit.DeleteStyle" or "Edit.CalculationMode" or "Edit.Recalculate" or "Edit.WorkbookProtection" => true,
            _ when action.StartsWith("Edit.Pivot", StringComparison.Ordinal) || action.StartsWith("Edit.Slicer", StringComparison.Ordinal) => p.PivotTables,
            _ => false,
        };
        if (!allowed) throw new SheetEditException(EditError.Protected);
        _guarded = s;
    }

    /// <summary>A cell is about to get other contents: a locked one on a protected sheet keeps what it has.</summary>
    private void Watch(Worksheet s, int style)
    {
        if (_guarded == s && _book.Styles[style].Locked) throw new SheetEditException(EditError.Protected);
    }

    /// <summary>A protected sheet whose formats are not to be changed.</summary>
    private static void KeepLooks(Worksheet s)
    {
        if (s.Protection is { Enabled: true, FormatCells: false }) throw new SheetEditException(EditError.Protected);
    }

    /// <summary>Cells that are moved away or covered: none of them may be locked, empty ones included.</summary>
    private void KeepLocked(Worksheet s, CellRange area)
    {
        if (s.Protection is not { Enabled: true }) return;
        area = Limit(s, area);
        for (var row = area.Top; row <= area.Bottom; row++)
            for (var column = area.Left; column <= area.Right; column++)
                if (_book.Styles[CellAt(s, row, column).Style].Locked) throw new SheetEditException(EditError.Protected);
    }

    /// <summary>Rows and columns go only when nothing in them is locked.</summary>
    private void WatchArea(Worksheet s, CellRange area)
    {
        if (_guarded != s) return;
        for (var row = area.Top; row <= area.Bottom; row++)
        {
            if (_book.Styles[DefaultStyle(s, row, area.Left)].Locked) throw new SheetEditException(EditError.Protected);
            foreach (var c in s.Store.Row(row))
                if (c.Column >= area.Left && c.Column <= area.Right) Watch(s, c.Style);
        }
    }
}
