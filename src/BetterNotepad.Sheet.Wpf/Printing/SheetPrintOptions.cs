namespace BetterNotepad.Sheet.Wpf.Printing;

public enum PrintWhat : byte
{
    /// <summary>One sheet: its print area, else everything on it.</summary>
    Sheet,
    /// <summary>Only the cells in <see cref="SheetPrintOptions.Selection"/>; every range starts a page.</summary>
    Selection,
    /// <summary>All visible sheets.</summary>
    Workbook,
}

/// <summary>What to print of a workbook, and what the codes of headers and footers stand for.</summary>
public sealed record SheetPrintOptions
{
    public PrintWhat What { get; init; } = PrintWhat.Sheet;

    /// <summary>For <see cref="PrintWhat.Sheet"/> and <see cref="PrintWhat.Selection"/>; null = the sheet in front.</summary>
    public Worksheet? Sheet { get; init; }

    public IReadOnlyList<CellRange> Selection { get; init; } = [];

    /// <summary>Settings to use instead of those in the workbook (what the print view shows and has not saved yet); null = the sheet's own.</summary>
    public Func<Worksheet, PrintSetup?>? Setups { get; init; }

    /// <summary>What is known about sheets already; null = found out anew.</summary>
    public Func<Worksheet, PrintSource?>? Sources { get; init; }

    /// <summary>Draws pictures, shapes and charts; null = one made for this print.</summary>
    internal Office.Wpf.IDrawingFactory? Drawings { get; init; }

    /// <summary>The file's name with its extension (&amp;F) and its folder (&amp;Z, as Excel with a backslash at the end).</summary>
    public string FileName { get; init; } = "";
    public string Folder { get; init; } = "";

    /// <summary>For &amp;D and &amp;T.</summary>
    public DateTime Now { get; init; } = DateTime.Now;
}
