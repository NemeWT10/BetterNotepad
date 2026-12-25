namespace BetterNotepad.Sheet.Wpf;

/// <summary>How the pane with the fields is divided.</summary>
public enum PivotPaneLayout { Stacked, SideBySide, FieldsOnly, AreasTwoByTwo, AreasInOneColumn }

/// <summary>What is remembered about working with pivot tables, shared by all workbooks; the app keeps it in its settings.</summary>
public sealed class PivotMemory
{
    /// <summary>The pane opens by itself with the first cell of a pivot table; closing it switches that off until it is asked for again.</summary>
    public bool ShowsPane { get; set; } = true;

    public PivotPaneLayout Layout { get; set; }

    public double PaneWidth { get; set; } = 288;

    /// <summary>The part of the height (or width) the list of fields takes.</summary>
    public double FieldsPart { get; set; } = 0.46;

    /// <summary>Clicking a value of a report while a formula is typed writes GETPIVOTDATA instead of the address.</summary>
    public bool WritesPivotFormulas { get; set; } = true;

    public event Action? Changed;

    internal void Raise() => Changed?.Invoke();
}
