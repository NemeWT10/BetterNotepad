using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>
/// The print view of a workbook that is open in a <see cref="WorkbookView"/>: marks on the sheet and the <see cref="Panel"/> to put beside
/// it. Ends with <see cref="Dispose"/>; the settings are kept in the workbook then.
/// </summary>
public sealed class SheetPrintSession : IDisposable
{
    private readonly WorkbookView _view;
    private readonly PrintOverlay _overlay;

    /// <param name="title">Name of the job and, for a file not saved yet, of the PDF.</param>
    /// <param name="memory">Kept by the caller as long as the workbook is open: columns left out in the last print stay left out.</param>
    public SheetPrintSession(WorkbookView view, IPrinters printers, PrintLabels labels, string title, string? path = null, SheetPrintModel.Memory? memory = null, DrawingLabels? drawingLabels = null)
    {
        _view = view;
        if (!view.CommitEdit()) view.CancelEdit(); // a formula that cannot be read must not hold up printing
        Model = new SheetPrintModel(view.Book!, labels, view.Selection?.Ranges.ToArray() ?? [], title, path, memory, drawingLabels);
        Panel = new PrintPanel(Model, printers);
        _overlay = new PrintOverlay(Model, Panel) { Page = 0 };
        _overlay.PageWanted += p => Panel.Page = p;
        Panel.PageShown += Show;
        Model.Changed += _overlay.Refresh;
        view.SheetShown += OnSheetShown;
        view.Overlay = _overlay;
    }

    public SheetPrintModel Model { get; }

    /// <summary>Goes beside the view.</summary>
    public PrintPanel Panel { get; }

    internal PrintOverlay Overlay => _overlay;

    private void OnSheetShown()
    {
        if (_view.Sheet is { } s) Model.Sheet = s;
    }

    /// <summary>A page turned to in the panel is brought into view on the sheet.</summary>
    private void Show(int page)
    {
        _overlay.Page = page;
        if (Model.What is not "book" && Model.Plan is { } plan && page < plan.PageCount) _view.ShowRange(plan.CellsOf(page));
    }

    public void Dispose()
    {
        _view.SheetShown -= OnSheetShown;
        Model.Changed -= _overlay.Refresh;
        if (ReferenceEquals(_view.Overlay, _overlay)) _view.Overlay = null;
        Model.Keep();
        Panel.Dispose();
        Model.Dispose();
    }
}
