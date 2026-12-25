using System.IO;
using System.Windows;
using System.Windows.Media.Imaging;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Imaging;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Printing;
using BetterNotepad.UI;

namespace BetterNotepad.Modules.Sheet;

/// <summary>An Excel tab: the ribbon, formula bar, grid and sheet tabs.</summary>
internal sealed class SheetTabContent : RibbonedContent
{
    /// <summary>The app's commands in the words of the ribbon; "sheet.app.*" are the ones the ribbon has no button for.</summary>
    private static readonly RibbonKindInfo Kind = new(DocumentKind.Sheet, () => SheetRibbon.Definition, new Dictionary<string, (string Id, object? Value)>(StringComparer.Ordinal)
    {
        [OfficeCommandIds.Undo] = ("sheet.undo", null), [OfficeCommandIds.Redo] = ("sheet.redo", null), [OfficeCommandIds.Cut] = ("sheet.cut", null), [OfficeCommandIds.Copy] = ("sheet.copy", null),
        [OfficeCommandIds.Paste] = ("sheet.paste", null), [OfficeCommandIds.PasteText] = ("sheet.paste.values", null), [OfficeCommandIds.SelectAll] = ("sheet.app.selectAll", null),
        [OfficeCommandIds.Find] = ("sheet.find", null), [OfficeCommandIds.Replace] = ("sheet.replace", null), [OfficeCommandIds.FindNext] = ("sheet.app.findNext", null), [OfficeCommandIds.FindPrevious] = ("sheet.app.findPrevious", null),
        [OfficeCommandIds.GoTo] = ("sheet.goto", null),
        [OfficeCommandIds.Bold] = ("sheet.bold", null), [OfficeCommandIds.Italic] = ("sheet.italic", null), [OfficeCommandIds.Underline] = ("sheet.underline", null), [OfficeCommandIds.Strikethrough] = ("sheet.strike", null),
        [OfficeCommandIds.FontGrow] = ("sheet.font.grow", null), [OfficeCommandIds.FontShrink] = ("sheet.font.shrink", null), [OfficeCommandIds.CopyFormat] = ("sheet.painter", null),
        [OfficeCommandIds.ClearFormat] = ("sheet.clear.formats", null), [OfficeCommandIds.Link] = ("sheet.link", null), [OfficeCommandIds.Comment] = ("sheet.comment.new", null), [OfficeCommandIds.Picture] = ("sheet.picture", null), [OfficeCommandIds.Spelling] = ("sheet.spelling", null),
        [OfficeCommandIds.FormatCells] = ("sheet.format.cells", null), [OfficeCommandIds.EditCell] = ("sheet.app.edit", null), [OfficeCommandIds.FillDown] = ("sheet.fill.down", null), [OfficeCommandIds.FillRight] = ("sheet.fill.right", null),
        [OfficeCommandIds.AutoSum] = ("sheet.sum", null), [OfficeCommandIds.InsertFunction] = ("sheet.fn.insert", null), [OfficeCommandIds.Filter] = ("sheet.filter", null),
        [OfficeCommandIds.SortAscending] = ("sheet.sort.asc", null), [OfficeCommandIds.SortDescending] = ("sheet.sort.desc", null), [OfficeCommandIds.InsertDate] = ("sheet.app.date", null), [OfficeCommandIds.InsertTime] = ("sheet.app.time", null),
        [OfficeCommandIds.FormatGeneral] = ("sheet.numfmt", "general"), [OfficeCommandIds.FormatNumber] = ("sheet.numfmt", "number"), [OfficeCommandIds.FormatTime] = ("sheet.numfmt", "time"),
        [OfficeCommandIds.FormatDate] = ("sheet.numfmt", "date"), [OfficeCommandIds.FormatCurrency] = ("sheet.numfmt", "currency"), [OfficeCommandIds.FormatPercent] = ("sheet.numfmt", "percent"),
        [OfficeCommandIds.FormatScientific] = ("sheet.numfmt", "scientific"), [OfficeCommandIds.Border] = ("sheet.borders.set", "outside"), [OfficeCommandIds.MergeCells] = ("sheet.merge", null), [OfficeCommandIds.WrapText] = ("sheet.wrap", null),
        [OfficeCommandIds.HideRows] = ("sheet.rows.hide", null), [OfficeCommandIds.UnhideRows] = ("sheet.rows.unhide", null), [OfficeCommandIds.HideColumns] = ("sheet.columns.hide", null), [OfficeCommandIds.UnhideColumns] = ("sheet.columns.unhide", null),
        [OfficeCommandIds.InsertCells] = ("sheet.cells.insert", null), [OfficeCommandIds.DeleteCells] = ("sheet.cells.delete", null), [OfficeCommandIds.FreezePanes] = ("sheet.app.freeze", null), [OfficeCommandIds.FreezeHeader] = ("sheet.freeze.header", null),
        [OfficeCommandIds.UnmergeFill] = ("sheet.unmergefill", null), [OfficeCommandIds.CenterAcross] = ("sheet.centeracross", null), [OfficeCommandIds.ConvertNumbers] = ("sheet.numbers.convert", null), [OfficeCommandIds.GoalSeek] = ("sheet.goalseek", null), [OfficeCommandIds.ProtectSheet] = ("sheet.protect", null), [OfficeCommandIds.ProtectWorkbook] = ("sheet.protect.book", null), [OfficeCommandIds.FlashFill] = ("sheet.fill.flash", null),
        [OfficeCommandIds.PreviousSheet] = ("sheet.app.previous", null), [OfficeCommandIds.NextSheet] = ("sheet.app.next", null), [OfficeCommandIds.NewSheet] = ("sheet.sheet.insert", null), [OfficeCommandIds.ShowFormulas] = ("sheet.formulas.show", null),
        [OfficeCommandIds.Recalculate] = ("sheet.calc.now", null), [OfficeCommandIds.Names] = ("sheet.names", null), [OfficeCommandIds.MakeTable] = ("sheet.table", null), [OfficeCommandIds.Chart] = ("sheet.app.chart", null),
        [OfficeCommandIds.PivotTable] = ("sheet.pivot.new", null), [OfficeCommandIds.PivotRecommended] = ("sheet.pivot.recommended", null), [OfficeCommandIds.PivotChart] = ("sheet.pivot.chart", null), [OfficeCommandIds.PivotRefresh] = ("sheet.pivot.refresh", null),
        [OfficeCommandIds.PivotRefreshAll] = ("sheet.pivot.refresh.all", null), [OfficeCommandIds.PivotFields] = ("sheet.pivot.list", null), [OfficeCommandIds.PivotOptions] = ("sheet.pivot.options", null), [OfficeCommandIds.PivotSource] = ("sheet.pivot.source", null),
        [OfficeCommandIds.PivotGroup] = ("sheet.pivot.group", null), [OfficeCommandIds.PivotUngroup] = ("sheet.pivot.ungroup", null), [OfficeCommandIds.PivotClearFilters] = ("sheet.pivot.clear.filters", null), [OfficeCommandIds.PivotSlicer] = ("sheet.pivot.slicer", null),
        [OfficeCommandIds.PivotTimeline] = ("sheet.pivot.timeline", null),
    });

    /// <summary>How the pane of pivot tables is arranged: the same in all workbooks, kept with the settings.</summary>
    private static readonly Lazy<PivotMemory> PivotMemory = new(static () =>
    {
        var s = SettingsService.I.Get<OfficeSettings>();
        var m = new PivotMemory { ShowsPane = s.PivotPane, Layout = (PivotPaneLayout)s.PivotPaneLayout, PaneWidth = s.PivotPaneWidth, FieldsPart = s.PivotFieldsPart };
        m.Changed += () => (s.PivotPane, s.PivotPaneLayout, s.PivotPaneWidth, s.PivotFieldsPart) = (m.ShowsPane, (int)m.Layout, m.PaneWidth, m.FieldsPart);
        return m;
    });

    private readonly SheetSession _session;
    private readonly WorkbookView _view;
    private readonly RibbonCommands _commands;

    public SheetTabContent(SheetSession session, OfficeViewOptions options, IOfficeHost host, ISheetSpelling? spelling) : base(Kind, options, host)
    {
        _session = session;
        LibraryTexts.Add(SheetTexts.All);
        _view = new WorkbookView(new WorkbookViewOptions
        {
            Labels = new SheetLabels { Text = LibraryTexts.Of, Culture = Loc.I.Culture, Keys = KeysOf }, DrawingLabels = OfficeDrawings.Labels(), Animated = static () => Motion.I.Enabled,
            SetClipboard = host.SetClipboard, GetClipboard = host.GetClipboard, Ask = host.AskAsync, AppKey = host.IsFreed, Sign = host.SignAsync, Author = () => host.Author, RibbonText = LibraryTexts.Of, Memory = Memory, Spelling = spelling, Pivots = PivotMemory.Value,
        });
        _commands = SheetCommands.Connect(_view);
        AddOwn();
        OnApply();
        _view.SelectionChanged += Refresh;
        _view.SummaryChanged += RaiseStatus;
        _view.ZoomChanged += OnZoom;
        _view.Message += (text, warning) => host.Notify(text, warning);
        _view.LinkRequested += host.OpenLink;
        _view.DialogRequested += OnDialog;
        _view.Book = session.Book;
        session.Changed += Refresh;
        Build(_view, session.Book.Theme);
    }

    internal WorkbookView View => _view;

    internal IReadOnlyList<string> Dead => _commands.Missing(SheetRibbon.Definition);

    protected override IRibbonCommands Commands => _commands;

    /// <summary>What the view leaves to the app, and commands without a button.</summary>
    private void AddOwn()
    {
        bool Shown() => _view.Sheet is not null && !_view.IsEditing;
        bool Can() => Shown() && !_view.IsReadOnly;
        bool CanType() => _view.Sheet is not null && !_view.IsReadOnly;
        _commands.Add("sheet.picture.edit", () => _ = EditPictureAsync(), () => Can() && _view.Info is { Drawing.Kind: DrawingKind.Picture });
        _commands.Add("sheet.picture", () => _ = PickPicturesAsync(), Can).Add("sheet.picture.paste", () => _view.Paste(), Can);
        _commands.Add("sheet.app.selectAll", _view.SelectEverything, Shown).Add("sheet.app.edit", _view.EditSelected, Can);
        _commands.Add("sheet.app.date", () => _view.InsertNow(time: false), CanType).Add("sheet.app.time", () => _view.InsertNow(time: true), CanType);
        _commands.Add("sheet.app.freeze", () => { if (_view.IsFrozen) _view.Unfreeze(); else _view.FreezePanes(); }, Can);
        _commands.Add("sheet.app.findNext", () => _view.StepFind(1), Shown).Add("sheet.app.findPrevious", () => _view.StepFind(-1), Shown);
        _commands.Add("sheet.app.previous", () => _view.ShowNextSheet(-1), Shown).Add("sheet.app.next", () => _view.ShowNextSheet(1), Shown);
        _commands.Add("sheet.app.chart", () => _view.InsertChart("column.clustered"), Can);
    }

    private void OnDialog(string what)
    {
        if (what == "picture") _ = PickPicturesAsync();
        else if (what == "replacePicture") _ = ReplacePictureAsync();
        else if (what == "editObject") _ = EditPictureAsync();
        else Log.Warn($"sheet: nothing answers to \"{what}\"");
    }

    private async Task PickPicturesAsync()
    {
        foreach (var file in Host.PickPictures())
            if (await ReadPictureAsync(file) is { } p) _view.InsertPicture(p.Data, p.Extension, p.Width, p.Height);
    }

    private async Task ReplacePictureAsync()
    {
        if (Host.PickPictures() is [var file, ..] && await ReadPictureAsync(file) is { } p) _view.ReplacePicture(p.Data, p.Extension);
    }

    /// <summary>
    /// A picture file as it goes into a workbook, with its size in units of 1/96 inch: Excel's own formats as they are, others (webp,
    /// heic, avif…) as PNG. Null (and a message) when it cannot be read.
    /// </summary>
    private async Task<(byte[] Data, string Extension, double Width, double Height)?> ReadPictureAsync(string file)
    {
        try
        {
            var extension = Path.GetExtension(file).ToLowerInvariant();
            byte[] data;
            if (extension is ".png" or ".jpg" or ".jpeg" or ".gif" or ".bmp" or ".tif" or ".tiff") data = await File.ReadAllBytesAsync(file);
            else
            {
                var copy = Path.Combine(OfficeBackup.CopyDir, "picture-" + Guid.NewGuid().ToString("N") + ".png");
                Directory.CreateDirectory(OfficeBackup.CopyDir);
                try
                {
                    await ImageExport.SaveAsync(file, [], copy, ImageFileFormat.Png, 100);
                    (data, extension) = (await File.ReadAllBytesAsync(copy), ".png");
                }
                finally
                {
                    OfficeBackup.TryDelete(copy);
                }
            }
            var frame = BitmapDecoder.Create(new MemoryStream(data), BitmapCreateOptions.DelayCreation | BitmapCreateOptions.IgnoreColorProfile, BitmapCacheOption.None).Frames[0];
            return (data, extension, frame.PixelWidth * 96 / Dpi(frame.DpiX), frame.PixelHeight * 96 / Dpi(frame.DpiY));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException or FileFormatException or ArgumentException or InvalidOperationException)
        {
            Log.Warn($"sheet: picture: {ex.Message}");
            Host.Notify(Loc.T("office.picture.failed", Path.GetFileName(file)), warning: true);
            return null;
        }

        static double Dpi(double dpi) => dpi is >= 20 and <= 2400 ? dpi : 96;
    }

    /// <summary>The selected picture in the app's editor: the edited one takes its place, as wide as before.</summary>
    private async Task EditPictureAsync()
    {
        var book = _session.Book;
        if (_view.IsReadOnly || _view.Info is not { Drawing: { Kind: DrawingKind.Picture, Target: { } part } old, Sheet: var sheet } || _view.ObjectSize is not { } size || !book.Package.Exists(part)) return;
        if (await Host.EditPictureAsync(book.Package.ReadBytes(part)) is not { } edited || sheet.Index < 0 || !((IEnumerable<SheetDrawing>)sheet.Drawings).Contains(old)) return;
        var frame = BitmapDecoder.Create(new MemoryStream(edited), BitmapCreateOptions.DelayCreation, BitmapCacheOption.None).Frames[0];
        var width = size.Width * EmuPerCm;
        SheetDrawing made;
        using (book.Editor.Group("Edit.Picture"))
        {
            made = book.Editor.AddPicture(sheet, edited, edited is [0xFF, 0xD8, ..] ? ".jpg" : ".png", old.Anchor.From, (long)width, (long)(width * frame.PixelHeight / Math.Max(1, frame.PixelWidth)), old.Description);
            book.Editor.DeleteDrawing(sheet, old);
        }
        _view.SelectDrawing(made);
    }

    private const double EmuPerCm = 360_000;

    private void Refresh()
    {
        RefreshRibbon(Contexts());
        RaiseStatus();
    }

    private IEnumerable<string> Contexts()
    {
        if (_view.Info is not { } i) yield break;
        if (i.Drawing is { } d) yield return d.Kind switch { DrawingKind.Chart => "chart", DrawingKind.Picture => "picture", DrawingKind.Slicer => "slicer", DrawingKind.Timeline => "timeline", _ => "shape" };
        else if (i.Table is not null) yield return "table";
        if (i.Pivot is not null) yield return "pivot"; // with the chart of a report too
    }

    private void OnZoom()
    {
        RaiseStatus();
        Ribbon?.Refresh();
    }

    protected override void OnApply()
    {
        _view.IsReadOnly = Options.ReadOnly;
        var settings = SettingsService.I.Get<OfficeSettings>();
        _view.ExcelLikeInput = settings.InputLikeExcel;
        PivotMemory.Value.WritesPivotFormulas = settings.PivotFormulas;
        _view.AllowsPivotPane = !Options.Compact;
        _view.DarkSheet = !Options.WhitePage;
        _view.ShowsTabs = !Options.Compact;
        if (Options.Compact) _view.ShowsFormulaBar = false;
    }

    public override void FocusContent() => _view.Focus();

    public override bool CommitEdit(bool saving)
    {
        if (!_view.CommitEdit()) return false;
        // Excel opens the file where it was left; a file nobody changed is not touched for that
        if (saving && _session.IsModified) _view.RememberView();
        return true;
    }

    public override string? CaptureState() => _view.CaptureState();

    public override void RestoreState(string state) => _view.RestoreState(state);

    public override double Zoom { get => _view.Zoom; set => _view.Zoom = value; }

    public override void ZoomStep(int direction) => _view.ZoomStep(direction);

    public override OfficeStatus? Status
    {
        get
        {
            if (_view.Book is not { } book || _view.Sheet is not { } sheet) return null;
            int at = 0, all = 0;
            foreach (var s in book.Sheets)
            {
                if (s.Visibility != SheetVisibility.Visible) continue;
                all++;
                if (ReferenceEquals(s, sheet)) at = all;
            }
            return _view.Summary is { Count: > 1 } sum ? new SheetStatus(at, all, sum.Count, sum.AverageText, sum.SumText) : new SheetStatus(at, all);
        }
    }

    protected override (IDisposable Session, PrintPanel Panel, FrameworkElement? Cover) BeginPrint(PrintLabels labels, string title, string? path)
    {
        var session = new SheetPrintSession(_view, Printers, labels, title, path, _session.PrintMemory, OfficeDrawings.Labels());
        return (session, session.Panel, null);
    }

    public override void ReleaseRendering() => _view.ReleaseRendering();

    protected override void OnDispose()
    {
        _session.Changed -= Refresh;
        _view.Dispose();
    }
}
