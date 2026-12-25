using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Modules.Office;

/// <summary>What differs between Word, Excel and PowerPoint around the ribbon: its definition, and which ribbon command (with which value) an app command stands for.</summary>
internal sealed record RibbonKindInfo(DocumentKind Kind, Func<RibbonDefinition> Ribbon, IReadOnlyDictionary<string, (string Id, object? Value)> Commands);

/// <summary>
/// What Word, Excel and PowerPoint tabs have in common on screen: the ribbon above the engine's view, its texts and shortcuts, and the app's
/// commands (<see cref="OfficeCommandIds"/>) translated into the ribbon's ("word.align.left"). Loaded with the first such tab.
/// </summary>
internal abstract class RibbonedContent : Grid, IOfficeContent
{
    private readonly RibbonKindInfo _kind;
    private readonly Dictionary<string, string> _appCommands; // ribbon command → id of the app command that has its shortcut
    private RibbonView? _ribbon;
    private bool _disposed;

    protected RibbonedContent(RibbonKindInfo kind, OfficeViewOptions options, IOfficeHost host)
    {
        _kind = kind;
        Options = options;
        Host = host;
        _appCommands = OfficeCommands.All.Where(c => c.Kinds.Contains(kind.Kind) && !c.Id.EndsWith("Alt", StringComparison.Ordinal) && kind.Commands.TryGetValue(c.Command, out var m) && m.Value is null)
            .GroupBy(c => kind.Commands[c.Command].Id).ToDictionary(g => g.Key, g => g.First().Id, StringComparer.Ordinal);
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
    }

    /// <summary>Colors, fonts and symbols used last: one memory for all tabs, kept with the settings.</summary>
    private static readonly Lazy<RibbonMemory> SharedMemory = new(static () =>
    {
        var s = SettingsService.I.Get<OfficeSettings>();
        var m = new RibbonMemory();
        m.Colors.AddRange(s.RecentColors.Select(static c => new Rgba(c)));
        m.Fonts.AddRange(s.RecentFonts);
        m.Symbols.AddRange(s.RecentSymbols);
        m.Changed += () =>
        {
            s.RecentColors = [.. m.Colors.Select(static c => c.Value)];
            s.RecentFonts = [.. m.Fonts];
            s.RecentSymbols = [.. m.Symbols];
        };
        return m;
    });

    protected static RibbonMemory Memory => SharedMemory.Value;

    protected IOfficeHost Host { get; }

    protected OfficeViewOptions Options { get; private set; }

    internal RibbonView? Ribbon => _ribbon;

    internal OfficeViewOptions ShownOptions => Options;

    internal RibbonState StateOf(string ribbonCommand) => Commands.State(ribbonCommand);

    /// <summary>The view's commands ("word.bold"), as the ribbon runs them.</summary>
    protected abstract IRibbonCommands Commands { get; }

    public FrameworkElement Element => this;

    /// <summary>Texts of the ribbon in the interface language, from the app's table.</summary>
    internal static RibbonLabels LabelsOf(Func<string, string?>? keys = null)
    {
        LibraryTexts.Add(RibbonTexts.All);
        return new RibbonLabels { Text = LibraryTexts.Of, Keys = keys, Culture = Loc.I.Culture };
    }

    /// <summary>Makes the definition of a ribbon and its texts on the thread that reads the first file. Nothing is drawn there: beside a second drawing thread the window stood still for a tenth of a second.</summary>
    internal static void PrepareRibbon(Func<RibbonDefinition> definition)
    {
        definition();
        LabelsOf();
    }

    /// <summary>Shortcut of a ribbon command: what the user made of it, null = the usual one the ribbon knows.</summary>
    protected string? KeysOf(string id) => _appCommands.TryGetValue(id, out var app) ? Host.GestureText(app) : null;

    /// <summary>Puts ribbon and view into place; called once by the constructor of the kind.</summary>
    protected void Build(FrameworkElement view, Theme theme)
    {
        _document = new PrintHost(view);
        SetRow(_document, 1);
        Children.Add(_document);
        var ribbon = _ribbon = new RibbonView(_kind.Ribbon(), Commands, LabelsOf(KeysOf), Memory)
        {
            Theme = theme, IsCollapsed = SettingsService.I.Get<OfficeSettings>().RibbonCollapsed, IsActive = () => Host.IsInFront, Visibility = Options.Compact ? Visibility.Collapsed : Visibility.Visible,
        };
        ribbon.FocusRequested += FocusContent;
        ribbon.CollapsedChanged += () => SettingsService.I.Get<OfficeSettings>().RibbonCollapsed = ribbon.IsCollapsed;
        Children.Add(ribbon);
    }

    /// <summary>Selection, format or document changed: the ribbon asks for what it shows; tabs for tables, pictures… come and go.</summary>
    protected void RefreshRibbon(IEnumerable<string> contexts, string? open = null)
    {
        if (_disposed || Options.Compact) return;
        _ribbon?.SetContexts(contexts, open);
        _ribbon?.Refresh();
    }

    internal void Execute(string ribbonCommand, object? value) => Commands.Execute(ribbonCommand, value);

    internal bool Knows(string command) => _kind.Commands.ContainsKey(command);

    public bool CanRun(string command)
    {
        if (_print is not null) return false;
        if (command == OfficeCommandIds.ToggleRibbon) return !Options.Compact;
        return _kind.Commands.TryGetValue(command, out var m) && Commands.State(m.Id).Enabled;
    }

    public void Run(string command)
    {
        if (command == OfficeCommandIds.ToggleRibbon)
        {
            if (_ribbon is not null) _ribbon.IsCollapsed = !_ribbon.IsCollapsed;
        }
        else if (_kind.Commands.TryGetValue(command, out var m)) Commands.Execute(m.Id, m.Value);
    }

    public void Apply(OfficeViewOptions options)
    {
        Options = options;
        if (_ribbon is not null)
        {
            _ribbon.Visibility = options.Compact || _print is not null ? Visibility.Collapsed : Visibility.Visible;
            _ribbon.IsCollapsed = SettingsService.I.Get<OfficeSettings>().RibbonCollapsed;
        }
        OnApply();
        _ribbon?.Refresh();
    }

    protected abstract void OnApply();

    public abstract void FocusContent();

    public abstract string? CaptureState();

    public abstract void RestoreState(string state);

    public virtual bool CommitEdit(bool saving) => true;

    public virtual Task BeforeWriteAsync() => Task.CompletedTask;

    public abstract double Zoom { get; set; }

    public abstract void ZoomStep(int direction);

    public abstract OfficeStatus? Status { get; }

    public event Action? StatusChanged;

    protected void RaiseStatus() => StatusChanged?.Invoke();

    // ───────────── printing ─────────────

    /// <summary>A test instance neither asks for the printers of the computer nor uses one.</summary>
    internal static IPrinters Printers { get; set; } = AppEnv.TestMode ? new NoPrinters() : new WindowsPrinters();

    private PrintHost? _document;
    private (IDisposable Session, PrintPanel Panel)? _print;

    internal PrintPanel? PrintPanel => _print?.Panel;

    public bool CanPrint => _print is null;

    public virtual bool IsPresenting => false;

    public virtual event Action? PresentingChanged { add { } remove { } }

    /// <summary>The pages of this kind of document, the panel beside it and what lies over the document meanwhile.</summary>
    protected abstract (IDisposable Session, PrintPanel Panel, FrameworkElement? Cover) BeginPrint(PrintLabels labels, string title, string? path);

    public async Task ShowPrintAsync(string title, string? path)
    {
        if (_print is not null || _document is null || !CommitEdit(saving: false)) return;
        await BeforeWriteAsync();
        if (_disposed || _print is not null) return;
        LibraryTexts.Add(PrintTexts.All);
        var (session, panel, cover) = BeginPrint(new PrintLabels { Text = LibraryTexts.Of, Culture = Loc.I.Culture }, title, path);
        _print = (session, panel);
        panel.Closed += EndPrint;
        panel.PdfWanted += async () =>
        {
            if (Host.PickPdfFile() is not { } file) return;
            await panel.SavePdfAsync(file);
            if (_print?.Panel == panel && System.IO.File.Exists(file)) Host.PdfSaved(file);
        };
        panel.Printed += () =>
        {
            Host.Notify(Loc.T("office.print.sent", title));
            EndPrint();
        };
        if (_ribbon is not null) _ribbon.Visibility = Visibility.Collapsed; // nothing to edit meanwhile, and more room for the pages
        _document.Show(panel, cover);
    }

    /// <summary>Back to the document; the settings are kept in it.</summary>
    internal void EndPrint()
    {
        if (_print is not { } print) return;
        _print = null;
        _document?.Hide();
        print.Session.Dispose();
        if (_ribbon is not null && !Options.Compact) _ribbon.Visibility = Visibility.Visible;
        if (!_disposed) FocusContent();
    }

    /// <summary>Stands in for the printers in tests and pictures.</summary>
    private sealed class NoPrinters : IPrinters
    {
        public Task<IReadOnlyList<PrinterInfo>> ListAsync() => Task.FromResult<IReadOnlyList<PrinterInfo>>([new PrinterInfo("Office printer", "test", true)]);

        public Task PrintAsync(IReadOnlyList<PrintPage> pages, PrintJob job, IProgress<int>? progress = null, CancellationToken ct = default) => Task.CompletedTask;

        public PrintJob? MoreSettings(PrintJob job, int pageCount) => null;
    }

    public abstract void ReleaseRendering();

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _ribbon?.Host.Popups.CloseAll();
        EndPrint();
        OnDispose();
    }

    protected abstract void OnDispose();
}
