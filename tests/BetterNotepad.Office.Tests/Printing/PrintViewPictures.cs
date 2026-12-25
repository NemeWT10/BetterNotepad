using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Grid;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Printing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Printing;

namespace BetterNotepad.Office.Tests.Printing;

/// <summary>Pictures of the print view in both themes, for looking at; they also show that nothing in it throws.</summary>
[Collection(Ribbon.RibbonUi.Name)]
public sealed class PrintViewPictures
{
    private const double Width = 1280, Height = 860;

    [ThreadStatic] private static PrintModel? _model;

    private static void Settle(FrameworkElement el, double width = Width, double height = Height)
    {
        // plans and findings come from the thread pool
        GridHarness.Pump();
        for (var i = 0; i < 2000 && _model is SheetPrintModel { IsSettled: false } or { IsWorking: true }; i++)
        {
            Thread.Sleep(5);
            GridHarness.Pump();
        }
        for (var i = 0; i < 2; i++)
        {
            GridHarness.Arrange(el, width, height);
            GridHarness.Pump();
        }
    }

    private static void Sheet(string file, bool dark, string name, Action<SheetPrintSession, PrintHost>? act = null, Action<ViewHarness>? before = null)
    {
        if (GridHarness.Corpus is not { } corpus || !File.Exists(Path.Combine(corpus, "xlsx", file))) return;
        PagePainter.Immediate = true;
        OfficeMotion.Enabled = static () => false;
        GridHarness.OnUi(() =>
        {
            using var h = new ViewHarness(GridHarness.Open(Path.Combine(corpus, "xlsx", file)), dark: dark);
            before?.Invoke(h);
            var host = new PrintHost(h.View);
            host.Resources.MergedDictionaries.Add(PanelTheme(dark));
            GridHarness.Arrange(host, Width, Height);
            using var session = new SheetPrintSession(h.View, new FakePrinters(), PrintLabels.Polish, file);
            _model = session.Model;
            host.Show(session.Panel);
            Settle(host);
            act?.Invoke(session, host);
            Settle(host);
            GridHarness.Save(GridHarness.Draw(host, Width, Height), $"print-{(dark ? "dark" : "light")}-{name}");
            host.Hide();
        });
    }

    /// <summary>The brushes of the panel that the view's own test theme does not have.</summary>
    internal static ResourceDictionary PanelTheme(bool dark)
    {
        var d = ViewHarness.Theme(dark);
        foreach (var (name, light, night) in new[]
                 {
                     ("AccentFill", "#4F46E5", "#7C5CFF"), ("AccentGradientH", "#4F46E5", "#7C5CFF"), ("TabActive", "#FFFFFF", "#12141C"), ("Panel", "#F7FFFFFF", "#EB141722"), ("PanelBorder", "#1F1E2340", "#2EFFFFFF"),
                     ("PanelPressed", "#1E1E2340", "#2AFFFFFF"), ("PanelSeparator", "#1A1E2340", "#22FFFFFF"), ("Success", "#059669", "#34D399"), ("Warning", "#D97706", "#FBBF24"), ("Info", "#2563EB", "#60A5FA"),
                 })
        {
            var b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(dark ? night : light));
            b.Freeze();
            d["Brush." + name] = b;
        }
        return d;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AColumnAloneOnAPage(bool dark) => Sheet("01-budget.xlsx", dark, "budget");

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BreaksAndTitles(bool dark) => Sheet("18-print-setup.xlsx", dark, "breaks", (s, _) => s.Panel.Page = 1);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ColumnsLeftOut(bool dark) => Sheet("06-filter-table.xlsx", dark, "leftout", (s, host) =>
    {
        s.Model.Setup = s.Model.Setup.Skip(true, new Band(2, 3), true);
        Settle(host);
        s.Panel.Preview!.Pose(0);
    });

    /// <summary>Several remarks at once, and the marks under the mouse: over a page line and over a heading.</summary>
    [Theory]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public void RemarksAndMarksUnderTheMouse(bool dark, bool line) => Sheet("14-wide.xlsx", dark, "marks", (s, host) =>
    {
        s.Model.Setup = PrintSetup.Of(s.Model.Sheet) with { Areas = [CellRange.Parse("A1:L41")!.Value], ShowsHidden = false };
        Settle(host);
        GridHarness.Draw(host, Width, Height);
        var o = s.Overlay;
        var pane = o.Panes[0];
        var cut = s.Model.Plan!.Areas[0].Columns[1].First;
        o.Move(line ? new OverlayPoint(new Point(pane.X(cut), pane.Bounds.Y + 200), OverlayPlace.Cells, pane.FirstRow + 8, cut) : new OverlayPoint(new Point(pane.X(3) + 20, 5), OverlayPlace.ColumnHeading, 0, 3));
    });

    /// <summary>The list of a field, as its popup shows it.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ALongList(bool dark) => GridHarness.OnUi(() =>
    {
        using var book = Workbook.New(SheetCulture.Polish);
        book.Editor.SetValue(book.Active, 0, 0, CellValue.Of(1));
        using var model = new SheetPrintModel(book, PrintLabels.Polish, [], "a.xlsx");
        var row = (ChoiceRow)model.Rows.First(r => r.Key == "margins");
        var commands = new BetterNotepad.Office.Wpf.Ribbon.RibbonCommands().Choices("x", () => [.. row.Choices().Select(c => new BetterNotepad.Office.Wpf.Ribbon.RibbonChoice(c.Value, c.Name) { Detail = c.Detail })]).Add<object>("x", _ => { }, () => BetterNotepad.Office.Wpf.Ribbon.RibbonState.Of(row.Value()));
        var owner = new System.Windows.Controls.Border();
        owner.Resources.MergedDictionaries.Add(PanelTheme(dark));
        var content = PopupContent.Make(new BetterNotepad.Office.Wpf.Ribbon.RibbonPopup(new BetterNotepad.Office.Wpf.Ribbon.ChoicesPart("x", CellWidth: 324)), new MenuHost(owner, commands, new BetterNotepad.Office.Wpf.Ribbon.RibbonLabels()), 0);
        Skin.Follow(owner);
        owner.SetResourceReference(System.Windows.Controls.Border.BackgroundProperty, "Brush.Surface");
        owner.Child = content;
        GridHarness.Save(GridHarness.Draw(owner, 340, 130), $"print-{(dark ? "dark" : "light")}-list");
    });

    private static void Word(string file, bool dark, string name, Action<WordPrintSession, PrintHost>? act = null)
    {
        if (GridHarness.Corpus is not { } corpus || !File.Exists(Path.Combine(corpus, "docx", file))) return;
        PagePainter.Immediate = true;
        OfficeMotion.Enabled = static () => false;
        GridHarness.OnUi(() =>
        {
            using var package = OfficePackage.Open(Path.Combine(corpus, "docx", file));
            var document = WordReader.Read(package);
            var engine = new LayoutEngine(package);
            var host = new PrintHost(new System.Windows.Controls.Border());
            host.Resources.MergedDictionaries.Add(PanelTheme(dark));
            using var session = new WordPrintSession(new DocumentEditor(document, package), engine, engine.Layout(document), new FakePrinters(), PrintLabels.Polish, 0, file);
            _model = session.Model;
            host.Show(session.Panel, session.Pages);
            Settle(host);
            act?.Invoke(session, host);
            Settle(host);
            GridHarness.Save(GridHarness.Draw(host, Width, Height), $"print-{(dark ? "dark" : "light")}-{name}");
            host.Hide();
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ADocument(bool dark) => Word("03-thesis.docx", dark, "thesis");

    /// <summary>The margins on the white page of the preview in the theme whose accent is nearly white.</summary>
    [Fact]
    public void MarginsWithALightAccent() => Sheet("01-budget.xlsx", true, "budget-light-accent", static (s, host) =>
    {
        host.Resources.MergedDictionaries.Add(WordViews.TestTheme.Of(UI.Themes.Palettes.Graphite));
        Settle(host);
        s.Panel.Preview!.Pose(0);
    });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TwoPagesOnASheetAndARange(bool dark) => Word("04-report-tables.docx", dark, "two", (s, _) =>
    {
        ((CheckRow)s.Model.Rows.First(r => r.Key == "two")).Set(true);
        s.Model.Job = s.Model.Job with { Pages = [0], Copies = 3 };
    });
}
