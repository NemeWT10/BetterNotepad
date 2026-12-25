using BetterNotepad.Modules.Sheet;
using BetterNotepad.Modules.Slides;
using BetterNotepad.Modules.Word;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Modules.Office;

/// <summary>For the self test and the snapshots: reads an open document as plain lines and adds one, as a user would at its end.</summary>
internal static class OfficeProbe
{
    /// <summary>Word: the paragraphs, a table row on one line. Excel: the rows of the sheet in front as shown, cells apart by tabs. PowerPoint: the paragraphs of the slides.</summary>
    public static IReadOnlyList<string> Lines(IOfficeSession? session)
    {
        session?.FullyLoaded.GetAwaiter().GetResult(); // a sheet that is still being read shows the rows it has so far
        return session switch { WordSession w => LinesOf(w.Editor), SheetSession s => LinesOf(s.Book.Active), SlidesSession => SlidesProbe.Lines(session), _ => [] };
    }

    /// <summary>
    /// The same without what formulas give anew every time (random numbers, the time, facts about the computer), and without the entries of a
    /// table of contents, which saving brings up to date.
    /// </summary>
    public static IReadOnlyList<string> SteadyLines(IOfficeSession session)
    {
        if (session is WordSession { Editor: var e })
        {
            session.FullyLoaded.GetAwaiter().GetResult();
            var contents = new HashSet<int>();
            return LinesOf(e, p =>
            {
                var within = contents.Count > 0;
                foreach (var m in p.Marks)
                {
                    if (m.Mark.FieldType == "TOC") within = contents.Add(m.Mark.Id);
                    else if (m.Mark.Kind == MarkKind.FieldEnd && contents.Remove(m.Mark.Id) && m.Offset < p.Text.Length) within = false; // text goes on behind it
                }
                return !within;
            });
        }
        if (session is not SheetSession { Book.Active: { UsedRange: { } used } s }) return Lines(session);
        bool Changes(int row, int column) => s.Formula(row, column) is { } f && new[] { "RAND", "NOW(", "TODAY(", "INFO(", "CELL(" }.Any(x => f.Contains(x, StringComparison.OrdinalIgnoreCase));
        // the results of one array formula all change together
        var arrays = new HashSet<(int, int)>();
        foreach (var a in s.Arrays)
            if (Changes(a.Top, a.Left))
                for (var row = a.Top; row <= a.Bottom; row++)
                    for (var c = a.Left; c <= a.Right; c++) arrays.Add((row, c));
        return [.. Enumerable.Range(0, used.Bottom + 1).Select(row => string.Join('\t', Enumerable.Range(0, used.Right + 1).Select(c => arrays.Contains((row, c)) || Changes(row, c) ? "*" : s.Text(row, c).Text)).TrimEnd('\t'))];
    }

    /// <summary>One step of undo.</summary>
    public static void Append(IOfficeSession session, string line)
    {
        session.FullyLoaded.GetAwaiter().GetResult();
        if (session is WordSession w) AppendTo(w.Editor, line);
        else if (session is SlidesSession) SlidesProbe.Append(session, line);
        else AppendTo(((SheetSession)session).Book, line);
    }

    private static List<string> LinesOf(DocumentEditor e, Func<Paragraph, bool>? counts = null)
    {
        var lines = new List<string>();
        foreach (var b in e.Document.Body.Blocks)
        {
            if (b is Paragraph p)
            {
                if (counts?.Invoke(p) ?? true) lines.Add(TextOf(p));
            }
            else if (b is Table t) lines.AddRange(t.Rows.Select(r => string.Join('\t', r.Cells.Select(c => string.Join(' ', c.Blocks.OfType<Paragraph>().Select(TextOf))))));
        }
        return lines;
    }

    private static string TextOf(Paragraph p) => p.Text.Replace(Paragraph.Object, '\u25A1');

    /// <summary>A new text box with text; the caret stays in it.</summary>
    public static void WriteInNewBox(IOfficeContent content, string text)
    {
        var view = ((WordContent)content).View;
        view.RunCommand("word.textbox");
        view.Type(text);
    }

    /// <summary>The texts of all text boxes.</summary>
    public static IReadOnlyList<string> Boxes(IOfficeSession session) =>
        [.. ((WordSession)session).Editor.Document.AllStories().Where(s => s.Id.Kind == StoryKind.TextBox).Select(s => string.Join('\n', BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Select(p => p.Paragraph.Text)))];

    private static void AppendTo(DocumentEditor e, string line)
    {
        var (path, last) = e.Document.Paragraphs(StoryId.Body).Last(p => p.Path.Depth == 0);
        e.Seal();
        e.Select(new DocPosition(StoryId.Body, path, last.Text.Length));
        e.Group(EditKind.Typing, () =>
        {
            e.InsertParagraph();
            e.TypeText(line);
        });
        e.Seal();
    }

    private static List<string> LinesOf(Worksheet s)
    {
        var lines = new List<string>();
        if (s.UsedRange is not { } used) return lines;
        for (var row = 0; row <= used.Bottom; row++) lines.Add(string.Join('\t', Enumerable.Range(0, used.Right + 1).Select(c => s.Text(row, c).Text)).TrimEnd('\t'));
        return lines;
    }

    private static void AppendTo(Workbook book, string line)
    {
        var s = book.Active;
        var row = Math.Max(s.UsedRange?.Bottom ?? -1, ((IEnumerable<CellRange>)s.Merges).Select(m => m.Bottom).DefaultIfEmpty(-1).Max()) + 1;
        using (book.Editor.Group("Edit.Typing"))
        {
            var column = 0;
            foreach (var cell in line.Split('\t')) book.Editor.SetInput(s, row, column++, cell);
        }
    }

    /// <summary>Selects cells of the sheet in front ("A4:C4").</summary>
    public static void Select(IOfficeContent content, string range) => ((SheetTabContent)content).View.Selection!.Select(CellRange.Parse(range)!.Value);

    /// <summary>Goes to a tab of the ribbon and to a page (Word: "3", or "3.5" for the middle of it) or cells (Excel: "B2:D8", with a sheet "Sheet1!B2:D8") or slide (PowerPoint: "4").</summary>
    public static void Show(IOfficeContent content, string? tab, string? place)
    {
        if (place is { Length: > 0 })
        {
            if (content is WordContent w)
            {
                var at = double.Parse(place, System.Globalization.CultureInfo.InvariantCulture);
                w.View.ScrollToPage((int)at, at - (int)at);
            }
            else if (content is SlidesContent) SlidesProbe.Go(content, int.Parse(place, System.Globalization.CultureInfo.InvariantCulture) - 1);
            else ((SheetTabContent)content).View.GoTo(place);
        }
        if (tab is { Length: > 0 } && ((RibbonedContent)content).Ribbon is { } ribbon) ribbon.SelectedTab = tab;
    }

    /// <summary>The panel of the print view while it is open.</summary>
    public static BetterNotepad.Office.Wpf.Printing.PrintPanel? PrintPanel(IOfficeContent content) => ((RibbonedContent)content).PrintPanel;

    public static int Tables(IOfficeSession session) => ((WordSession)session).Editor.Document.Body.Blocks.OfType<Table>().Count();

    /// <summary>A tab ("word.tab.home") or button ("word.italic") of the ribbon that is on screen.</summary>
    public static System.Windows.FrameworkElement? RibbonPart(IOfficeContent content, string id)
    {
        if (((RibbonedContent)content).Ribbon is not { } r) return null;
        return id.Contains(".tab.", StringComparison.Ordinal) ? r.Strip.Tabs.FirstOrDefault(t => t.Tab.Id == id) : r.AnchorOf(id);
    }

    public static void Execute(IOfficeContent content, string command, object? value) => ((RibbonedContent)content).Execute(command, value);

    /// <summary>Pictures, charts and shapes on the sheet in front.</summary>
    public static bool HasFieldPane(IOfficeContent content) => ((SheetTabContent)content).View.Pane is { IsVisible: true };

    public static bool FormIsOpen(IOfficeContent content) => FormDefault(content) is not null;

    /// <summary>"OK" in the open form of a sheet.</summary>
    public static System.Windows.FrameworkElement? FormDefault(IOfficeContent content) => System.Windows.PresentationSource.CurrentSources.OfType<System.Windows.Interop.HwndSource>()
        .Where(static s => s.RootVisual is System.Windows.FrameworkElement { Parent: System.Windows.Controls.Primitives.Popup }).SelectMany(static s => Under(s.RootVisual)).OfType<BetterNotepad.Office.Wpf.Controls.TextButton>().FirstOrDefault(static b => b.Label == "OK" && b.IsVisible);

    private static IEnumerable<System.Windows.DependencyObject> Under(System.Windows.DependencyObject d)
    {
        for (var i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(d); i++)
        {
            var c = System.Windows.Media.VisualTreeHelper.GetChild(d, i);
            yield return c;
            foreach (var below in Under(c)) yield return below;
        }
    }

    /// <summary>The check box of a field in the pane.</summary>
    public static System.Windows.FrameworkElement? FieldRow(IOfficeContent content, int field) => ((SheetTabContent)content).View.Pane is { } pane
        ? Under(pane).OfType<System.Windows.Controls.CheckBox>().FirstOrDefault(c => ReferenceEquals(c.DataContext, pane.Rows[field])) : null;

    /// <summary>The cell in the corner of the only report of a workbook.</summary>
    public static string PivotTotal(IOfficeContent content) => ((SheetTabContent)content).View.Book?.PivotTables.FirstOrDefault() is { } p ? p.Sheet.Text(p.Range.Bottom, p.Range.Right).Text : "";

    /// <summary>What the pane has in its lists.</summary>
    public static string PivotFields(IOfficeContent content) => ((SheetTabContent)content).View.Pane is not { } pane ? "no pane" : $"{string.Join(", ", pane.Rows.Select(static r => $"{r.Name} {r.IsChecked}"))}; report {((SheetTabContent)content).View.Book?.PivotTables.FirstOrDefault()?.Range}";

    /// <summary>Slicer for a field of the report; the middle of its first button on the sheet.</summary>
    public static System.Windows.Point AddSlicer(IOfficeContent content, int field)
    {
        var view = ((SheetTabContent)content).View;
        view.AddSlicers([field], timeline: false);
        view.UpdateLayout();
        var d = ((IEnumerable<SheetDrawing>)view.Sheet!.Drawings).Last(static d => d.Kind == DrawingKind.Slicer);
        var place = view.Surface.OnView(view.Surface.PlaceOf(d.Anchor));
        var k = view.Surface.Scale * 96 / 72;
        var piece = (BetterNotepad.Sheet.Wpf.Pivoting.SlicerPiece)BetterNotepad.Sheet.Wpf.Pivoting.SlicerArt.Make(view.Sheet, d, new System.Windows.Size(place.Width / k, place.Height / k))!;
        var button = piece.RectOf(0);
        var dip = view.Surface.PixelsPerDip;
        return new((place.X + (button.X + button.Width / 2) * k) / dip, (place.Y + (button.Y + button.Height / 2) * k) / dip);
    }

    /// <summary>What is selected and where, for a failure that has to explain itself.</summary>
    public static string SheetState(IOfficeContent content)
    {
        var view = ((SheetTabContent)content).View;
        var d = ((IEnumerable<SheetDrawing>)view.Sheet!.Drawings).LastOrDefault();
        return $"sheet {view.Sheet.Name}, surface {view.Surface.RenderSize}, last drawing {d?.Kind} {(d is null ? "" : view.Surface.OnView(view.Surface.PlaceOf(d.Anchor)))}, selected {view.Surface.SelectedObject?.Kind}, active {view.Selection!.Active}, form {FormIsOpen(content)}, writing {view.IsWriting}, report in the pane {view.PanePivot?.Name}";
    }

    public static void ChangeSource(IOfficeContent content, string cell, double value)
    {
        var book = ((SheetTabContent)content).View.Book!;
        var at = CellRange.Parse(cell)!.Value;
        book.Editor.SetValues(book.Sheets.First(static s => s.Pivots.Count == 0), at.TopLeft, new[,] { { CellValue.Of(value) } });
    }

    public static int Drawings(IOfficeSession session) => ((SheetSession)session).Book.Active.Drawings.Count;

    /// <summary>The paragraphs of all shapes on the sheet in front.</summary>
    public static string TextOfBoxes(IOfficeSession session) => string.Join("|", ((SheetSession)session).Book.Active.Drawings.SelectMany(d => d.Element!.Descendants()).Where(e => e.Name == "a:p")
        .Select(p => string.Concat(p.Descendants().Where(e => e.Name == "a:t").Select(e => e.Text))));

    /// <summary>Types into the selected shape of the sheet.</summary>
    public static void Write(IOfficeContent content, string text)
    {
        var view = ((SheetTabContent)content).View;
        foreach (var (i, line) in text.Split('\n').Index())
        {
            if (i > 0) view.HandleKey(System.Windows.Input.Key.Enter, false, false, false);
            view.TypeLetters(line);
        }
    }

    public static void SelectWritten(IOfficeContent content, int from, int to) =>
        ((SheetTabContent)content).View.TextEditor!.Select(new BetterNotepad.Office.Drawing.TextSpot(0, from), new BetterNotepad.Office.Drawing.TextSpot(0, to));

    /// <summary>The caret is in a shape of the sheet.</summary>
    public static bool IsWriting(IOfficeContent content) => ((SheetTabContent)content).View.IsWriting;

    /// <summary>A place inside the last drawing of the sheet, for a click.</summary>
    public static System.Windows.Point MiddleOfBox(IOfficeContent content)
    {
        var surface = ((SheetTabContent)content).View.Surface;
        var box = surface.PlaceOf(((SheetTabContent)content).View.Sheet!.Drawings[^1].Anchor);
        var l = surface.Layout;
        return new System.Windows.Point((box.X + box.Width / 2 - l.MainColumns.Scroll + l.MainColumns.Start) / surface.PixelsPerDip, (box.Y + box.Height / 2 - l.MainRows.Scroll + l.MainRows.Start) / surface.PixelsPerDip);
    }

    /// <summary>An app command has a meaning in this kind of tab, whether it can run now or not.</summary>
    public static bool Knows(IOfficeContent content, string command) => ((RibbonedContent)content).Knows(command);

    /// <summary>Commands of the ribbon that nothing answers to: buttons that could never be pressed.</summary>
    public static IReadOnlyList<string> DeadButtons(IOfficeContent content) => content is WordContent w ? w.View.Connected.Missing(WordRibbon.Definition) : content is SlidesContent ? SlidesProbe.Dead(content) : ((SheetTabContent)content).Dead;

    public static string? RibbonTab(IOfficeContent content) => ((RibbonedContent)content).Ribbon?.SelectedTab;

    /// <summary>What the pages or cells are drawn on.</summary>
    public static System.Windows.FrameworkElement Surface(IOfficeContent content) => content is WordContent w ? w.View.Surface : content is SlidesContent ? SlidesProbe.Surface(content) : ((SheetTabContent)content).View.Surface;

    /// <summary>The colors the pages or the grid are drawn with now.</summary>
    public static System.Windows.Media.Color InkOf(IOfficeContent content) => BetterNotepad.Office.Wpf.Controls.Skin.ColorOf(BetterNotepad.Office.Wpf.Controls.Skin.Of(Surface(content)).Text);

    public static void EndPrint(IOfficeContent content) => ((RibbonedContent)content).EndPrint();

    /// <summary>State of a ribbon command.</summary>
    public static bool? IsOn(IOfficeContent content, string command) => ((RibbonedContent)content).StateOf(command).Checked;

    /// <summary>Menus, forms and palettes that are open.</summary>
    public static void ClosePopups(IOfficeContent content)
    {
        ((RibbonedContent)content).Ribbon?.Host.Popups.CloseAll();
        (content as WordContent)?.View.Menu.Popups.CloseAll();
        if (content is SlidesContent) SlidesProbe.ClosePopups(content);
    }

    public static OfficeViewOptions Options(IOfficeContent content) => ((RibbonedContent)content).ShownOptions;
}
