#if DEBUG
using System.IO;
using System.Text;
using System.Windows.Documents;
using System.Windows.Threading;
using BetterNotepad.Core;
using BetterNotepad.Documents;
using BetterNotepad.Documents.Views;
using BetterNotepad.UI.Windows;
using TextDocument = BetterNotepad.Documents.TextDocument;

namespace BetterNotepad.Modules.Markdown;

/// <summary>Debug-only checks of the Markdown preview wiring (part of SelfTest).</summary>
internal static class MarkdownSelfTest
{
    public static async Task Run(MainWindow w, List<string> failures)
    {
        void Check(bool ok, string what)
        {
            if (!ok) failures.Add("markdown: " + what);
        }

        var dir = Path.Combine(AppEnv.LocalDir, "selftest-md");
        Directory.CreateDirectory(dir);
        var path = Path.Combine(dir, "notes.md");
        var other = Path.Combine(dir, "other notes.md");
        File.WriteAllText(path, "# Notes\n\n## Tasks\n\n- [ ] first task\n- [x] second task\n\n```csharp\nvar x = 1; // one\n```\n\n[other](other%20notes.md#top)\n", new UTF8Encoding(false));
        File.WriteAllText(other, "# Other\n", new UTF8Encoding(false));

        w.OpenFile(path);
        var group = w.Model.ActiveGroup;
        var doc = group.Tabs.OfType<TextDocument>().FirstOrDefault(d => d.FilePath is { } p && FileUtil.PathEquals(p, path));
        Check(doc is not null, "file did not open");
        if (doc is null) return;
        group.Active = doc;
        await doc.LoadAsync();
        doc.ViewMode = ViewMode.Split;
        await Idle(w, 300);

        var pv = (w.ActiveView as TextDocumentView)?.Preview as MarkdownPreviewView;
        Check(pv is not null, "no preview registered for Markdown");
        if (pv is not null)
        {
            pv.Preview.FlushPending();
            await Idle(w, 100);
            Check(pv.Preview.Headings.Count == 2, $"headings: {pv.Preview.Headings.Count}");

            // live update from the buffer
            doc.Buffer.Insert(doc.Buffer.TextLength, "\n## Added\n");
            await Idle(w, 400);
            pv.Preview.FlushPending();
            Check(pv.Preview.Headings.Any(h => h.Text == "Added"), "preview did not follow the buffer");

            // task box → one undo step in the buffer
            pv.SimulateTask(5, true);
            Check(doc.Buffer.GetText(doc.Buffer.GetLineByNumber(5)) == "- [x] first task", "task not ticked: " + doc.Buffer.GetText(doc.Buffer.GetLineByNumber(5)));
            doc.Buffer.UndoStack.Undo();
            Check(doc.Buffer.GetText(doc.Buffer.GetLineByNumber(5)) == "- [ ] first task", "task tick is not one undo step");
            pv.SimulateTask(6, false);
            Check(doc.Buffer.GetText(doc.Buffer.GetLineByNumber(6)) == "- [ ] second task", "task not unticked");
            doc.Buffer.UndoStack.Undo();
            doc.Buffer.UndoStack.Undo(); // the inserted heading

            // relative link → a tab
            pv.SimulateLink("other%20notes.md#top");
            await Idle(w, 100);
            Check(DocumentManager.I.FindByPath(other) is not null, "relative link did not open the file");

            // table of contents
            pv.ToggleToc();
            await Idle(w, 100);
            Check(pv.TocOpen, "contents panel did not open");
            pv.ToggleToc();
        }

        // the wheel over the preview: 100 px per notch of three lines (the viewer alone moves 16), and the editor follows
        if (pv is not null && System.Windows.SystemParameters.WheelScrollLines > 0)
        {
            group.Active = doc; // the link above left the other file in front
            await Idle(w, 200);
            doc.Buffer.Insert(doc.Buffer.TextLength, "\n" + string.Join("\n\n", Enumerable.Range(1, 200).Select(i => $"Paragraph {i} of a long page.")) + "\n");
            await Idle(w, 400);
            pv.Preview.FlushPending();
            await Idle(w, 200);
            var scroller = FindScroller(pv.Preview);
            Check(scroller is { ScrollableHeight: > 400 }, "the long preview does not scroll");
            if (scroller is { ScrollableHeight: > 400 })
            {
                var editorBefore = w.ActiveView?.Editor?.VerticalOffset ?? 0;
                scroller.RaiseEvent(new System.Windows.Input.MouseWheelEventArgs(System.Windows.Input.Mouse.PrimaryDevice, Environment.TickCount, -120) { RoutedEvent = System.Windows.UIElement.PreviewMouseWheelEvent });
                await Idle(w, 200);
                var expected = System.Windows.SystemParameters.WheelScrollLines * 100.0 / 3;
                Check(Math.Abs(scroller.VerticalOffset - expected) < 1, $"a notch over the preview moved {scroller.VerticalOffset:0.#} px, not {expected:0.#}");
                Check((w.ActiveView?.Editor?.VerticalOffset ?? 0) > editorBefore, "the editor did not follow the preview's wheel");
            }
            doc.Buffer.UndoStack.Undo(); // the long page
        }

        if (pv is not null) await Tables(w, group, doc, pv, Check);

        // fenced code is colored by the editor's definitions
        var runs = CodeHighlighter.Highlight("csharp", "var x = 1; // one")?.OfType<Run>().ToList() ?? [];
        Check(runs.Count >= 3 && runs.Any(r => r.ReadLocalValue(TextElement.ForegroundProperty) != System.Windows.DependencyProperty.UnsetValue),
            $"code highlighting: {runs.Count} runs");
        Check(CodeHighlighter.Highlight("no-such-language", "x") is null, "unknown fence language must stay plain");

        foreach (var d in new[] { other, path }.Select(p => DocumentManager.I.FindByPath(p)).OfType<Document>().ToList())
            if (Workspace.I.Locate(d) is { } where) await w.CloseTabAsync(where.Group, d);
        await Idle(w, 100);
    }

    /// <summary>Tables of many and of few columns: every cell stays on the page at any width, and no word is broken where there is room.</summary>
    private static async Task Tables(MainWindow w, TabGroup group, TextDocument doc, MarkdownPreviewView pv, Action<bool, string> check)
    {
        group.Active = doc;
        string[] names = ["No.", "Name", "Type", "Size", "Author", "Created", "Modified", "Status", "Priority", "Remarks"];
        var wide = $"\n| {string.Join(" | ", names)} |\n|{string.Concat(names.Select(_ => "---|"))}\n"
            + "| 1 | main-document.docx | Word document | 1.2 MB | John Smith | 2026-01-02 | 2026-03-04 | Approved | High | To be checked before it is handed in |\n"
            + "| 2 | results.xlsx | Workbook | 340 KB | Ann Brown | 2026-01-05 | 2026-02-11 | Open | Low | `fix_the_names_of_all_elements` |\n";
        const string small = "\n| Parameter | Value | Unit |\n|---|---|---|\n| Supply voltage | 3.3 | V (typical) |\n| Frequency | 72 | MHz |\n";
        doc.Buffer.Insert(doc.Buffer.TextLength, "\n" + wide + small + "\n> quoted\n>" + small.Replace("\n|", "\n> |") + "\n");
        await Idle(w, 400);
        pv.Preview.FlushPending();
        var zoom = pv.Preview.Zoom;
        foreach (var percent in new[] { 100.0, 60, 150, 200, 100 })
        {
            pv.Preview.Zoom = percent;
            await Idle(w, 150);
            var tables = pv.Preview.Document.Blocks.SelectMany(b => b is Section s ? s.Blocks : (IEnumerable<Block>)[b]).OfType<Table>().ToList();
            check(tables.Count == 3, $"tables: {tables.Count}");
            var edge = pv.Preview.ActualWidth;
            foreach (var table in tables)
            foreach (var row in table.RowGroups.SelectMany(g => g.Rows))
            foreach (var cell in row.Cells)
            {
                var start = cell.ContentStart.GetInsertionPosition(LogicalDirection.Forward).GetCharacterRect(LogicalDirection.Forward);
                var end = cell.ContentEnd.GetInsertionPosition(LogicalDirection.Backward).GetCharacterRect(LogicalDirection.Backward);
                var text = new TextRange(cell.ContentStart, cell.ContentEnd).Text.Trim();
                check(!start.IsEmpty && !end.IsEmpty && start.Left > 0 && start.Left < edge && end.Right > 0 && end.Right <= edge, $"table cell “{text}” is not on the page at {percent} % ({start.Left:0}…{end.Right:0} of {edge:0})");
                if (percent <= 100 && table.Columns.Count == 3 && !text.Contains(' '))
                    check(Math.Abs(start.Top - end.Top) < 3, $"“{text}” is broken at {percent} %");
            }
        }
        pv.Preview.Zoom = zoom;
        doc.Buffer.UndoStack.Undo();
        await Idle(w, 200);
    }

    private static System.Windows.Controls.ScrollViewer? FindScroller(System.Windows.DependencyObject root)
    {
        for (var i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = System.Windows.Media.VisualTreeHelper.GetChild(root, i);
            if (child is System.Windows.Controls.ScrollViewer s) return s;
            if (FindScroller(child) is { } found) return found;
        }
        return null;
    }

    private static async Task Idle(MainWindow w, int ms)
    {
        await Task.Delay(ms);
        await w.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ContextIdle);
    }
}
#endif
