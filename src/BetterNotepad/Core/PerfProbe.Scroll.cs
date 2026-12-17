using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Documents;
using BetterNotepad.Documents.Views;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Core;

/// <summary>
/// Scenario <c>scroll</c>: wheel notches over the editor and the Markdown preview of generated files (own fixtures only);
/// reports the distance per notch and the UI-thread time each notch costs.
/// </summary>
internal static partial class PerfProbe
{
    private static async Task RunScroll(MainWindow w)
    {
        var dir = Path.Combine(AppEnv.LocalDir, "perf-fixtures");
        Directory.CreateDirectory(dir);
        var md = Path.Combine(dir, "long.md");
        var txt = Path.Combine(dir, "long.txt");
        var cs = Path.Combine(dir, "long.cs");
        File.WriteAllText(md, LongMarkdown(260), Encoding.UTF8);
        File.WriteAllText(txt, LongText(700), Encoding.UTF8);
        File.WriteAllText(cs, string.Join("\n", Enumerable.Repeat(Fixture("NoteBook.cs"), 30)), Encoding.UTF8);

        w.OpenFile(cs);
        await Settle(w, 600);
        await Notches(w, "code, editor", EditorTarget(w), -120, 30);

        w.OpenFile(txt);
        await Settle(w, 600);
        await Notches(w, "txt (wrap), editor down", EditorTarget(w), -120, 30);
        await Notches(w, "txt (wrap), editor up", EditorTarget(w), 120, 30);
        if (w.ActiveView?.Editor is { } te)
        {
            te.ScrollToLine(te.Document.LineCount / 2);
            await Settle(w, 300);
            await Notches(w, "txt (wrap), editor up from the middle", EditorTarget(w), 120, 30);
        }

        foreach (var ext in new[] { "txt", "md" })
        {
            var wide = Path.Combine(dir, "wide." + ext);
            File.WriteAllText(wide, string.Join("\n\n", Enumerable.Range(1, 120).Select(i => Paragraph(i, 20 + i % 5 * 40))), Encoding.UTF8);
            w.OpenFile(wide);
            await Settle(w, 1500);
            ((TextDocument)w.ActiveDocument!).ViewMode = ViewMode.Edit;
            await Settle(w, 600);
            await Notches(w, $"{ext} with very long lines, editor down", EditorTarget(w), -120, 30);
            await Notches(w, $"{ext} with very long lines, editor up", EditorTarget(w), 120, 30);
            if (w.ActiveView?.Editor is { } le)
            {
                le.ScrollToLine(le.Document.LineCount / 2);
                await Settle(w, 300);
                await Notches(w, $"{ext} with very long lines, editor up from the middle", EditorTarget(w), 120, 30);
            }
        }

        w.OpenFile(md);
        await Settle(w, 1500);
        var doc = (TextDocument)w.ActiveDocument!;
        foreach (var mode in new[] { ViewMode.Split, ViewMode.Edit, ViewMode.Preview })
        {
            doc.ViewMode = mode;
            await Settle(w, 1200);
            if (mode != ViewMode.Preview)
            {
                await Notches(w, $"md {mode}, editor down", EditorTarget(w), -120, 30);
                await Notches(w, $"md {mode}, editor up", EditorTarget(w), 120, 30);
            }
            if (mode != ViewMode.Edit)
            {
                await Notches(w, $"md {mode}, preview down", PreviewTarget(w), -120, 30);
                await Notches(w, $"md {mode}, preview up", PreviewTarget(w), 120, 30);
            }
        }
    }

    /// <param name="Anchor">Captures what is at the top now; the returned function says how far it moved on screen since.</param>
    private sealed record WheelTarget(FrameworkElement Over, Func<double> Offset, Func<double> Extent, Func<Func<double>>? Anchor = null);

    private static WheelTarget? EditorTarget(MainWindow w) =>
        w.ActiveView?.Editor is { } ed ? new WheelTarget(ed.TextArea.TextView, () => ed.VerticalOffset, () => ed.ExtentHeight, () =>
        {
            var view = ed.TextArea.TextView;
            view.EnsureVisualLines();
            var top = view.VisualLines[0];
            var line = top.FirstDocumentLine.LineNumber;
            var y = top.VisualTop - view.VerticalOffset;
            return () =>
            {
                view.EnsureVisualLines();
                return view.GetVisualTopByDocumentLine(line) - view.VerticalOffset - y;
            };
        }) : null;

    private static WheelTarget? PreviewTarget(MainWindow w)
    {
        if (w.ActiveView is not TextDocumentView { Preview: { } p }) return null;
        var sv = FindVisual<ScrollViewer>(p.Element);
        return sv is null ? null : new WheelTarget(sv, () => sv.VerticalOffset, () => sv.ExtentHeight);
    }

    private static T? FindVisual<T>(DependencyObject root) where T : DependencyObject
    {
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var c = VisualTreeHelper.GetChild(root, i);
            if (c is T t) return t;
            if (FindVisual<T>(c) is { } f) return f;
        }
        return null;
    }

    /// <summary>Wheel notches raised on the element under the middle of the target, one at a time.</summary>
    private static async Task Notches(MainWindow w, string label, WheelTarget? target, int delta, int count)
    {
        string hitName;
        if (target is null || !target.Over.IsVisible)
        {
            Line($"scroll | {label}: no target");
            return;
        }
        // the element a mouse would be over (text of the preview is a ContentElement), so the event takes the real route
        var at = target.Over.TranslatePoint(new Point(target.Over.ActualWidth / 2, target.Over.ActualHeight / 2), w);
        var hit = w.InputHitTest(at) ?? target.Over;
        hitName = hit.GetType().Name;
        var start = target.Offset();
        var steps = new List<double>();
        var seen = new List<double>();
        var first = new List<double>();
        var total = new List<double>();
        var cpu = Process.GetCurrentProcess().TotalProcessorTime;
        for (var i = 0; i < count; i++)
        {
            var before = target.Offset();
            var moved = target.Anchor?.Invoke();
            var sw = Stopwatch.StartNew();
            var preview = new MouseWheelEventArgs(Mouse.PrimaryDevice, Environment.TickCount, delta) { RoutedEvent = UIElement.PreviewMouseWheelEvent };
            hit.RaiseEvent(preview);
            if (!preview.Handled) hit.RaiseEvent(new MouseWheelEventArgs(Mouse.PrimaryDevice, Environment.TickCount, delta) { RoutedEvent = UIElement.MouseWheelEvent });
            await w.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ContextIdle);
            first.Add(sw.Elapsed.TotalMilliseconds);
            await Wait(90); // the scroll sync debounce and whatever it starts
            await w.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ContextIdle);
            total.Add(sw.Elapsed.TotalMilliseconds - 90);
            steps.Add(target.Offset() - before);
            if (moved is not null) seen.Add(moved());
        }
        var used = (Process.GetCurrentProcess().TotalProcessorTime - cpu).TotalMilliseconds / count;
        Line($"scroll | {label} [{hitName}]: moved {target.Offset() - start:0} px of {target.Extent():0}; per notch px min {steps.Min(Math.Abs):0} / median {Median(steps.Select(Math.Abs)):0} / max {steps.Max(Math.Abs):0}; " +
             (seen.Count > 0 ? $"on screen px min {seen.Min(Math.Abs):0} / median {Median(seen.Select(Math.Abs)):0} / max {seen.Max(Math.Abs):0}; " : "") +
             $"to idle ms median {Median(first):0.0} max {first.Max():0.0}; with sync ms median {Median(total):0.0} max {total.Max():0.0}; cpu {used:0.0} ms/notch");
    }

    private static double Median(IEnumerable<double> v)
    {
        var a = v.OrderBy(x => x).ToArray();
        return a.Length == 0 ? 0 : a[a.Length / 2];
    }

    private static string LongMarkdown(int sections)
    {
        var sb = new StringBuilder("# Notatki z projektu\n\n");
        for (var i = 1; i <= sections; i++)
        {
            sb.Append("## Rozdział ").Append(i).Append(": konfiguracja i uruchomienie\n\n");
            sb.Append(Paragraph(i, 4)).Append("\n\n");
            sb.Append("- pierwszy punkt listy z **pogrubieniem** i `kodem w linii`\n- drugi punkt z [odnośnikiem](https://example.com/").Append(i).Append(")\n- trzeci punkt, nieco dłuższy, żeby zawijał się w wąskim panelu podglądu i edytora jednocześnie\n\n");
            sb.Append(Paragraph(i + 7, 6)).Append("\n\n");
            if (i % 3 == 0) sb.Append("```csharp\npublic static int Suma(int a, int b)\n{\n    // komentarz w kodzie\n    return a + b;\n}\n```\n\n");
            if (i % 5 == 0) sb.Append("| Nazwa | Wartość | Opis |\n|---|---|---|\n| alfa | 1 | pierwszy wiersz |\n| beta | 2 | drugi wiersz |\n| gamma | 3 | trzeci wiersz |\n\n");
            if (i % 4 == 0) sb.Append("> Cytat blokowy z uwagą, o której warto pamiętać podczas pracy z tym rozdziałem.\n\n");
            sb.Append("### Podrozdział ").Append(i).Append(".1\n\n").Append(Paragraph(i + 3, 3)).Append("\n\n");
        }
        return sb.ToString();
    }

    private static string LongText(int paragraphs)
    {
        var sb = new StringBuilder();
        for (var i = 1; i <= paragraphs; i++)
        {
            sb.Append(Paragraph(i, 2 + i % 7)).Append('\n');
            if (i % 3 == 0) sb.Append('\n').Append("krótka linia ").Append(i).Append('\n');
        }
        return sb.ToString();
    }

    private static string Paragraph(int seed, int sentences)
    {
        string[] s =
        [
            "Zażółć gęślą jaźń to zdanie, które zawiera wszystkie polskie znaki diakrytyczne i dobrze sprawdza czcionkę.",
            "Program otwiera pliki tekstowe, zapamiętuje sesję i przywraca niezapisane zmiany po ponownym uruchomieniu komputera.",
            "W tym akapicie opisujemy kolejne kroki instalacji, konfiguracji oraz pierwszego uruchomienia narzędzia na nowym stanowisku.",
            "Długie wiersze zawijają się do szerokości okna, dlatego jeden akapit zajmuje kilka linii na ekranie.",
            "Każda zmiana ustawień jest zapisywana od razu i nie wymaga ponownego uruchamiania aplikacji.",
        ];
        return string.Join(" ", Enumerable.Range(0, sentences).Select(k => s[(seed + k) % s.Length]));
    }
}
