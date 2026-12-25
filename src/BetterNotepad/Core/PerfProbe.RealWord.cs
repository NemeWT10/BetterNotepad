using System.Diagnostics;
using System.IO;
using BetterNotepad.Modules.Office;
using BetterNotepad.Pdf;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Core;

/// <summary>
/// Scenario <c>realword</c>: a document printed into a PDF, the PDF turned into a document by the installed Word the way the program does it, and that
/// opened in a tab. Starts Word for some seconds: only on purpose, while no other script drives Word, and never as a part of other scenarios.
/// </summary>
internal static partial class PerfProbe
{
    private static async Task RunRealWord(MainWindow w, string[] files)
    {
        if (!WordConverter.IsWordInstalled)
        {
            Line("real Word: not installed");
            return;
        }
        foreach (var f in files)
        {
            if (await OpenTimed(w, f, record: false) is not { State: OfficeState.Ready } || w.ActiveView is not OfficeDocumentView { Content: { } content }) continue;
            var pdf = Path.Combine(AppEnv.LocalDir, Path.GetFileNameWithoutExtension(f) + ".pdf");
            var docx = Path.Combine(AppEnv.LocalDir, Path.GetFileNameWithoutExtension(f) + " from pdf.docx");
            await content.ShowPrintAsync(Path.GetFileName(f), f);
            await Settle(w, 1500);
            if (OfficeProbe.PrintPanel(content) is { } panel) await panel.SavePdfAsync(pdf);
            OfficeProbe.EndPrint(content);

            // numbers of processes only: whose windows they have is nobody's business here
            static HashSet<int> Words() => [.. Process.GetProcessesByName("WINWORD").Select(static p => { using (p) return p.Id; })];
            var before = Words();
            var started = new HashSet<int>();
            var sw = Stopwatch.StartNew();
            var work = WordConverter.TryWithMsWordAsync(pdf, docx);
            while (!work.IsCompleted)
            {
                started.UnionWith(Words().Except(before));
                await Wait(100);
            }
            var result = await work;
            Line($"real Word: {result.Status} by {result.Method} in {sw.Elapsed.TotalSeconds:0.0} s, {(File.Exists(docx) ? new FileInfo(docx).Length : 0)} bytes{(result.Detail is { } why ? ": " + why : "")}");
            for (var i = 0; i < 300 && Words().Overlaps(started); i++) await Wait(100);
            var after = Words();
            Line($"real Word: {before.Count} processes before, {started.Count} started by us, {started.Count(after.Contains)} of them left after {sw.Elapsed.TotalSeconds:0.0} s, {before.Count(after.Contains)} of the earlier ones still there; ours: {string.Join(", ", started)}");
            if (!result.Success) continue;
            var doc = await OpenTimed(w, docx, record: false);
            var lines = doc?.Session is { } s ? OfficeProbe.Lines(s) : [];
            Line($"real Word: the new document is {doc?.State}, {lines.Count} paragraphs with text, first: {lines.FirstOrDefault(static l => l.Trim().Length > 0)}");
        }
    }
}
