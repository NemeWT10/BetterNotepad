using System.Diagnostics;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;
using Xunit.Abstractions;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>
/// Costs in a document of about 60 pages. The limits are generous (other work may run on the machine); the numbers printed are what
/// to look at, in a Release build.
/// </summary>
public class SpeedTests(ITestOutputHelper output)
{
    private static double Best(int times, Action what)
    {
        var best = double.MaxValue;
        for (var i = 0; i < times; i++)
        {
            var at = Stopwatch.GetTimestamp();
            what();
            best = Math.Min(best, Stopwatch.GetElapsedTime(at).TotalMilliseconds);
        }
        return best;
    }

    [Fact]
    public void Typing_and_saving_a_long_document()
    {
        using var p = Samples.Long(1500);
        var d = WordReader.Read(p);
        var e = new DocumentEditor(d, p);
        var middle = d.Paragraphs(StoryId.Body).ElementAt(700);
        e.Select(new DocPosition(StoryId.Body, middle.Path, 40));
        const int n = 2000;
        for (var i = 0; i < 500; i++) e.TypeText("a"); // warm up
        var typing = Best(5, () => { for (var i = 0; i < n; i++) e.TypeText("x"); }) / n;
        var enter = Best(5, () => { for (var i = 0; i < 100; i++) e.InsertParagraph(); }) / 100;
        var back = Best(5, () => { for (var i = 0; i < 100; i++) e.Backspace(); }) / 100;
        var cell = d.Paragraphs(StoryId.Body).First(x => x.Path.InTable);
        e.Select(new DocPosition(StoryId.Body, cell.Path, 0));
        var table = Best(5, () => { for (var i = 0; i < 200; i++) e.TypeText("x"); }) / 200;
        var state = Best(20, () => e.GetFormat());
        e.Select(new DocRange(d.Start(StoryId.Body), e.Document.End(StoryId.Body)));
        var whole = Best(5, () => e.GetFormat());
        var bold = Best(5, e.ToggleBold);
        while (e.Undo())
        {
        }
        e.Select(new DocPosition(StoryId.Body, middle.Path, 40));
        e.TypeText("one edit");
        var save = Best(10, () => WordWriter.Save(e.Document, p));
        var read = Best(10, () => WordReader.Read(p));
        var find = Best(10, () => e.Find(new FindOptions("exercitation")));
        output.WriteLine($"{d.Paragraphs(StoryId.Body).Count()} paragraphs, {d.Body.Blocks.Length} blocks, {p.SizeOf(d.Part) / 1024} KB of XML");
        output.WriteLine($"type a character {typing * 1000:0.0} µs, in a table {table * 1000:0.0} µs, Enter {enter * 1000:0.0} µs, Backspace {back * 1000:0.0} µs, toolbar state {state * 1000:0.0} µs");
        output.WriteLine($"save after one edit {save:0.0} ms, read {read:0.0} ms, find {find:0.0} ms, with all text selected: bold {bold:0.0} ms, toolbar state {whole:0.0} ms");
        Assert.True(typing < 1, $"a character took {typing:0.00} ms");
        Assert.True(save < 500, $"saving took {save:0} ms");
    }

    [Fact]
    public void Saving_the_corpus()
    {
        foreach (var file in Samples.CorpusFiles)
        {
            using var p = OfficePackage.Open(file);
            var d = WordReader.Read(p);
            var e = new DocumentEditor(d, p);
            e.TypeText("x");
            byte[] bytes = [];
            var ms = Best(5, () => bytes = WordWriter.Save(e.Document, p));
            output.WriteLine($"{Path.GetFileName(file)}: {ms:0.0} ms, {bytes.Length / 1024} KB");
            if (Environment.GetEnvironmentVariable("BN_KEEP") is { Length: > 0 } folder) File.WriteAllBytes(Path.Combine(folder, Path.GetFileNameWithoutExtension(file) + "-edit.docx"), bytes);
            Assert.True(ms < 1000);
        }
    }
}
