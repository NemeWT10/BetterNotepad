using System.Text.Json;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Changes of layout next to PowerPoint's (ref\behaviour of the slides corpus): which content goes into which placeholder.</summary>
public sealed class PowerPointLayoutTests
{
    private sealed record Holder(string Type, uint Index, bool Inherits);

    [Fact]
    public void ContentGoesWherePowerPointPutsIt()
    {
        if (PowerPointShapeTests.Folder is not { } folder) return;
        var root = Path.GetDirectoryName(Path.GetDirectoryName(folder)!)!;
        string deck = Path.Combine(root, "micro", "layout-change.pptx"), file = Path.Combine(root, "ref", "behaviour", "behaviour.json");
        if (!File.Exists(deck) || !File.Exists(file)) return;
        using var json = JsonDocument.Parse(File.ReadAllText(file));
        var bad = new List<string>();
        var compared = 0;
        foreach (var result in json.RootElement.GetProperty("layout-change").EnumerateObject())
        {
            if (!result.Name.StartsWith("layout", StringComparison.Ordinal)) continue;
            var dot = result.Name.IndexOf('.');
            int layout = int.Parse(result.Name[6..dot]), slide = int.Parse(result.Name[(dot + 1)..]);
            var (package, p) = SlideSamples.Open(deck);
            using (package)
            {
                var editor = new PresentationEditor(p, package);
                editor.SelectPage(p.Slides[slide - 1].Part);
                var filled = p.Slides[slide - 1].AllShapes().Where(static s => s.Placeholder is not null && s is not AutoShape { Text.IsEmpty: true }).Select(static s => s.Id).ToHashSet();
                editor.SetLayout(p.Masters[0].Layouts[layout - 1].Part);
                SlideDump.RoundTrip(editor);
                var ours = editor.Presentation.Slides[slide - 1].AllShapes().Where(static s => s.Placeholder is not null).ToList();
                var theirs = result.Value.GetProperty("holders").EnumerateArray().Where(static h => h.GetProperty("ph") is { ValueKind: JsonValueKind.Object } ph && ph.EnumerateObject().Any()).ToList();
                foreach (var id in filled) Compare($"shape {id}", Of(ours.Find(s => s.Id == id)), Of(theirs.Find(h => h.GetProperty("id").GetInt32() == id)));
                // new empty ones have ids of their own
                Compare("empty", string.Join(' ', ours.Where(s => !filled.Contains(s.Id)).Select(static s => Of(s)).Order()), string.Join(' ', theirs.Where(h => !filled.Contains(h.GetProperty("id").GetInt32())).Select(static h => Of(h)).Order()));

                void Compare(string what, string? a, string? b)
                {
                    compared++;
                    if (a != b) bad.Add($"{result.Name} {what}: ours {a}, PowerPoint {b}");
                }
            }
        }
        Assert.True(compared > 100, $"only {compared} compared");
        Assert.True(bad.Count == 0, string.Join('\n', bad));

        static string? Of(object? holder) => holder switch
        {
            Shape s => $"{s.Placeholder!.Type}/{s.Placeholder.Index}/{(s.OwnBox is null ? "layout" : "own")}",
            JsonElement { ValueKind: JsonValueKind.Object } h => $"{(h.GetProperty("ph").TryGetProperty("type", out var t) ? t.GetString() : "obj")}/{(h.GetProperty("ph").TryGetProperty("idx", out var i) ? i.GetString() : "0")}/{(h.GetProperty("box").ValueKind == JsonValueKind.String ? "layout" : "own")}",
            _ => null,
        };
    }
}
