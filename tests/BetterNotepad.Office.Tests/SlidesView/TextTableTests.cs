using System.Text.RegularExpressions;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>Every text the view asks for exists in both languages.</summary>
public sealed partial class TextTableTests
{
    [GeneratedRegex("[Ll]abels(?<how>\\.Format|\\.Count)?[\\[(]\"(?<id>[^\"]+)\"")]
    private static partial Regex Asked();

    [GeneratedRegex("\\b(?:E|Sub)\\(\"(?<id>slides\\.[^\"]+)\"")]
    private static partial Regex Entries();

    /// <summary>Rows of the side panels name their texts without the common start.</summary>
    [GeneratedRegex("(?<![.\\w])(?:Section|Number|Color|Check|Choice|Button|Note|Lines|Row)\\(\"(?<id>[a-z.0-9]+)\"(?=[,)])")]
    private static partial Regex PaneRows();

    /// <summary>Commands the context menus of the view name.</summary>
    internal static IEnumerable<string> MenuEntries() => Sources().SelectMany(static s => Entries().Matches(s)).Select(static m => m.Groups["id"].Value).Distinct();

    private static IEnumerable<string> Panes() => Sources().Where(static s => s.Contains(": RowsPart(", StringComparison.Ordinal));

    private static IEnumerable<string> Sources()
    {
        // the shared panels ask the labels of the view they stand in
        var src = Path.GetFullPath(Path.Combine(SlidesHarness.Here(), "..", "..", "..", "src"));
        return new[] { Path.Combine(src, "BetterNotepad.Slides.Wpf", "View"), Path.Combine(src, "BetterNotepad.Office.Wpf", "Viewing") }.Where(Directory.Exists).SelectMany(static f => Directory.EnumerateFiles(f, "*.cs", SearchOption.AllDirectories)).Select(File.ReadAllText);
    }

    [Fact]
    public void Texts_are_there_in_Polish_and_English()
    {
        var missing = new SortedSet<string>();
        foreach (var source in Sources())
        {
            foreach (Match m in Asked().Matches(source))
            {
                var id = m.Groups["id"].Value;
                // "problem." + name: checked below
                if (id.EndsWith('.')) continue;
                foreach (var key in m.Groups["how"].Value == ".Count" ? new[] { id + ".1", id + ".2", id + ".5" } : [id])
                    if (!SlidesViewTexts.All.TryGetValue(SlidesViewTexts.Prefix + key, out var t) || t.Pl.Length == 0 || t.En.Length == 0) missing.Add(key);
            }
            foreach (Match m in Entries().Matches(source))
                if (!RibbonTexts.All.ContainsKey(RibbonTexts.Prefix + m.Groups["id"].Value) && !SlidesViewTexts.All.ContainsKey(SlidesViewTexts.Prefix + m.Groups["id"].Value)) missing.Add(m.Groups["id"].Value);
        }
        foreach (var id in Panes().SelectMany(static s => PaneRows().Matches(s)).Select(static m => m.Groups["id"].Value))
            if (!SlidesViewTexts.All.ContainsKey(SlidesViewTexts.Prefix + "pane." + id)) missing.Add("pane." + id);
        foreach (var p in Enum.GetNames<SlideEditProblem>())
            if (!SlidesViewTexts.All.ContainsKey(SlidesViewTexts.Prefix + "problem." + char.ToLowerInvariant(p[0]) + p[1..])) missing.Add("problem." + p);
        Assert.True(missing.Count == 0, "Missing: " + string.Join(", ", missing));
    }
}
