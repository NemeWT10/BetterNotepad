using System.Text.RegularExpressions;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>No text of a pivot table is missing in either language, and every command of the ribbon is connected.</summary>
public sealed class PivotTextTests
{
    [Fact]
    public void EveryNameOfAListHasItsText()
    {
        IEnumerable<string> keys = Enum.GetNames<PivotFunction>().Select(static f => "fn." + f).Concat(Enum.GetNames<PivotShowAs>().Select(static f => "as." + f)).Concat(Enum.GetNames<PivotRefusal>().Select(static f => "no." + f))
            .Concat(Enum.GetNames<PivotForm>().Select(static f => "form." + f)).Concat(Enum.GetNames<PivotDateUnits>().Where(static u => u != "None").Select(static f => "unit." + f)).Concat(Enum.GetNames<TimelineLevel>().Select(static f => "timeline." + f.ToLowerInvariant()))
            .Concat(new[] { "page", "column", "row", "value" }.SelectMany(static a => new[] { "area." + a, "to." + a, "move." + a }))
            .Concat(Enum.GetValues<PivotFilterKind>().Where(static k => k is < PivotFilterKind.Percent or > PivotFilterKind.Sum and < PivotFilterKind.Q1).Select(static k => "op." + k));
        Assert.Empty(keys.Where(static k => !SheetTexts.All.TryGetValue("sheet.view.pivot." + k, out var t) || t.Pl.Length == 0 || t.En.Length == 0));
    }

    /// <summary>What the code asks for by a whole name is there; what is put together from parts is checked above.</summary>
    [Fact]
    public void EveryTextTheCodeNamesExists()
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root is not null && !File.Exists(Path.Combine(root.FullName, "BetterNotepad.sln"))) root = root.Parent;
        if (root is null) return;
        var missing = new SortedSet<string>();
        foreach (var file in Directory.EnumerateFiles(Path.Combine(root.FullName, "src", "BetterNotepad.Sheet.Wpf"), "*.cs", SearchOption.AllDirectories))
        {
            if (file.Contains(Path.DirectorySeparatorChar + "obj" + Path.DirectorySeparatorChar)) continue;
            var text = File.ReadAllText(file);
            var found = Regex.Matches(text, "\"(pivot\\.[A-Za-z0-9.]*[A-Za-z0-9])\"").Select(static m => m.Groups[1].Value).Concat(Regex.Matches(text, "(?:PivotCheck|\\bC)\\(\"(\\w+)\"").Select(static m => "pivot.set." + m.Groups[1].Value))
                .Concat(Regex.Matches(text, "PivotPage\\(\"([\\w.]+)\"").Select(static m => "pivot." + m.Groups[1].Value));
            foreach (var k in found)
                if (!SheetTexts.All.ContainsKey("sheet.view." + k)) missing.Add(k);
        }
        // names of icons and of forms, not texts
        missing.ExceptWith(["pivot.rows", "pivot.columns", "pivot.chart", "pivot.field"]);
        Assert.Empty(missing);
    }

    [Fact]
    public void EveryCommandOfTheTabsIsConnected() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        var missing = SheetCommands.Connect(h.View).Missing(SheetRibbon.Definition).Where(static c => c.Contains("pivot") || c.Contains("slicer") || c.Contains("timeline"));
        Assert.Empty(missing);
    });
}
