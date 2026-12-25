using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Office.Tests.Ribbon;

/// <summary>The ribbons as data: every id has its texts in both languages, every icon exists, no shortcut takes AltGr letters.</summary>
public sealed class RibbonDefinitionTests
{
    private static readonly string[] Names = ["word", "sheet", "slides"];

    public static TheoryData<string> All => [.. Names];

    internal static RibbonDefinition Get(string name) => name switch { "word" => WordRibbon.Definition, "sheet" => SheetRibbon.Definition, _ => SlidesRibbon.Definition };

    internal static IEnumerable<RibbonItem> AllItems(RibbonDefinition d) => d.Quick.Concat(d.Tabs.SelectMany(d.Items));

    internal static IEnumerable<RibbonPart> AllParts(RibbonDefinition d) => AllItems(d).Where(i => i.Popup is not null).SelectMany(i => Parts(i.Popup!));

    private static IEnumerable<RibbonPart> Parts(RibbonPopup p) => p.Parts.SelectMany(part => Entries(part).Where(e => e.Popup is not null).SelectMany(e => Parts(e.Popup!)).Prepend(part));

    internal static RibbonEntry[] Entries(RibbonPart p) => p switch { EntriesPart x => x.Entries, CellsPart x => x.Entries, _ => [] };

    private static IEnumerable<string> TextKeys(RibbonDefinition d)
    {
        foreach (var t in d.Tabs)
        {
            yield return t.Id;
            foreach (var g in t.Groups)
            {
                yield return g.Id;
                if (g.Launcher is { } l) yield return l;
                foreach (var b in g.Blocks)
                    if (b is StackBlock { Caption: { } c }) yield return c;
            }
        }
        foreach (var i in AllItems(d)) yield return i.Id;
        foreach (var p in AllParts(d))
        {
            if (p.Heading is { } h) yield return h;
            if (p is ColorsPart c) yield return c.Empty;
            foreach (var e in Entries(p))
                if (e.Id.Length > 0) yield return e.Id;
        }
    }

    [Theory, MemberData(nameof(All))]
    public void Every_label_exists_in_both_languages(string name)
    {
        var missing = TextKeys(Get(name)).Distinct().Where(k => !RibbonTexts.All.TryGetValue(RibbonTexts.Prefix + k, out var t) || t.Pl.Length == 0 || t.En.Length == 0).ToList();
        Assert.Empty(missing);
    }

    [Fact]
    public void No_text_is_left_over()
    {
        var used = Names.SelectMany(n => TextKeys(Get(n))).ToHashSet();
        var left = RibbonTexts.All.Keys.Select(k => k[RibbonTexts.Prefix.Length..]).Where(k => Names.Any(n => k.StartsWith(n + ".", StringComparison.Ordinal)) && !used.Contains(k) && !(k.EndsWith(".tip", StringComparison.Ordinal) && used.Contains(k[..^4]))).ToList();
        Assert.Equal(["word.blankpage.remove"], left); // only in the context menu and in the app's palette
    }

    [Theory, MemberData(nameof(All))]
    public void Every_icon_exists(string name)
    {
        var d = Get(name);
        var icons = AllItems(d).Where(i => i.Kind != RibbonKind.Check).Select(i => i.Icon).Concat(d.Tabs.SelectMany(t => t.Groups).Select(g => g.Icon)).Concat(AllParts(d).SelectMany(Entries).Select(e => e.Icon).OfType<string>());
        Assert.Empty(icons.Distinct().Where(i => !IconArt.Has(i)).ToList());
    }

    [Theory, MemberData(nameof(All))]
    public void Shortcuts_leave_AltGr_alone(string name)
    {
        var d = Get(name);
        var keys = AllItems(d).Select(i => i.Keys).Concat(AllParts(d).SelectMany(Entries).Select(e => e.Keys)).OfType<string>();
        Assert.DoesNotContain(keys, k => k.Contains("Ctrl+Alt", StringComparison.Ordinal) || k.Contains("Ctrl+Shift+Alt", StringComparison.Ordinal));
    }

    [Theory, MemberData(nameof(All))]
    public void Commands_are_listed_once_with_their_value_type(string name)
    {
        var commands = Get(name).Commands();
        Assert.Equal(commands.Count, commands.Select(c => c.Id).Distinct().Count());
        Assert.All(commands, c => Assert.StartsWith(name + ".", c.Id));
        Assert.Contains(commands, c => c.Id == name + ".bold" && c.Value == "");
        Assert.Contains(commands, c => c.Id == name + ".font.size" && c.Value == "double");
        Assert.Contains(commands, c => c.Id == name + ".font.color" && c.Value == "RibbonColor");
    }

    [Theory]
    [InlineData("word")]
    [InlineData("slides")]
    public void The_equation_tab_offers_every_category_of_the_gallery_once(string name)
    {
        var d = Get(name);
        var tab = d.Tabs.First(static t => t.Context == "equation");
        var offered = d.Items(tab).Where(static i => i.Popup is not null).SelectMany(static i => i.Popup!.Parts).OfType<EquationsPart>().Select(static p => p.Category).Order().ToList();
        Assert.Equal(BetterNotepad.Office.Equations.MathGallery.Structures.Select(static c => c.Key).Order().ToList(), offered);
    }

    [Fact]
    public void Commands_nobody_connected_are_disabled_and_listed()
    {
        var ran = 0;
        var c = new RibbonCommands().Add("word.cut", () => ran++).Add<double>("word.font.size", v => ran += (int)v, () => RibbonState.Of(11.0));
        IRibbonCommands i = c;
        Assert.False(i.State("word.copy").Enabled);
        Assert.Equal(11.0, i.State("word.font.size").Value);
        i.Execute("word.cut", null);
        i.Execute("word.copy", null);
        i.Execute("word.font.size", "not a number");
        i.Execute("word.font.size", 5.0);
        Assert.Equal(6, ran);
        var missing = c.Missing(WordRibbon.Definition);
        Assert.Contains("word.copy", missing);
        Assert.DoesNotContain("word.cut", missing);
    }
}
