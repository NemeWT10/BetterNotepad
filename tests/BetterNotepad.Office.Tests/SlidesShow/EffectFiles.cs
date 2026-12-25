using System.Text.Json;
using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Office.Tests.Slides;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.Show.Engine;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>Animations and transitions as PowerPoint writes them (ref\effects of the corpus, when it is on this computer) and small ones written here.</summary>
internal static class EffectFiles
{
    private static readonly string Names = $"xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:p=\"{Namespaces.P}\"";

    public static string? Folder => SlideSamples.CorpusFiles().Select(static f => Path.Combine(Path.GetDirectoryName(Path.GetDirectoryName(f))!, "ref", "effects")).Where(Directory.Exists).FirstOrDefault();

    public static TheoryData<string> Animations()
    {
        var data = new TheoryData<string>();
        if (Folder is { } folder)
            foreach (var f in Directory.EnumerateFiles(Path.Combine(folder, "animations"), "*.xml").Order(StringComparer.Ordinal)) data.Add(Path.GetFileNameWithoutExtension(f));
        if (data.Count == 0) data.Add("");
        return data;
    }

    public static SlideTiming Animation(string name) => Timing(File.ReadAllText(Path.Combine(Folder!, "animations", name + ".xml")));

    public static SlideTiming Timing(string xml) => SlideTiming.Read(Fragment.Parse($"<p:sld {Names}>{xml[xml.IndexOf("<p:timing", StringComparison.Ordinal)..]}</p:sld>"));

    /// <summary>A presentation whose first slide gets other animations.</summary>
    public static byte[] WithTiming(byte[] deck, string timing)
    {
        using var package = BetterNotepad.Office.Package.OfficePackage.Open(deck);
        var xml = package.ReadText("ppt/slides/slide1.xml");
        var from = xml.IndexOf("<p:timing", StringComparison.Ordinal);
        if (from >= 0) xml = xml.Remove(from, xml.IndexOf("</p:timing>", StringComparison.Ordinal) + 11 - from);
        var at = xml.IndexOf("</p:clrMapOvr>", StringComparison.Ordinal);
        at = at < 0 ? xml.IndexOf("</p:cSld>", StringComparison.Ordinal) + 9 : at + 14;
        package.SetText("ppt/slides/slide1.xml", xml.Insert(at, timing));
        return package.ToBytes();
    }

    /// <summary>Transition elements by their number in PowerPoint's list.</summary>
    public static IReadOnlyList<(int Value, string Xml)> Transitions()
    {
        if (Folder is not { } folder) return [];
        using var all = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "transitions.json")));
        return [.. all.RootElement.EnumerateArray().Where(static e => e.TryGetProperty("value", out _)).Select(static e => (e.GetProperty("value").GetInt32(), e.GetProperty("xml").GetString()!))];
    }

    public static Transition? TransitionOf(string xml) => Transition.Read(Fragment.Parse($"<p:sld {Names} xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\" xmlns:p15=\"http://schemas.microsoft.com/office/powerpoint/2012/main\">{xml}</p:sld>"));

    // ───────────── animations written here ─────────────

    /// <summary>One effect as it stands in the main sequence.</summary>
    public static string Effect(string behaviors, string start = "clickEffect", string kind = "entr", int preset = 1, double delay = 0, string attributes = "", string more = "") =>
        $"<p:par><p:cTn id=\"9\" presetID=\"{preset}\" presetClass=\"{kind}\" presetSubtype=\"0\" fill=\"hold\" {attributes} nodeType=\"{start}\"><p:stCondLst><p:cond delay=\"{delay}\"/></p:stCondLst>{more}<p:childTnLst>{behaviors}</p:childTnLst></p:cTn></p:par>";

    public static string Target(int shape, string inside = "") => $"<p:tgtEl><p:spTgt spid=\"{shape}\">{inside}</p:spTgt></p:tgtEl>";

    public static string Paragraphs(int from, int to) => $"<p:txEl><p:pRg st=\"{from}\" end=\"{to}\"/></p:txEl>";

    public static string Appear(int shape, string inside = "", string value = "visible") =>
        $"<p:set><p:cBhvr><p:cTn id=\"6\" dur=\"1\" fill=\"hold\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst></p:cTn>{Target(shape, inside)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"{value}\"/></p:to></p:set>";

    public static string FadeIn(int shape, double ms, string inside = "") => $"{Appear(shape, inside)}<p:animEffect transition=\"in\" filter=\"fade\"><p:cBhvr><p:cTn id=\"7\" dur=\"{ms}\"/>{Target(shape, inside)}</p:cBhvr></p:animEffect>";

    public static string Filter(int shape, string filter, double ms, bool enters = true) => (enters ? Appear(shape) : "")
        + $"<p:animEffect transition=\"{(enters ? "in" : "out")}\" filter=\"{filter}\"><p:cBhvr><p:cTn id=\"7\" dur=\"{ms}\"/>{Target(shape)}</p:cBhvr></p:animEffect>"
        + (enters ? "" : $"<p:set><p:cBhvr><p:cTn id=\"6\" dur=\"1\" fill=\"hold\"><p:stCondLst><p:cond delay=\"{ms - 1}\"/></p:stCondLst></p:cTn>{Target(shape)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val=\"hidden\"/></p:to></p:set>");

    public static string Command(int shape, string command) => $"<p:cmd type=\"call\" cmd=\"{command}\"><p:cBhvr><p:cTn id=\"8\" dur=\"1\" fill=\"hold\"/>{Target(shape)}</p:cBhvr></p:cmd>";

    /// <summary>p:timing with the effects in the order given; each one that starts on a click opens a new group, as PowerPoint writes it.</summary>
    /// <param name="besides">What stands beside the main sequence: triggered sequences, media.</param>
    public static string TimingXml(string besides, params string[] effects)
    {
        var groups = new List<List<string>>();
        foreach (var e in effects)
        {
            if (groups.Count == 0 || e.Contains("nodeType=\"clickEffect\"")) groups.Add([]);
            groups[^1].Add(e);
        }
        return $"<p:timing><p:tnLst><p:par><p:cTn id=\"1\" dur=\"indefinite\" nodeType=\"tmRoot\"><p:childTnLst><p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"2\" dur=\"indefinite\" nodeType=\"mainSeq\"><p:childTnLst>{string.Concat(groups.Select(Group))}</p:childTnLst></p:cTn></p:seq>{besides}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>";
    }

    public static string Triggered(int by, params string[] effects) =>
        $"<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"20\" fill=\"hold\" nodeType=\"interactiveSeq\"><p:stCondLst><p:cond evt=\"onClick\" delay=\"0\">{Target(by)}</p:cond></p:stCondLst><p:childTnLst>{string.Concat(effects.Select(static e => Group([e])))}</p:childTnLst></p:cTn></p:seq>";

    private static string Group(IEnumerable<string> effects) =>
        $"<p:par><p:cTn id=\"3\" fill=\"hold\"><p:stCondLst><p:cond delay=\"indefinite\"/></p:stCondLst><p:childTnLst>{string.Concat(effects.Select(static e => $"<p:par><p:cTn id=\"4\" fill=\"hold\"><p:childTnLst>{e}</p:childTnLst></p:cTn></p:par>"))}</p:childTnLst></p:cTn></p:par>";
}

/// <summary>A slide of 960 × 540 points with a box of 240 × 120 at (120, 60) for every shape, three paragraphs of eight letters in two words each.</summary>
internal sealed class FakeStage : IEffectStage
{
    public static readonly Rect Box = new(120, 60, 240, 120);

    public Size Size => new(960, 540);
    public bool Has(int shape) => shape is > 0 and < 100;
    public int ParagraphsOf(int shape) => 3;

    /// <summary>The box has a fill.</summary>
    public bool Filled { get; init; } = true;

    public bool HasBody(int shape) => Filled;

    public Rect BoxOf(EffectTarget t) => t.IsText ? new Rect(Box.X, Box.Y + t.FirstParagraph * 40, Box.Width, (t.LastParagraph - t.FirstParagraph + 1) * 40) : Box;

    public IReadOnlyList<Rect> PartsOf(EffectTarget t, IterationKind kind)
    {
        var (first, last) = t.IsText ? (t.FirstParagraph, t.LastParagraph) : (0, 2);
        var n = kind == IterationKind.Letter ? 8 : 2;
        return [.. Enumerable.Range(first, last - first + 1).SelectMany(p => Enumerable.Range(0, n).Select(i => new Rect(Box.X + Box.Width / n * i, Box.Y + p * 40, Box.Width / n, 40)))];
    }

    public Rgba? ColorOf(XElem color) => Theme.Default.DrawingColor(color);
}
