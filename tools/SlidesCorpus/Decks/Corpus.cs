using SlidesCorpus.Xml;

namespace SlidesCorpus.Decks;

/// <summary>All presentations by file name; each is made when it is written.</summary>
public static partial class Corpus
{
    /// <summary>Name, how to make it. The order is that of the index.</summary>
    public static readonly List<(string Name, Func<string, Deck> Make)> Full =
    [
        ("01-thesis-defence", Thesis), ("02-company-report", Report), ("03-tables", Tables), ("04-shapes", Shapes), ("05-connectors-groups", Connectors),
        ("06-pictures", Pictures), ("07-smartart", SmartArts), ("08-text-stress", TextStress), ("09-themes-masters", Themes), ("10-standard-4x3", FourByThree), ("11-portrait-poster", Portrait),
        ("12-notes-comments", NotesComments), ("12-comments-classic", ClassicComments), ("13-sections-hidden", Sections), ("14-transitions", TransitionShow), ("15-animations", Animated), ("16-sound-film", SoundFilm),
        ("17-long", Long), ("18-heavy-pictures", Heavy), ("19-wordart-scripts", WordArt), ("20-dark-variants", Dark), ("21-equations", Equations), ("22-powerpoint-2007", Old), ("23-template", Template), ("23-show", ShowFile), ("23-macros", Macros),
    ];

    /// <summary>One-rule files.</summary>
    public static readonly List<(string Name, Func<string, Deck> Make)> Micro = [];

    /// <summary>A label in small gray letters, used to say what is shown.</summary>
    private static void Label(ShapeTree s, double x, double y, double w, string text, double size = 10, string align = "ctr") =>
        s.TextBox(x, y, w, size * 1.2 + 4, Txt.P(text, attrs: $"algn=\"{align}\"", size: size, color: "tx1 lumMod=65000 lumOff=35000"), new Look { BodyAttrs = "wrap=\"square\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" rtlCol=\"0\"", BodyInner = "<a:noAutofit/>" });

    private static readonly Look Box = new() { BodyAttrs = "wrap=\"square\" rtlCol=\"0\"", BodyInner = "<a:spAutoFit/>" };
}
