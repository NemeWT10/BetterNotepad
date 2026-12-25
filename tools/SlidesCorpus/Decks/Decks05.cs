using SlidesCorpus.Xml;
using static SlidesCorpus.Xml.Txt;

namespace SlidesCorpus.Decks;

public static partial class Corpus
{
    private static Deck NotesComments(string name) => Discussed(name, true);

    private static Deck ClassicComments(string name) => Discussed(name, false);

    private static Deck Discussed(string name, bool modern)
    {
        var d = new Deck(name, modern ? "Plan kampanii – wersja do uwag" : "Plan kampanii – starsze komentarze")
        {
            ModernComments = modern, WithHandout = modern,
            About = modern ? "PL: speaker notes (formatted, long, lists), notes and handout masters, threaded comments with answers and a resolved one, on shapes and on whole slides, two authors" : "PL: the same talk with comments of the older kind (comment authors list, answers as separate comments), notes",
        };
        var s = d.Slide("title");
        var title = s.Title("Kampania wiosenna");
        s.Body(1, "Wersja robocza do uwag zespołu");
        s.Notes = "Dzień dobry wszystkim.\nDzisiaj pokazuję **pierwszą wersję**, uwagi proszę wpisywać w komentarzach.";
        s.Comments.Add(new Comment(0, "Czy możemy dodać podtytuł z datą?", 40, 40, [(1, "Good idea, I will add it after the meeting."), (0, "Dziękuję!")]) { Shape = title });
        s = d.Slide("obj");
        s.Title("Trzy cele");
        var body = s.Body(1, "Więcej zapytań ze strony: z 40 do 60 tygodniowo\nTańsza reklama: koszt zapytania poniżej 25 zł\nNowi partnerzy: co najmniej pięć umów");
        s.Notes = "Najpierw zapytać salę, który cel jest najważniejszy.\n- pierwszy cel zależy od nowej strony\n- drugi od wyboru gazet i portali\n-- wykres kosztów jest w załączniku\n- trzeci prowadzi *dział sprzedaży*\n\nJeżeli zabraknie czasu, pominąć szczegóły trzeciego celu i od razu przejść do harmonogramu. Notatki do tego slajdu są celowo długie, żeby na stronie notatek zajęły wiele wierszy i żeby było widać, jak tekst zawija się w wąskiej kolumnie pod obrazem slajdu.\n__Pamiętać o pytaniu o budżet.__";
        s.Comments.Add(new Comment(1, "Is 60 realistic? Last year we had 48 at best.", 500, 150, []) { Shape = body });
        s.Comments.Add(new Comment(0, "Proszę sprawdzić kwotę 25 zł w arkuszu.", 500, 220, [(1, "Checked, it is 24.60.")]) { Shape = body, Resolved = true });
        s = d.Slide("titleOnly");
        s.Title("Harmonogram");
        s.Table(66, 140, new TableSpec([138, 230, 230, 230], 40, "Miesiąc|Prasa|Internet|Wydarzenia\nmarzec|dwa artykuły|nowa strona|–\nkwiecień|wkładka w gazecie|reklamy lokalne|dzień otwarty\nmaj|–|krótkie filmy|targi") { Size = 16 });
        s.Notes = "Tabela wystarczy za komentarz.";
        s.Comments.Add(new Comment(0, "Cały slajd do uzgodnienia z panią Wymyśloną.", 10, 10, []));
        s = d.Slide("obj");
        s.Title("Slajd bez notatek i komentarzy");
        s.Body(1, "Zostaje na końcu\nMa tylko dwa punkty");
        return d;
    }

    private static Deck Sections(string name)
    {
        var d = new Deck(name, "Quarterly review with sections", "en-GB") { FirstNumber = 5, HideNumberOnTitle = true, About = "EN: four sections (one of a single slide), two hidden slides, numbering from 5, footers, fixed and automatic dates, no footer on title slides, a header-only slide" };
        const string footer = "Quarterly review – internal";
        void Add(string layout, string title, string body, bool hidden = false, string? date = "auto")
        {
            var s = d.Slide(layout);
            s.Title(title);
            if (body.Length > 0) s.Body(1, body);
            s.Hidden = hidden;
            if (layout != "title") s.Footer(date, footer, true);
        }
        Add("title", "Quarterly review", "Third quarter 2026");
        d.Sections.Add(("Start", 1));
        Add("secHead", "Sales", "What we sold and where");
        Add("obj", "Three good months", "July: 312 orders\nAugust: 298 orders\nSeptember: 377 orders");
        Add("obj", "Details for the board only", "Margins by customer\nOpen invoices older than sixty days", true, "30 September 2026");
        d.Sections.Add(("Sales & marketing", 3));
        Add("secHead", "People", "Who joined, who left");
        Add("obj", "New colleagues", "Two drivers\nOne designer\nA trainee in accounting", false, "30 September 2026");
        Add("titleOnly", "Backup: old organisation chart", "", true);
        d.Sections.Add(("People", 3));
        Add("obj", "Next steps", "Agree the budget by 15 October\nPrepare the winter price list\nBook the room for December", false, null);
        d.Sections.Add(("Zakończenie – ąęł", 1));
        return d;
    }

    private static Deck TransitionShow(string name)
    {
        var d = new Deck(name, "Przejścia slajdów") { About = "PL: one transition per slide: 30 basic ones in the old form, with exact length (p14:dur) and automatic advance, with sound, the 2010 set (p14), the 2013 set (p15), Morph; each with its fallback as PowerPoint writes it" };
        string[] tints = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
        Slide Next(string title, string transition)
        {
            var s = d.Slide("titleOnly");
            var i = d.Slides.Count;
            s.Background = Bg(Dml.Solid(tints[i % 6] + " lumMod=20000 lumOff=80000"));
            s.Title(title);
            s.Shape(i % 3 == 0 ? "ellipse" : i % 3 == 1 ? "roundRect" : "hexagon", 330, 180, 300, 200, P(i.ToString(), attrs: "algn=\"ctr\"", size: 60), new Look { Style = Dml.Style(tints[i % 6]) });
            s.Transition = transition;
            return s;
        }
        foreach (var t in new[] { "fade", "fade thruBlk=\"1\"", "cut", "cut thruBlk=\"1\"", "push", "push dir=\"u\"", "push dir=\"r\"", "wipe", "wipe dir=\"d\"", "split orient=\"vert\"", "split dir=\"in\"", "cover", "cover dir=\"rd\"", "pull", "pull dir=\"lu\"", "randomBar dir=\"vert\"", "blinds", "checker", "comb", "circle", "diamond", "plus", "dissolve", "wedge", "wheel spokes=\"1\"", "wheel spokes=\"4\"", "strips dir=\"rd\"", "zoom", "newsflash", "random" })
            Next(t.Replace("\"", ""), Transitions.Old(t, "slow"));
        Next("fade 1,75 s, samo po 3 s", Transitions.Timed("fade", 1750, 3));
        Next("push 0,4 s", Transitions.Timed("push dir=\"u\"", 400));
        Next("wipe szybkie, samo po 2 s, bez kliknięcia", Transitions.Old("wipe dir=\"r\"", "fast", 2, false));
        var loud = Next("fade z dźwiękiem", "");
        loud.Transition = Transitions.Old("fade", "med", sound: $"<p:sndAc><p:stSnd><p:snd r:embed=\"{loud.Links.Add("audio", d.Parts.Media(Media.Wav(1.2), "wav", "audio"))}\" name=\"akord.wav\"/></p:stSnd></p:sndAc>");
        foreach (var t in new[] { "vortex dir=\"r\"", "switch dir=\"r\"", "flip dir=\"r\"", "ripple", "honeycomb", "prism", "prism isContent=\"1\"", "doors dir=\"vert\"", "window dir=\"vert\"", "ferris dir=\"l\"", "gallery dir=\"l\"", "conveyor dir=\"l\"", "pan dir=\"u\"", "glitter pattern=\"hexagon\"", "warp dir=\"in\"", "flythrough", "flash", "shred", "reveal", "wheelReverse spokes=\"1\"" })
            Next("2010: " + t.Replace("\"", ""), Transitions.New("p14", t, 1500));
        foreach (var t in new[] { "fallOver", "drape", "curtains", "wind", "prestige", "fracture", "crush", "peelOff", "pageCurlDouble", "pageCurlSingle", "airplane", "origami" })
            Next("2013: " + t, Transitions.New("p15", $"prstTrans prst=\"{t}\"", 1250));
        Next("Morph", Transitions.Morph(2000));
        Next("Bez przejścia", "");
        return d;
    }

    private static Deck Animated(string name)
    {
        var d = new Deck(name, "Animations in a lesson about the water cycle", "en-GB") { About = "EN: animations: bullets by paragraph, entrance effects of ten kinds, emphasis, exits, with / after previous, delays, a motion path, a chart by series, a trigger, a slide starting by itself, transitions" };
        string T(string t) => P(t, attrs: "algn=\"ctr\"", size: 16);
        var s = d.Slide("title");
        s.Title("The water cycle");
        s.Body(1, "A lesson for the fifth form");
        s.Transition = Transitions.Old("fade");

        s = d.Slide("obj");
        s.Title("What happens to rain");
        var body = s.Body(1, "Rain falls on hills and fields\nPart of it runs into rivers\n- small streams first\n- then lakes and the sea\nPart of it sinks into the ground\nThe sun lifts it back into the air");
        var t = new Timing();
        // Second-level lines come together with the line above them.
        for (var i = 0; i < 6; i++) t.Add(body, "fade", i is 2 or 3 ? Start.With : Start.Click, paragraph: i);
        t.Build(body);
        s.Timing = t.ToString();
        s.Transition = Transitions.Old("push dir=\"u\"", "med");

        s = d.Slide("titleOnly");
        s.Title("Ways to come in", box: TopTitle);
        t = new Timing();
        (string What, string? Dir)[] ways = [("appear", null), ("fade", null), ("fly", "b"), ("fly", "l"), ("wipe", "l"), ("split", null), ("zoom", null), ("wheel", null), ("shape", null), ("random", null), ("blinds", null), ("fly", "t")];
        for (var i = 0; i < ways.Length; i++)
        {
            var id = s.Shape("roundRect", 70 + i % 4 * 210, 100 + i / 4 * 130, 180, 90, T(ways[i].What + (ways[i].Dir is { } side ? " " + side : "")), new Look { Style = Dml.Style("accent" + (i % 6 + 1)) });
            t.Add(id, ways[i].What, i % 4 == 0 ? Start.Click : i % 4 == 3 ? Start.With : Start.After, dir: ways[i].Dir, length: 500 + i % 3 * 250, delay: i % 4 == 3 ? 200 : 0);
            t.Build(id, "whole");
        }
        s.Timing = t.ToString();

        s = d.Slide("titleOnly");
        s.Title("Emphasis and leaving", box: TopTitle);
        t = new Timing();
        string[] stress = ["grow", "spin", "color", "transparency", "teeter"], leave = ["fade", "fly", "wipe", "zoom", "appear"];
        for (var i = 0; i < 5; i++)
        {
            var id = s.Shape("ellipse", 60 + i * 172, 100, 150, 110, T(stress[i]), new Look { Style = Dml.Style("accent1") });
            t.Add(id, stress[i], kind: "emph", length: 1000);
            t.Build(id, "whole");
        }
        for (var i = 0; i < 5; i++)
        {
            var id = s.Shape("rect", 60 + i * 172, 300, 150, 90, T("leaves: " + leave[i]), new Look { Style = Dml.Style("accent2") });
            t.Add(id, leave[i], i == 0 ? Start.Click : Start.After, "exit");
            t.Build(id, "whole");
        }
        s.Timing = t.ToString();

        s = d.Slide("titleOnly");
        s.Title("The journey of a drop", box: TopTitle);
        s.Shape("cloud", 640, 80, 240, 130, T("Cloud"), new Look { Style = Dml.Style("accent3") });
        s.Shape("wave", 60, 390, 840, 100, T("Sea"), new Look { Style = Dml.Style("accent5") });
        var drop = s.Shape("teardrop", 120, 350, 50, 50, "", new Look { Style = Dml.Style("accent1"), Rot = 315 });
        t = new Timing();
        t.Add(drop, "fade");
        t.Add(drop, "M 0 0 C 0.1 -0.35 0.35 -0.5 0.62 -0.42 E", Start.After, "path", 3000);
        t.Add(drop, "grow", Start.With, "emph", 1500, 500);
        t.Build(drop, "whole");
        s.Timing = t.ToString();

        s = d.Slide("titleOnly");
        s.Title("Rain in two towns", box: TopTitle);
        var chart = s.Chart(66, 90, 828, 380, new ChartSpec("col", null, ["Mar", "Apr", "May", "Jun"], new Series("Hilltown", [48, 61, 75, 82]), new Series("Seaport", [35, 41, 52, 60])) { AxisTitle = "mm" });
        t = new Timing();
        for (var i = -1; i < 2; i++) t.Add(chart, "wipe", i < 0 ? Start.Click : Start.After, dir: "b", target: $"<p:graphicEl><a:chart seriesIdx=\"{(i < 0 ? -3 : i)}\" categoryIdx=\"{(i < 0 ? -3 : -4)}\" bldStep=\"{(i < 0 ? "gridLegend" : "series")}\"/></p:graphicEl>");
        t.BuildGraphic(chart, "series");
        s.Timing = t.ToString();

        s = d.Slide("titleOnly");
        s.Title("Click the question to see the answer", box: TopTitle);
        var question = s.Shape("wedgeRoundRectCallout", 80, 120, 360, 120, T("How much of the water on Earth is fresh?"), new Look { Adj = "adj1=-20833;adj2=62500;adj3=16667", Style = Dml.Style("accent4") });
        var answer = s.Shape("roundRect", 520, 260, 300, 120, T("About three percent"), new Look { Style = Dml.Style("accent6") });
        t = new Timing();
        t.Trigger(question);
        t.Add(answer, "zoom");
        t.Build(answer, "whole");
        s.Timing = t.ToString();

        s = d.Slide("titleOnly");
        s.Title("Thank you for listening", box: (66, 180, 828, 80));
        var line = s.Connector(66, 270, 894, 270, Dml.Ln(4, "accent1"));
        t = new Timing();
        // Nobody clicks here: the first effect follows the transition by itself.
        t.Add(line, "wipe", Start.After, dir: "l", length: 1500);
        s.Timing = t.ToString();
        s.Transition = Transitions.Timed("fade", 2000, 6);
        return d;
    }

    private static byte[]? _film;

    /// <summary>The film is made once and kept beside the output: the encoder writes the time into it, so every run would give another file.</summary>
    private static byte[] Film()
    {
        var kept = Path.Combine(Program.Scratch, "tool", "film.mp4");
        if (_film is null && File.Exists(kept)) _film = File.ReadAllBytes(kept);
        if (_film is null) { Directory.CreateDirectory(Path.GetDirectoryName(kept)!); File.WriteAllBytes(kept, _film = Media.Mp4(Path.GetDirectoryName(kept)!)); }
        return _film;
    }

    private static Deck SoundFilm(string name)
    {
        var d = new Deck(name, "Dźwięk i film") { About = "PL: a sound (wav, 1.5 s) and a film (mp4, H.264, 3 s, 640 x 360) embedded, played on click, their still pictures, a second film started by itself" };
        var s = d.Slide("title");
        s.Title("Dźwięk i film");
        s.Body(1, "Krótkie pliki zrobione przez program");
        s = d.Slide("titleOnly");
        s.Title("Akord A-dur");
        var sound = s.Clip(Media.Wav(), "wav", Art.Poster("dźwięk", "1F618D", 200, 200), 430, 220, 100, 100, "akord.wav");
        s.TextBox(300, 340, 360, 40, P("Kliknij ikonę, aby posłuchać", attrs: "algn=\"ctr\"", size: 18), Box);
        var t = new Timing();
        t.Play(sound, false, 1500);
        s.Timing = t.ToString();
        s = d.Slide("titleOnly");
        s.Title("Odbijająca się piłka");
        var film = s.Clip(Film(), "mp4", Art.Poster("film, 3 sekundy", "145A32"), 200, 130, 560, 315, "piłka.mp4");
        t = new Timing();
        t.Play(film, true, 3000);
        s.Timing = t.ToString();
        s = d.Slide("twoObj");
        s.Title("Film obok tekstu");
        s.Body(1, "Film rusza zaraz po pokazaniu slajdu\nObraz ma proporcje 16:9");
        film = s.Clip(Film(), "mp4", Art.Poster("ten sam film", "7D3C98"), 486, 180, 408, 229.5, "piłka jeszcze raz.mp4");
        t = new Timing();
        t.Play(film, true, 3000, Start.After);
        s.Timing = t.ToString();
        return d;
    }
}
