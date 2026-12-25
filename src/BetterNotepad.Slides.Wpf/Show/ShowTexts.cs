using System.Globalization;
using BetterNotepad.Office.Wpf.Viewing;

namespace BetterNotepad.Slides.Wpf.Show;

/// <summary>All texts of the slide show and the presenter view in Polish and English; the app adds them to its resources under these keys.</summary>
public static class ShowTexts
{
    public const string Prefix = "slideshow.";

    private static Dictionary<string, (string Pl, string En)>? _all;

    /// <summary>Key with prefix → texts.</summary>
    public static IReadOnlyDictionary<string, (string Pl, string En)> All => _all ??= Make().ToDictionary(static t => Prefix + t.Key, static t => t.Value, StringComparer.Ordinal);

    private static Dictionary<string, (string Pl, string En)> Make() => new()
    {
        ["title"] = ("Pokaz slajdów", "Slide show"), ["title.presenter"] = ("Widok prezentera", "Presenter view"), ["title.practice"] = ("Widok prezentera – próba", "Presenter view – practice"),
        ["end"] = ("Koniec pokazu. Kliknij, aby zakończyć.", "End of the show. Click to exit."), ["paused"] = ("Wstrzymano", "Paused"),
        ["goto"] = ("Slajd {0} – Enter", "Slide {0} – Enter"), ["goto.none"] = ("Nie ma slajdu {0}", "There is no slide {0}"),

        // the bar and the menus
        ["next"] = ("Następny", "Next"), ["previous"] = ("Poprzedni", "Previous"), ["lastviewed"] = ("Ostatnio wyświetlany", "Last viewed"), ["tools"] = ("Wskaźnik i pióro", "Pointer and pen"), ["grid"] = ("Wszystkie slajdy", "All slides"),
        ["zoom"] = ("Powiększ", "Zoom in"), ["zoom.off"] = ("Cały slajd", "Whole slide"), ["more"] = ("Więcej", "More"), ["close"] = ("Zakończ pokaz", "End show"), ["pause"] = ("Wstrzymaj", "Pause"), ["go"] = ("Wznów", "Resume"),
        ["arrow"] = ("Strzałka", "Arrow"), ["laser"] = ("Wskaźnik laserowy", "Laser pointer"), ["pen"] = ("Pióro", "Pen"), ["marker"] = ("Zakreślacz", "Highlighter"), ["eraser"] = ("Gumka", "Eraser"), ["erase"] = ("Usuń rysunki ze slajdu", "Erase drawings on this slide"),
        ["ink.hide"] = ("Ukryj rysunki", "Hide drawings"), ["ink.show"] = ("Pokaż rysunki", "Show drawings"), ["color"] = ("Kolor {0}", "Color {0}"),
        ["black"] = ("Czarny ekran", "Black screen"), ["white"] = ("Biały ekran", "White screen"), ["screen.back"] = ("Pokaż slajd", "Show the slide"), ["help"] = ("Klawisze", "Keys"),
        ["presenter.open"] = ("Pokaż widok prezentera", "Show presenter view"), ["presenter.close"] = ("Ukryj widok prezentera", "Hide presenter view"), ["swap"] = ("Zamień ekrany", "Swap screens"), ["audience.on"] = ("Publiczność: {0}", "Audience: {0}"),

        // presenter view
        ["now"] = ("Teraz", "Now"), ["nextslide"] = ("Następny slajd", "Next slide"), ["nextstep"] = ("Następny krok", "Next step"), ["nextend"] = ("Koniec pokazu", "End of the show"), ["notes"] = ("Notatki", "Notes"), ["notes.none"] = ("Ten slajd nie ma notatek.", "No notes on this slide."),
        ["notes.larger"] = ("Większe notatki", "Larger notes"), ["notes.smaller"] = ("Mniejsze notatki", "Smaller notes"), ["counter"] = ("Slajd {0} z {1}", "Slide {0} of {1}"), ["steps"] = ("krok {0} z {1}", "step {0} of {1}"),
        ["timer"] = ("Czas pokazu", "Time of the talk"), ["timer.pause"] = ("Zatrzymaj czas", "Stop the time"), ["timer.go"] = ("Wznów czas", "Go on counting"), ["timer.reset"] = ("Licz czas od nowa", "Start the time again"), ["clock"] = ("Godzina", "Time of day"),
        ["audience.black"] = ("Publiczność widzi czarny ekran", "The audience sees a black screen"), ["audience.white"] = ("Publiczność widzi biały ekran", "The audience sees a white screen"), ["audience.none"] = ("Próba: nikt inny tego nie widzi", "Practice: nobody else sees this"),
        ["hidden"] = ("Ukryty", "Hidden"), ["section"] = ("Sekcja: {0}", "Section: {0}"), ["back"] = ("Wróć do slajdu", "Back to the slide"), ["screen.lost"] = ("Ekran publiczności został odłączony", "The audience's screen was unplugged"),

        // films and sounds
        ["media.failed"] = ("Nie można odtworzyć: {0}", "Cannot be played: {0}"), ["volume"] = ("Głośność {0} %", "Volume {0} %"), ["muted"] = ("Wyciszono", "Muted"),
        ["check.linked"] = ("Slajd {0}: „{1}” nie jest zapisany w prezentacji, na innym komputerze go zabraknie.", "Slide {0}: “{1}” is not stored in the presentation and will be missing on another computer."),
        ["check.missing"] = ("Slajd {0}: nie znaleziono pliku „{1}”.", "Slide {0}: the file “{1}” was not found."), ["check.format"] = ("Slajd {0}: Windows nie odtwarza plików takich jak „{1}”.", "Slide {0}: Windows does not play files like “{1}”."),
        ["check.codec"] = ("Slajd {0}: „{1}” używa kompresji {2}, której wiele komputerów nie odtwarza.", "Slide {0}: “{1}” uses the {2} compression, which many computers cannot play."), ["check.refused"] = ("Slajd {0}: nie udało się otworzyć „{1}”.", "Slide {0}: “{1}” could not be opened."),

        // the list of keys
        ["keys.title"] = ("Klawisze pokazu", "Keys of the show"), ["keys.close"] = ("Esc lub kliknięcie zamyka tę listę", "Esc or a click closes this list"),
        ["keys.next"] = ("następny krok lub slajd", "next step or slide"), ["keys.previous"] = ("poprzedni krok lub slajd", "previous step or slide"), ["keys.goto"] = ("przejdź do slajdu o tym numerze", "go to the slide with this number"), ["keys.ends"] = ("pierwszy / ostatni slajd", "first / last slide"),
        ["keys.grid"] = ("wszystkie slajdy", "all slides"), ["keys.zoom"] = ("powiększ / pomniejsz", "zoom in / out"), ["keys.hidden"] = ("następny slajd, także ukryty", "next slide, even if hidden"), ["keys.black"] = ("czarny / biały ekran", "black / white screen"),
        ["keys.pause"] = ("wstrzymaj / wznów", "pause / resume"), ["keys.pen"] = ("pióro / zakreślacz / gumka", "pen / highlighter / eraser"), ["keys.laser"] = ("wskaźnik laserowy", "laser pointer"), ["keys.arrow"] = ("zwykła strzałka", "ordinary arrow"),
        ["keys.erase"] = ("usuń rysunki ze slajdu", "erase the drawings"), ["keys.ink"] = ("pokaż / ukryj rysunki", "show / hide the drawings"), ["keys.media"] = ("film: odtwórz / zatrzymaj, głośność, wycisz", "film: play / pause, volume, mute"),
        ["keys.links"] = ("następny link, otwórz", "next link, open it"), ["keys.swap"] = ("zamień ekrany", "swap the screens"), ["keys.end"] = ("zakończ", "end"),
        ["key.space"] = ("Spacja", "Space"), ["key.number"] = ("numer + Enter", "number + Enter"), ["key.wheel"] = ("Ctrl + kółko", "Ctrl + wheel"),
    };
}

/// <summary>Texts of the show. The app connects <see cref="ViewLabels.Text"/> to its PL / EN resources (<see cref="ShowTexts.All"/>); English is the fallback.</summary>
public sealed class ShowLabels() : ViewLabels(ShowTexts.Prefix, static key => ShowTexts.All.TryGetValue(key, out var t) ? t.En : null)
{
    /// <summary>The Polish texts built in, for samples and tests.</summary>
    public static ShowLabels InPolish { get; } = new() { Text = static key => ShowTexts.All.TryGetValue(key, out var t) ? t.Pl : null, Culture = CultureInfo.GetCultureInfo("pl-PL"), Polish = true };
}
