using System.Globalization;
using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>
/// What the print view of presentations says besides the texts all print views share (<see cref="PrintTexts"/>), Polish and English, for the
/// app to register in its own table. Keys start with "print.slides."; numbers have three forms as there.
/// </summary>
public static class SlidesPrintTexts
{
    private const string Prefix = PrintTexts.Prefix + "slides.";

    private static readonly Lazy<Dictionary<string, (string Pl, string En)>> Table = new(static () =>
    {
        var d = new Dictionary<string, (string Pl, string En)>(StringComparer.Ordinal);
        foreach (var line in Lines.AsSpan().EnumerateLines())
        {
            if (line.IsWhiteSpace() || line[0] == '#') continue;
            int a = line.IndexOf(" | "), b = line.LastIndexOf(" | ");
            d.Add(string.Concat(Prefix, line[..a]), (line[(a + 3)..b].ToString(), line[(b + 3)..].ToString()));
        }
        return d;
    });

    public static IReadOnlyDictionary<string, (string Pl, string En)> All => Table.Value;

    /// <summary>The built-in texts, for samples and tests.</summary>
    public static PrintLabels English { get; } = new() { Text = static key => All.TryGetValue(key, out var t) || PrintTexts.All.TryGetValue(key, out t) ? t.En : null };

    public static PrintLabels Polish { get; } = new() { Text = static key => All.TryGetValue(key, out var t) || PrintTexts.All.TryGetValue(key, out t) ? t.Pl : null, Culture = CultureInfo.GetCultureInfo("pl-PL") };

    /// <summary>key | Polish | English</summary>
    private const string Lines = """
        # which slides
        what.all | Wszystkie slajdy | All slides
        what.current | Bieżący slajd | The current slide
        what.selection | Zaznaczone slajdy | Selected slides
        what.section | Sekcja: {0} | Section: {0}
        what.range | Wybrane numery | Chosen numbers
        range | Slajdy | Slides
        range.hint | np. {0}-{1}; {2} | e.g. {0}-{1}; {2}

        # how
        layout | Układ | Layout
        layout.slides | Slajdy | Slides
        layout.slides.tip | Jeden slajd na stronie. | One slide on a page.
        layout.handouts | Kilka na stronie | Several per page
        layout.handouts.tip | Materiały dla słuchaczy: do 9 slajdów na kartce, przy 3 obok są linie na notatki. | For the audience: up to 9 slides on a page; 3 have lines for notes beside them.
        layout.notes | Notatki | Notes
        layout.notes.tip | Slajd, a pod nim notatki prelegenta. | The slide with the speaker's notes below.
        layout.outline | Konspekt | Outline
        layout.outline.tip | Same tytuły i tekst, bez grafiki. | Only titles and text, no graphics.
        count | Slajdów na stronie | Slides per page
        order | Kolejność | Order
        order.across | Wierszami | Across
        order.down | Kolumnami | Down
        ink | Kolory | Colors
        ink.color | Kolor | Color
        ink.gray | Szarości | Gray
        ink.bw | Czarno-biało | Black and white
        white | Białe tło | White background
        frame | Cienka ramka | Thin frame
        fill | Wypełnij kartkę | Fill the paper
        numbers | Numery slajdów | Slide numbers
        date | Data | Date
        pages | Numery stron | Page numbers
        hidden | Ukryte slajdy | Hidden slides
        comments | Komentarze | Comments
        header | Nagłówek | Header
        footer | Stopka | Footer
        text.hint | brak | none
        pdf.size | PDF: strony wielkości slajdu | PDF: pages the size of the slide
        sides | Druk dwustronny | Two-sided printing
        sides.printer | Jak w drukarce | As the printer does
        sides.one | Jednostronnie | One side
        sides.long | Obustronnie, dłuższa krawędź | Both sides, long edge
        sides.short | Obustronnie, krótsza krawędź | Both sides, short edge
        collate | Całe komplety po kolei | Whole sets one after the other

        # the sentence
        slides.1 | {0} slajd | {0} slide
        slides.2 | {0} slajdy | {0} slides
        slides.5 | {0} slajdów | {0} slides
        summary.notes | notatki | notes
        summary.outline | konspekt | outline

        # on the pages
        slide | Slajd {0} | Slide {0}
        comments.title | Komentarze | Comments
        comments.resolved | rozwiązany | resolved
        comments.unsigned | Bez podpisu | Unsigned

        # remarks
        dark.all | Ciemne tło zużyje dużo tuszu | The dark background will use much ink
        dark.1 | {0} slajd z ciemnym tłem zużyje dużo tuszu | {0} slide with a dark background will use much ink
        dark.2 | {0} slajdy z ciemnym tłem zużyją dużo tuszu | {0} slides with a dark background will use much ink
        dark.5 | {0} slajdów z ciemnym tłem zużyje dużo tuszu | {0} slides with a dark background will use much ink
        dark.why | Na białym tle jasny tekst stanie się ciemny, więc wszystko będzie czytelne. | On white, light text becomes dark, so everything stays readable.
        dark.fix | Białe tło | White background
        nonotes.all | Ta prezentacja nie ma notatek | This presentation has no notes
        nonotes.all.why | Pod slajdami będzie puste miejsce. | There will be empty space below the slides.
        nonotes.all.fix | Drukuj slajdy | Print the slides
        nonotes.1 | {0} slajd nie ma notatek | {0} slide has no notes
        nonotes.2 | {0} slajdy nie mają notatek | {0} slides have no notes
        nonotes.5 | {0} slajdów nie ma notatek | {0} slides have no notes
        nonotes.why | Pod takim slajdem strona będzie pusta. | The page is empty below such a slide.
        nonotes.fix | Pomiń bez notatek | Leave out those without
        nonotes.left.1 | Pominięto {0} slajd bez notatek | {0} slide without notes is left out
        nonotes.left.2 | Pominięto {0} slajdy bez notatek | {0} slides without notes are left out
        nonotes.left.5 | Pominięto {0} slajdów bez notatek | {0} slides without notes are left out
        nonotes.left.fix | Drukuj też je | Print them too
        hidden.1 | {0} ukryty slajd nie zostanie wydrukowany | {0} hidden slide is not printed
        hidden.2 | {0} ukryte slajdy nie zostaną wydrukowane | {0} hidden slides are not printed
        hidden.5 | {0} ukrytych slajdów nie zostanie wydrukowanych | {0} hidden slides are not printed
        hidden.why | Numery: {0}. | Numbers: {0}.
        hidden.fix | Drukuj też ukryte | Print them too
        small | Tekst będzie bardzo mały: {0} pkt | The text will be very small: {0} pt
        small.why | Przy {0} na stronie będzie miał {1} pkt, {2}. | With {0} per page it is {1} pt, {2}.
        small.fix | {0} na stronie | {0} per page
        turn | Slajdy zajmą tylko część kartki | The slides take only a part of the paper
        turn.portrait | Pionowo będą większe o {0}%. | Upright they are {0}% larger.
        turn.landscape | Poziomo będą większe o {0}%. | Turned sideways they are {0}% larger.
        turn.portrait.fix | Obróć pionowo | Turn upright
        turn.landscape.fix | Obróć poziomo | Turn sideways

        # pictures of slides
        picture | Zapisz slajdy jako obrazy | Save slides as pictures
        picture.what | Slajdy | Slides
        picture.current | Bieżący | Current
        picture.selection | Zaznaczone ({0}) | Selected ({0})
        picture.all | Wszystkie ({0}) | All ({0})
        picture.format | Format | Format
        picture.width | Szerokość (px) | Width (px)
        picture.to | Dokąd | Where to
        picture.folder | Folder | Folder
        picture.clipboard | Schowek | Clipboard
        picture.ok | Zapisz | Save
        picture.name | Slajd {0} | Slide {0}
        picture.saving | Zapisywanie slajdu {0} z {1} | Saving slide {0} of {1}
        picture.saved.1 | Zapisano {0} obraz | {0} picture saved
        picture.saved.2 | Zapisano {0} obrazy | {0} pictures saved
        picture.saved.5 | Zapisano {0} obrazów | {0} pictures saved
        picture.copied | Skopiowano obraz slajdu | The picture of the slide was copied
        """;
}
