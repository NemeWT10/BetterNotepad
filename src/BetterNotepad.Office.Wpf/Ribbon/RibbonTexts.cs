namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>
/// All texts of the ribbons and their popups, Polish and English, for the app to register in its own table; keys start with <see cref="Prefix"/>.
/// "id" is the label, "id.tip" the explanation in the tooltip.
/// </summary>
public static partial class RibbonTexts
{
    public const string Prefix = "ribbon.";

    // one text block per program instead of a thousand initializers: read in a millisecond, where compiling those took ten
    private static readonly Lazy<Dictionary<string, (string Pl, string En)>> Table = new(static () =>
    {
        var d = new Dictionary<string, (string Pl, string En)>(2100, StringComparer.Ordinal);
        foreach (var block in new[] { Shared, Word, Sheet, SheetPivot, Slides })
            foreach (var line in block.AsSpan().EnumerateLines())
            {
                if (line.IsWhiteSpace() || line[0] == '#') continue;
                int a = line.IndexOf(" | "), b = line.LastIndexOf(" | ");
                d.Add(string.Concat(Prefix, line[..a]), (line[(a + 3)..b].ToString(), line[(b + 3)..].ToString()));
            }
        foreach (var (key, text) in d.ToArray())
            foreach (var (from, to) in Same)
                if (key.AsSpan(Prefix.Length).StartsWith(from)) d.Add(string.Concat(Prefix, to, key.AsSpan(Prefix.Length + from.Length)), text);
        return d;
    });

    public static IReadOnlyDictionary<string, (string Pl, string En)> All => Table.Value;

    /// <summary>key | Polish | English. Texts the programs share: the controls themselves, values of popups.</summary>
    private const string Shared = """
        # the ribbon itself
        name | Wstążka | Ribbon
        collapse | Zwiń wstążkę | Collapse the ribbon
        collapse.tip | Zostają tylko nazwy kart. Kliknięcie karty pokazuje jej narzędzia na chwilę. | Only the tab names stay. Clicking a tab shows its tools for a moment.
        expand | Przypnij wstążkę | Pin the ribbon
        more.tabs | Więcej kart | More tabs
        more.groups | Więcej narzędzi | More tools
        gallery.more | Więcej | More
        gallery.up | Poprzednie | Previous
        gallery.down | Następne | Next
        launcher | Więcej opcji: {0} | More options: {0}
        ok | OK | OK
        cancel | Anuluj | Cancel
        unit.pt | pkt | pt
        unit.cm | cm | cm
        unit.s | s | s
        bad.number | Wpisz liczbę od {0} do {1} | Enter a number from {0} to {1}

        # colors
        color.auto | Automatyczny | Automatic
        color.none | Brak koloru | No color
        color.noline | Brak konturu | No outline
        color.theme | Kolory motywu | Theme colors
        color.standard | Kolory standardowe | Standard colors
        color.recent | Ostatnio używane | Recent
        color.custom | Inny kolor… | More colors…
        color.back | Wróć do palety | Back to the palette
        color.hex | Hex | Hex
        color.hue | Odcień | Hue
        color.field | Nasycenie i jasność | Saturation and brightness
        color.lighter | {0}, jaśniejszy o {1}% | {0}, {1}% lighter
        color.darker | {0}, ciemniejszy o {1}% | {0}, {1}% darker
        color.lt1 | Tło 1 | Background 1
        color.dk1 | Tekst 1 | Text 1
        color.lt2 | Tło 2 | Background 2
        color.dk2 | Tekst 2 | Text 2
        color.accent1 | Akcent 1 | Accent 1
        color.accent2 | Akcent 2 | Accent 2
        color.accent3 | Akcent 3 | Accent 3
        color.accent4 | Akcent 4 | Accent 4
        color.accent5 | Akcent 5 | Accent 5
        color.accent6 | Akcent 6 | Accent 6
        color.darkred | Ciemnoczerwony | Dark red
        color.red | Czerwony | Red
        color.orange | Pomarańczowy | Orange
        color.yellow | Żółty | Yellow
        color.lightgreen | Jasnozielony | Light green
        color.green | Zielony | Green
        color.lightblue | Jasnoniebieski | Light blue
        color.blue | Niebieski | Blue
        color.darkblue | Ciemnoniebieski | Dark blue
        color.purple | Fioletowy | Purple
        highlight.yellow | Żółty | Yellow
        highlight.green | Jaskrawozielony | Bright green
        highlight.cyan | Turkusowy | Turquoise
        highlight.magenta | Różowy | Pink
        highlight.blue | Niebieski | Blue
        highlight.red | Czerwony | Red
        highlight.darkBlue | Ciemnoniebieski | Dark blue
        highlight.darkCyan | Zielononiebieski | Teal
        highlight.darkGreen | Zielony | Green
        highlight.darkMagenta | Fioletowy | Violet
        highlight.darkRed | Ciemnoczerwony | Dark red
        highlight.darkYellow | Ciemnożółty | Dark yellow
        highlight.darkGray | Szary 50% | Gray 50%
        highlight.lightGray | Szary 25% | Gray 25%
        highlight.black | Czarny | Black

        # fonts, table grid, symbols
        fonts.recent | Ostatnio używane | Recent
        fonts.theme | Czcionki motywu | Theme fonts
        fonts.all | Wszystkie czcionki | All fonts
        fonts.none | Brak pasującej czcionki | No matching font
        tablesize | Wstaw tabelę | Insert a table
        tablesize.format | Tabela {0} × {1} | {0} × {1} table
        symbols.recent | Ostatnio używane | Recent
        symbols.common | Znaki | Characters
        symbols.math | Matematyka | Mathematics
        symbols.greek | Greka | Greek
        symbols.arrows | Strzałki i figury | Arrows and shapes
        symbols.currency | Waluty | Currency

        # lines
        underline.single | Pojedyncze | Single
        underline.double | Podwójne | Double
        underline.thick | Grube | Thick
        underline.dotted | Kropkowane | Dotted
        underline.dash | Kreskowane | Dashed
        underline.dotDash | Kropka i kreska | Dot and dash
        underline.wave | Faliste | Wavy
        underline.words | Tylko wyrazy | Words only
        underline.none | Bez podkreślenia | No underline
        underline.color | Kolor podkreślenia | Underline color
        border.bottom | Krawędź dolna | Bottom border
        border.top | Krawędź górna | Top border
        border.left | Krawędź lewa | Left border
        border.right | Krawędź prawa | Right border
        border.none | Bez krawędzi | No border
        border.all | Wszystkie krawędzie | All borders
        border.outside | Krawędzie zewnętrzne | Outside borders
        border.inside | Krawędzie wewnętrzne | Inside borders
        border.insideh | Wewnętrzna krawędź pozioma | Inside horizontal
        border.insidev | Wewnętrzna krawędź pionowa | Inside vertical
        border.diagdown | Krawędź ukośna w dół | Diagonal down
        border.diagup | Krawędź ukośna w górę | Diagonal up
        border.thick | Grube krawędzie zewnętrzne | Thick outside borders
        border.double | Podwójna krawędź dolna | Double bottom border
        border.thickbottom | Gruba krawędź dolna | Thick bottom border
        border.topbottom | Krawędź górna i dolna | Top and bottom borders
        border.rule | Linia pozioma | Horizontal line
        border.color | Kolor linii | Line color
        outline.width | Grubość | Width
        outline.dash | Kreski | Dashes
        outline.width.0.25 | ¼ pkt | ¼ pt
        outline.width.0.5 | ½ pkt | ½ pt
        outline.width.0.75 | ¾ pkt | ¾ pt
        outline.width.1 | 1 pkt | 1 pt
        outline.width.1.5 | 1½ pkt | 1½ pt
        outline.width.2.25 | 2¼ pkt | 2¼ pt
        outline.width.3 | 3 pkt | 3 pt
        outline.width.4.5 | 4½ pkt | 4½ pt
        outline.width.6 | 6 pkt | 6 pt
        dash.solid | Ciągła | Solid
        dash.sysDot | Kropki | Round dots
        dash.sysDash | Krótkie kreski | Short dashes
        dash.dash | Kreski | Dashes
        dash.dashDot | Kreska i kropka | Dash and dot
        dash.lgDash | Długie kreski | Long dashes

        # page setup
        margins.normal | Normalne | Normal
        margins.normal.tip | Każdy margines 2,5 cm | 2.5 cm on every side
        margins.narrow | Wąskie | Narrow
        margins.narrow.tip | Każdy margines 1,27 cm | 1.27 cm on every side
        margins.moderate | Umiarkowane | Moderate
        margins.moderate.tip | Góra i dół 2,54 cm, boki 1,91 cm | Top and bottom 2.54 cm, sides 1.91 cm
        margins.wide | Szerokie | Wide
        margins.wide.tip | Góra i dół 2,54 cm, boki 5,08 cm | Top and bottom 2.54 cm, sides 5.08 cm
        orientation.portrait | Pionowa | Portrait
        orientation.landscape | Pozioma | Landscape
        paper.a4 | A4 | A4
        paper.a4.tip | 21 × 29,7 cm | 21 × 29.7 cm
        paper.a5 | A5 | A5
        paper.a5.tip | 14,8 × 21 cm | 14.8 × 21 cm
        paper.a3 | A3 | A3
        paper.a3.tip | 29,7 × 42 cm | 29.7 × 42 cm
        paper.b5 | B5 (JIS) | B5 (JIS)
        paper.b5.tip | 18,2 × 25,7 cm | 18.2 × 25.7 cm
        paper.letter | Letter | Letter
        paper.letter.tip | 21,59 × 27,94 cm | 21.59 × 27.94 cm
        paper.legal | Legal | Legal
        paper.legal.tip | 21,59 × 35,56 cm | 21.59 × 35.56 cm
        columns.one | Jedna | One
        columns.two | Dwie | Two
        columns.three | Trzy | Three
        columns.left | Wąska z lewej | Narrow on the left
        columns.right | Wąska z prawej | Narrow on the right

        # objects
        align.left | Do lewej | Left
        align.center | Do środka | Center
        align.right | Do prawej | Right
        align.top | Do góry | Top
        align.middle | W połowie wysokości | Middle
        align.bottom | Do dołu | Bottom
        wrap.inline | Równo z tekstem | In line with text
        wrap.square | Ramka | Square
        wrap.tight | Przyległe | Tight
        wrap.topbottom | Góra i dół | Top and bottom
        wrap.behind | Za tekstem | Behind text
        wrap.infront | Przed tekstem | In front of text
        position.heading.inline | Równo z tekstem | In line with text
        position.heading.wrap | Z zawijaniem tekstu | With text wrapping
        position.inline | W wierszu tekstu | In the line of text
        position.top.left | U góry z lewej | Top left
        position.top.center | U góry na środku | Top center
        position.top.right | U góry z prawej | Top right
        position.middle.left | W połowie z lewej | Middle left
        position.middle.center | Na środku strony | Center of the page
        position.middle.right | W połowie z prawej | Middle right
        position.bottom.left | U dołu z lewej | Bottom left
        position.bottom.center | U dołu na środku | Bottom center
        position.bottom.right | U dołu z prawej | Bottom right
        shape.group.lines | Linie | Lines
        shape.group.basic | Kształty podstawowe | Basic shapes
        shape.group.arrows | Strzałki | Arrows
        shape.group.other | Gwiazdy, schematy, objaśnienia | Stars, flowcharts, callouts
        shape.line | Linia | Line
        shape.straightConnector1 | Linia ze strzałką | Line with arrow
        shape.bentConnector3 | Łącznik łamany | Elbow connector
        shape.curvedConnector3 | Łącznik zakrzywiony | Curved connector
        shape.rect | Prostokąt | Rectangle
        shape.roundRect | Prostokąt zaokrąglony | Rounded rectangle
        shape.ellipse | Elipsa | Ellipse
        shape.triangle | Trójkąt | Triangle
        shape.rtTriangle | Trójkąt prostokątny | Right triangle
        shape.parallelogram | Równoległobok | Parallelogram
        shape.trapezoid | Trapez | Trapezoid
        shape.diamond | Romb | Diamond
        shape.pentagon | Pięciokąt | Pentagon
        shape.hexagon | Sześciokąt | Hexagon
        shape.octagon | Ośmiokąt | Octagon
        shape.plus | Krzyż | Cross
        shape.donut | Pierścień | Ring
        shape.can | Walec | Cylinder
        shape.heart | Serce | Heart
        shape.cloud | Chmurka | Cloud
        shape.bracketPair | Nawiasy kwadratowe | Brackets
        shape.bracePair | Nawiasy klamrowe | Braces
        shape.rightArrow | Strzałka w prawo | Right arrow
        shape.leftArrow | Strzałka w lewo | Left arrow
        shape.upArrow | Strzałka w górę | Up arrow
        shape.downArrow | Strzałka w dół | Down arrow
        shape.leftRightArrow | Strzałka w obie strony | Left-right arrow
        shape.chevron | Szewron | Chevron
        shape.homePlate | Pięciokąt ze strzałką | Arrow pentagon
        shape.star4 | Gwiazda czteroramienna | 4-point star
        shape.star5 | Gwiazda pięcioramienna | 5-point star
        shape.flowChartDecision | Schemat: decyzja | Flowchart: decision
        shape.flowChartTerminator | Schemat: start / koniec | Flowchart: start / end
        shape.flowChartDocument | Schemat: dokument | Flowchart: document
        shape.wedgeRectCallout | Dymek prostokątny | Rectangular callout
        shape.wedgeRoundRectCallout | Dymek zaokrąglony | Rounded callout
        shape.wedgeEllipseCallout | Dymek owalny | Oval callout
        chart.column | Kolumnowy | Column
        chart.bar | Słupkowy | Bar
        chart.line | Liniowy | Line
        chart.area | Warstwowy | Area
        chart.pie | Kołowy | Pie
        chart.doughnut | Pierścieniowy | Doughnut
        chart.scatter | Punktowy | Scatter
        chart.radar | Radarowy | Radar
        zoom.200 | 200% | 200%
        zoom.150 | 150% | 150%
        zoom.125 | 125% | 125%
        zoom.100 | 100% | 100%
        zoom.75 | 75% | 75%
        zoom.50 | 50% | 50%
        """;
}
