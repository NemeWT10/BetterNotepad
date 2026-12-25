using BetterNotepad.Slides.Timing;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>Names of the effects a file can have although the gallery of the ribbon does not offer them, by PowerPoint's numbers (presetClass, presetID).</summary>
internal static class EffectNames
{
    // number | Polish | English; a second pair is the name on the way out
    private const string Ways = """
        3 | Żaluzje | Blinds
        4 | Prostokąt | Box
        5 | Szachownica | Checkerboard
        6 | Okrąg | Circle
        7 | Wpełznięcie | Crawl in | Wypełznięcie | Crawl out
        8 | Romb | Diamond
        9 | Rozpraszanie | Dissolve in | Rozpraszanie | Dissolve out
        11 | Jeden błysk | Flash once
        12 | Wysunięcie | Peek in | Wsunięcie | Peek out
        13 | Plus | Plus
        15 | Spirala | Spiral in | Spirala | Spiral out
        17 | Rozciąganie | Stretch | Zwijanie | Collapse
        18 | Paski ukośne | Strips
        19 | Zwykłe kręcenie | Basic swivel
        20 | Klin | Wedge
        23 | Zwykłe powiększenie | Basic zoom
        24 | Efekty losowe | Random effects
        25 | Bumerang | Boomerang
        27 | Kolorowa maszyna do pisania | Color typewriter
        28 | Napisy końcowe | Credits
        29 | Łagodne wejście | Ease in | Łagodne wyjście | Ease out
        30 | Unoszenie | Float
        34 | Prędkość światła | Light speed
        35 | Wiatraczek | Pinwheel
        37 | Wznoszenie | Rise up | Opadanie | Sink down
        38 | Świst | Swish
        39 | Cienka linia | Thin line
        40 | Rozkładanie | Unfold
        41 | Bicz | Whip
        43 | Obrót wokół środka | Center revolve
        48 | Proca | Sling
        49 | Wirowanie | Spinner
        50 | Sprężynowanie | Stretchy
        51 | Zamek błyskawiczny | Zip
        52 | Łuk w górę | Curve up | Łuk w dół | Curve down
        54 | Szybowanie | Glide
        55 | Rozszerzanie | Expand | Zwężanie | Contract
        56 | Przewracanie | Flip
        58 | Składanie | Fold
        """;

    private const string Emphasis = """
        2 | Zmiana czcionki | Change font
        4 | Rozmiar czcionki | Font size
        5 | Styl czcionki | Font style
        10 | Pogrubiony błysk | Bold flash
        14 | Wybuch | Blast
        15 | Pogrubianie | Bold reveal
        16 | Kolor pędzlem | Brush color
        18 | Podkreślanie | Underline
        19 | Mieszanie kolorów | Color blend
        20 | Fala kolorów | Color wave
        21 | Kolor dopełniający | Complementary color
        22 | Kolor dopełniający 2 | Complementary color 2
        23 | Kolor kontrastowy | Contrasting color
        27 | Miganie | Flicker
        28 | Wzrost z kolorem | Grow with color
        31 | Wyróżnienie stylem | Style emphasis
        33 | Wzrost w pionie | Vertical grow
        34 | Fala | Wave
        35 | Mruganie | Blink
        36 | Migotanie | Shimmer
        """;

    private const string Paths = """
        1 | Koło | Circle
        2 | Trójkąt prostokątny | Right triangle
        3 | Romb | Diamond
        4 | Sześciokąt | Hexagon
        5 | Gwiazda 5-ramienna | 5-point star
        6 | Półksiężyc | Crescent moon
        7 | Kwadrat | Square
        8 | Trapez | Trapezoid
        9 | Serce | Heart
        10 | Ośmiokąt | Octagon
        11 | Gwiazda 6-ramienna | 6-point star
        12 | Piłka do rugby | Football
        13 | Trójkąt równoboczny | Equal triangle
        14 | Równoległobok | Parallelogram
        15 | Pięciokąt | Pentagon
        16 | Gwiazda 4-ramienna | 4-point star
        17 | Gwiazda 8-ramienna | 8-point star
        18 | Łza | Teardrop
        19 | Ostra gwiazda | Pointy star
        20 | Zaokrąglony kwadrat | Curved square
        21 | Zaokrąglony X | Curved X
        22 | Pionowa ósemka | Vertical figure 8
        23 | Zaokrąglona gwiazda | Curvy star
        24 | Pętle | Loop de loop
        25 | Piła tarczowa | Buzzsaw
        26 | Pozioma ósemka | Horizontal figure 8
        27 | Orzeszek | Peanut
        28 | Cztery ósemki | Figure 8 four
        29 | Neutron | Neutron
        30 | Zamach | Swoosh
        31 | Fasola | Bean
        32 | Plus | Plus
        33 | Odwrócony trójkąt | Inverted triangle
        34 | Odwrócony kwadrat | Inverted square
        35 | Linia w lewo | Line left
        36 | Skręt w prawo | Turn right
        37 | Łuk w dół | Arc down
        38 | Zygzak | Zigzag
        39 | Krzywa S 2 | S curve 2
        40 | Sinusoida | Sine wave
        41 | Odbijanie w lewo | Bounce left
        42 | Linia w dół | Line down
        43 | Skręt w górę | Turn up
        44 | Łuk w górę | Arc up
        45 | Bicie serca | Heartbeat
        46 | Spirala w prawo | Spiral right
        47 | Fala | Wave
        48 | Krzywa w lewo | Curvy left
        49 | Ukośnie w dół w prawo | Diagonal down right
        50 | Skręt w dół | Turn down
        51 | Łuk w lewo | Arc left
        52 | Lejek | Funnel
        53 | Sprężyna | Spring
        54 | Odbijanie w prawo | Bounce right
        55 | Spirala w lewo | Spiral left
        56 | Ukośnie w górę w prawo | Diagonal up right
        57 | Skręt w górę w prawo | Turn up right
        58 | Łuk w prawo | Arc right
        59 | Krzywa S 1 | S curve 1
        60 | Gasnąca fala | Decaying wave
        61 | Krzywa w prawo | Curvy right
        62 | Schody w dół | Stairs down
        63 | Linia w prawo | Line right
        64 | Linia w górę | Line up
        """;

    /// <summary>Null for numbers PowerPoint has no name for, as a path somebody drew.</summary>
    public static string? Of(EffectClass effect, int preset, bool polish)
    {
        var list = effect switch { EffectClass.Entrance or EffectClass.Exit => Ways, EffectClass.Emphasis => Emphasis, EffectClass.Motion => Paths, _ => "" };
        foreach (var line in list.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var p = line.Split('|', StringSplitOptions.TrimEntries);
            if (int.Parse(p[0], System.Globalization.CultureInfo.InvariantCulture) != preset) continue;
            return p[(effect == EffectClass.Exit && p.Length > 3 ? 3 : 1) + (polish ? 0 : 1)];
        }
        return null;
    }
}
