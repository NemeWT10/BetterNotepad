using System.Collections.Immutable;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Slides.Editing;

/// <summary>A look for a whole presentation: a pair of fonts and color sets to choose from, the first one being the usual one.</summary>
/// <param name="Id">"office", "slate"…: the app has a name for it in each language.</param>
public sealed record ThemeDesign(string Id, FontScheme Fonts, ImmutableArray<ColorScheme> Variants)
{
    /// <summary>The theme part for a variant, for <see cref="PresentationEditor.SetTheme"/>.</summary>
    public string ToXml(int variant = 0)
    {
        var colors = Variants[Math.Clamp(variant, 0, Variants.Length - 1)];
        return ThemeXml.Build(Fonts.Name, colors.Name, [.. colors.Colors.Select(static c => c.Hex)], Fonts.Name, Fonts.Major, Fonts.Minor, current: true);
    }
}

/// <summary>The built-in designs. Dark ones have a dark ground (lt1) and light letters (dk1), so that every layout works with them as it is.</summary>
public static class ThemeGallery
{
    public static ImmutableArray<ThemeDesign> All { get; } =
    [
        Of("office", "Office", "Aptos Display", "Aptos", "000000 FFFFFF 0E2841 E8E8E8 156082 E97132 196B24 0F9ED5 A02B93 4EA72E 467886 96607D", "000000 FFFFFF 44546A E7E6E6 4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72",
            "FFFFFF 1B1F27 C9D3E3 2C3340 4FA3C7 F08A4B 5DBB63 7CC4F0 C77DD6 9AD36A 8AB8FF C9A2E0"),
        Of("slate", "Slate", "Segoe UI Semibold", "Segoe UI", "1F2933 FFFFFF 334E68 F0F4F8 2F6690 D97D54 3A7D44 81A4CD 8D6A9F C8963E 2F6690 7A5C8E", "1F2933 FFFFFF 3D3D3D F2F2F2 5B6770 A44A3F 6B8F71 8FA6B2 7D6B7D C2A25B 41618A 7A5C8E",
            "F5F7FA 1F2933 BCCCDC 323F4B 62B0E8 F0A17A 7BC47F A6C8E8 BFA0D0 F0C36D 9CC9F5 D0B3E6"),
        Of("forest", "Forest", "Georgia", "Calibri", "1E2B20 FFFFFF 2F4F39 EEF3EC 3F7D4E B5892E 7A9E5F 2E6F78 A65A38 5E6F52 2E6F78 7A5C6E", "2B2118 FFFFFF 5A4632 F6F1E9 8A6A3B 5F7F4F B5562F 3F6B6B 9C8A5C 7A4B5A 3F6B6B 7A5C6E"),
        Of("sunrise", "Sunrise", "Trebuchet MS", "Trebuchet MS", "33202A FFFFFF 6D2E46 FCF3EE D1495B EDAE49 00798C 30638E 8F6593 66A182 30638E 8F6593", "2B2D42 FFFFFF 3D405B FBF6EF E07A5F 81B29A F2CC8F 5F7FA8 A06CD5 C08552 3D6FA8 8F6593"),
        Of("ocean", "Ocean", "Corbel", "Corbel", "0B2239 FFFFFF 134074 EEF4F9 13669C 2A9D8F E9A03B C8553D 6C7FA8 5FA8D3 13669C 6A5B95", "E8F1F8 0B2239 A9CCE3 163A59 4DB6E2 4FD1B8 F4B95A F08A6B A3B5DB 8CD3F0 8FD0FF C3B4EA"),
        Of("paper", "Paper", "Cambria", "Cambria", "222222 FFFFFF 4A4A4A F7F5F0 7B4B3A 4F6D7A A68A64 5E7153 8C5E6B 3F4E5A 3B5F8A 7B4B6A", "222222 FBF8F1 4A3F35 EFE8DA 7B4B3A 4F6D7A A68A64 5E7153 8C5E6B 3F4E5A 3B5F8A 7B4B6A"),
        Of("night", "Night", "Bahnschrift", "Segoe UI", "F4F6FB 12141C C5CBE0 232737 7C9CFF FF8A65 4DD0A8 F6C65B D38CF0 5BC8F0 9DB4FF D8B4F5", "F6F6F6 1C1C1E D0D0D4 2C2C30 5AC8FA FF9F5A 64D28A FFD25A C79BF2 FF7D9C 8FC8FF D8B4F5"),
        Of("contrast", "Contrast", "Verdana", "Verdana", "000000 FFFFFF 1A1A1A EDEDED 0050B5 B33A00 006B3C 7A1FA2 8A6100 A3003C 0050B5 6A1B9A", "FFFFFF 000000 E6E6E6 262626 6FB1FF FFB066 6FE0A0 D9A6FF FFE066 FF8FB3 9CCBFF E0B8FF"),
    ];

    private static ThemeDesign Of(string id, string name, string major, string minor, params string[] variants) => new(id, new FontScheme(name, major, minor),
        [.. variants.Select((v, i) => new ColorScheme(i == 0 ? name : $"{name} {i + 1}", [.. v.Split(' ').Select(static c => Rgba.Parse(c)!.Value)]))]);
}
