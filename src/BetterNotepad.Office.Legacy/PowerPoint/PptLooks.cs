using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>Turns properties of text from the old format into those of the new one.</summary>
internal sealed class PptLooks(PptDeck deck)
{
    private static readonly string[] Numbers =
    [
        "alphaLcPeriod", "alphaUcPeriod", "arabicParenR", "arabicPeriod", "romanLcParenBoth", "romanLcParenR", "romanLcPeriod", "romanUcPeriod", "alphaLcParenBoth", "alphaLcParenR", "alphaUcParenBoth",
        "alphaUcParenR", "arabicParenBoth", "arabicPlain", "romanUcParenBoth", "romanUcParenR", "ea1ChsPlain", "ea1ChsPeriod", "circleNumDbPlain", "circleNumWdWhitePlain", "circleNumWdBlackPlain", "ea1ChtPlain",
        "ea1ChtPeriod", "arabic1Minus", "arabic2Minus", "hebrew2Minus", "ea1JpnKorPlain", "ea1JpnKorPeriod", "arabicDbPlain", "arabicDbPeriod", "thaiAlphaPeriod", "thaiAlphaParenR", "thaiAlphaParenBoth",
        "thaiNumPeriod", "thaiNumParenR", "thaiNumParenBoth", "hindiAlphaPeriod", "hindiNumPeriod", "ea1JpnChsDbPeriod", "hindiNumParenR", "hindiAlpha1Period",
    ];

    /// <summary>Everything one level says, about paragraphs and characters.</summary>
    public PptLook All(PptProps p, PptPage page) => Paragraph(p, page).With(Characters(p, page));

    public PptLook Paragraph(PptProps p, PptPage page)
    {
        var look = new PptLook();
        void Set(string key, string? value)
        {
            if (value is not null) look[key] = value;
        }
        static string? Bit(bool? v) => v is { } b ? b ? "1" : "0" : null;

        Set("@marL", p.Left is { } left ? Ppt.Emu(Math.Max(0, left)).S() : null);
        // the first line is measured from the edge of the text, not from the others
        Set("@indent", p.First is { } first ? Ppt.Emu(first - Math.Max(0, p.Left ?? 0)).S() : null);
        Set("@algn", p.Align switch { 0 => "l", 1 => "ctr", 2 => "r", 3 => "just", 4 => "dist", 5 => "thaiDist", 6 => "justLow", _ => null });
        Set("@defTabSz", p.DefaultTab is > 0 and var tab ? Ppt.Emu(tab).S() : null);
        Set("@rtl", Bit(p.RightToLeft));
        Set("@eaLnBrk", Bit(p.BreakEastAsian));
        Set("@latinLnBrk", p.BreakLatin is { } latin ? latin ? "0" : "1" : null);
        Set("@hangingPunct", Bit(p.Hanging));
        Set("@fontAlgn", p.FontAlign switch { 0 => "base", 1 => "t", 2 => "ctr", 3 => "b", _ => null });
        Set("lnSpc", Space(p.LineSpacing));
        Set("spcBef", Space(p.Before));
        Set("spcAft", Space(p.After));
        if (p.Tabs is { } tabs)
            Set("tabLst", string.Concat(tabs.Select(static t => $"<a:tab pos=\"{Ppt.Emu(t.At).S()}\" algn=\"{t.Kind switch { 1 => "ctr", 2 => "r", 3 => "dec", _ => "l" }}\"/>")));

        if (p.Bullet == false) look["bu"] = "<a:buNone/>";
        else if (p.Bullet == true)
        {
            if (p.HasNumber ?? p.Number is not null)
            {
                var (kind, start) = p.Number ?? (3, 1);
                look["bu"] = $"<a:buAutoNum type=\"{(kind < Numbers.Length ? Numbers[kind] : "arabicPeriod")}\"{(start is > 1 and < 32768 ? $" startAt=\"{start.S()}\"" : "")}/>";
            }
            else if (p.BulletPicture is { } number && deck.BulletPicture(number, page) is { } picture) look["bu"] = $"<a:buBlip><a:blip r:embed=\"{picture}\"/></a:buBlip>";
            else
            {
                var c = (char)(p.BulletChar ?? '•');
                // letters of symbol fonts are stored in an area of their own
                if (c is >= '\uF020' and <= '\uF0FF') c = (char)(c - 0xF000);
                look["bu"] = $"<a:buChar char=\"{Xml.XmlText.Attr((c < ' ' || char.IsSurrogate(c) ? '•' : c).ToString())}\"/>";
            }
            look["buFont"] = p.BulletHasFont == true && p.BulletFont is { } f ? deck.Font(f) : "";
            look["buSz"] = p.BulletHasSize != true || p.BulletSize is not { } size || size == 0 ? "<a:buSzTx/>" : size > 0 ? $"<a:buSzPct val=\"{(Math.Clamp(size, 25, 400) * 1000).S()}\"/>" : $"<a:buSzPts val=\"{(Math.Clamp(-size, 1, 4000) * 100).S()}\"/>";
            look["buClr"] = p.BulletHasColor == true && p.BulletColor is { } color && page.TextColor(color) is { } xml ? $"<a:buClr>{xml}</a:buClr>" : "<a:buClrTx/>";
        }
        return look;
    }

    /// <summary>Percent, or 576ths of an inch as a negative number.</summary>
    private static string? Space(int? v) => v switch
    {
        null => null,
        >= 0 => $"<a:spcPct val=\"{(Math.Min(v.Value, 13200) * 1000).S()}\"/>",
        _ => $"<a:spcPts val=\"{((int)Math.Round(Math.Min(-v.Value, 12672) * 12.5)).S()}\"/>",
    };

    public PptLook Characters(PptProps p, PptPage page)
    {
        var look = new PptLook();
        if (p.Size is > 0 and var size) look["r@sz"] = (Math.Clamp(size, 1, 4000) * 100).S();
        if (p.Bold is { } bold) look["r@b"] = bold ? "1" : "0";
        if (p.Italic is { } italic) look["r@i"] = italic ? "1" : "0";
        if (p.Underline is { } line) look["r@u"] = line ? "sng" : "none";
        if (p.Position is { } raised) look["r@baseline"] = (Math.Clamp(raised, -100, 100) * 1000).S();
        if (p.Color is { } color && page.TextColor(color) is { } xml) look["rfill"] = $"<a:solidFill>{xml}</a:solidFill>";
        if (p.Shadow is { } shadow) look["reffect"] = shadow ? "<a:effectLst><a:outerShdw blurRad=\"38100\" dist=\"38100\" dir=\"2700000\" algn=\"tl\"><a:srgbClr val=\"C0C0C0\"/></a:outerShdw></a:effectLst>" : "";
        if (p.Font is { } f && deck.Font(f) is { Length: > 0 } font) look["rlatin"] = font;
        if (p.EastAsianFont is { } e && deck.Font(e) is { Length: > 0 } eastern) look["rea"] = eastern;
        if (p.SymbolFont is { } s && deck.Font(s) is { Length: > 0 } symbol) look["rsym"] = symbol;
        return look;
    }
}
