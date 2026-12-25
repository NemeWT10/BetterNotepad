using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>How a slide comes in and when it goes: the record with its show settings as p:transition.</summary>
internal static class PptTransition
{
    private static readonly string[] Sides = ["l", "u", "r", "d", "lu", "ru", "ld", "rd"];

    public static bool IsHidden(EscherRecord? info) => info is not null && (info.Short(10) & 4) != 0;

    public static string Write(EscherRecord? info, PptPage page)
    {
        if (info is null || info.Data.Length < 13) return "";
        int direction = info.Byte(8), kind = info.Byte(9), flags = info.Short(10);
        var side = direction < 8 ? Sides[direction] : "l";
        string Dir(string usual) => side == usual ? "" : $" dir=\"{side}\"";
        var effect = kind switch
        {
            0 => direction == 1 ? "<p:cut thruBlk=\"1\"/>" : "",
            1 => "<p:random/>",
            2 => direction == 0 ? "<p:blinds dir=\"vert\"/>" : "<p:blinds/>",
            3 => direction == 1 ? "<p:checker dir=\"vert\"/>" : "<p:checker/>",
            4 => $"<p:cover{Dir("l")}/>",
            5 => "<p:dissolve/>",
            6 => "<p:fade thruBlk=\"1\"/>",
            7 => $"<p:pull{Dir("l")}/>",
            8 => direction == 1 ? "<p:randomBar dir=\"vert\"/>" : "<p:randomBar/>",
            9 => $"<p:strips{(direction is >= 4 and < 8 ? Dir("lu") : "")}/>",
            10 => $"<p:wipe{(direction < 4 ? Dir("l") : "")}/>",
            11 => direction == 1 ? "<p:zoom dir=\"in\"/>" : "<p:zoom/>",
            13 => $"<p:split{((direction & 2) != 0 ? " orient=\"vert\"" : "")}{((direction & 1) != 0 ? " dir=\"in\"" : "")}/>",
            17 => "<p:diamond/>",
            18 => "<p:plus/>",
            19 => "<p:wedge/>",
            20 => $"<p:push{(direction < 4 ? Dir("l") : "")}/>",
            21 => direction == 1 ? "<p:comb dir=\"vert\"/>" : "<p:comb/>",
            22 => "<p:newsflash/>",
            23 => "<p:fade/>",
            26 => direction is 0 or 4 ? "<p:wheel/>" : $"<p:wheel spokes=\"{Math.Min(direction, 8).S()}\"/>",
            27 => "<p:circle/>",
            _ => "",
        };
        var sound = "";
        if ((flags & 0x100) != 0) sound = "<p:sndAc><p:endSnd/></p:sndAc>";
        else if ((flags & 0x10) != 0 && page.Deck.Media.Sound(info.Int(4), page) is { } s) sound = $"<p:sndAc><p:stSnd{((flags & 0x40) != 0 ? " loop=\"1\"" : "")}><p:snd r:embed=\"{s.Link}\" name=\"{Xml.XmlText.Attr(s.Name)}\"/></p:stSnd></p:sndAc>";
        var time = (flags & 0x400) != 0 ? $" advTm=\"{Math.Clamp(info.Int(0), 0, 86_399_000).S()}\"" : "";
        var click = (flags & 1) == 0 ? " advClick=\"0\"" : "";
        if (effect.Length + sound.Length + time.Length + click.Length == 0) return "";
        var speed = info.Byte(12) switch { 0 => " spd=\"slow\"", 1 => " spd=\"med\"", _ => "" };
        return $"<p:transition{speed}{click}{time}{(effect.Length + sound.Length == 0 ? "/>" : $">{effect}{sound}</p:transition>")}";
    }
}
