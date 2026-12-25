using System.Globalization;

namespace BetterNotepad.Office.Wpf.Icons;

internal static partial class IconSet
{
    /// <summary>What only the ribbon of a presentation has.</summary>
    private static void AddSlides(Dictionary<string, string> d)
    {
        const string
            Slide = "R3 5 18 14 2",
            SlideCut = "M11.5 19 H5 A2 2 0 0 1 3 17 V7 A2 2 0 0 1 5 5 H19 A2 2 0 0 1 21 7 V11",
            Star = "M12 3 L14.8 9 L21.3 9.7 L16.4 14.1 L17.8 20.6 L12 17.3 L6.2 20.6 L7.6 14.1 L2.7 9.7 L9.2 9 Z",
            StarLeft = "M9.5 3 L11.6 7.6 L16.5 8.1 L12.8 11.5 L13.9 16.4 L9.5 13.9 L5.1 16.4 L6.2 11.5 L2.5 8.1 L7.4 7.6 Z",
            SmallStar = "M17.5 13 L18.7 16 L22 16.3 L19.5 18.4 L20.3 21.5 L17.5 19.8 L14.7 21.5 L15.5 18.4 L13 16.3 L16.3 16 Z",
            Sparkle = "M17.5 2.5 C17.5 5 18.5 6 21 6 C18.5 6 17.5 7 17.5 9.5 C17.5 7 16.5 6 14 6 C16.5 6 17.5 5 17.5 2.5 Z",
            Speaker = "M11 5 L6.5 9 H3.5 V15 H6.5 L11 19 Z",
            Screen = "M3 4 H21 M4.5 4 V14 A1.5 1.5 0 0 0 6 15.5 H18 A1.5 1.5 0 0 0 19.5 14 V4 M12 15.5 V18 M8.5 21 L12 18 L15.5 21",
            Tick = "M13.5 17 L16.25 19.75 L21.5 13.75",
            Mouse = "s:R7 3 10 18 5|a:M12 6.5 V10",
            Shade = "M16 8 H18.5 A2 2 0 0 1 20.5 10 V18.5 A2 2 0 0 1 18.5 20.5 H10 A2 2 0 0 1 8 18.5 V16 H14 A2 2 0 0 0 16 14 Z",
            Dashed = "M3 8 V6 A1.5 1.5 0 0 1 4.5 4.5 H6.5 M10.5 4.5 H13.5 M17.5 4.5 H19.5 A1.5 1.5 0 0 1 21 6 V8 M21 11 V13 M21 16 V18 A1.5 1.5 0 0 1 19.5 19.5 H17.5 M13.5 19.5 H10.5 M6.5 19.5 H4.5 A1.5 1.5 0 0 1 3 18 V16 M3 13 V11";

        // slides
        d["slide"] = $"s:{Slide}|d:M7 10 H17 M7 14 H13";
        d["slide.new"] = $"s:{SlideCut}|d:M7 9.5 H14|a:{Plus}";
        d["slide.layout"] = $"s:{Slide}|a:M6.5 9 H17.5 R6.5 12 4.5 4 0.6 R13 12 4.5 4 0.6";
        d["slide.reset"] = $"s:{SlideCut}|a:M16.25 12.5 L13.75 15 L16.25 17.5 M13.75 15 H18.75 A2.75 2.75 0 0 1 18.75 20.5 H16";
        d["slide.delete"] = $"s:{SlideCut}|a:{Cross}";
        d["slide.hide"] = $"s:{Slide}|d:M7 10 H17 M7 14 H13|a:M4.5 21 L19.5 3";
        d["slide.footer"] = $"s:{Slide}|b:M3 14.5 H21 V17 A2 2 0 0 1 19 19 H5 A2 2 0 0 1 3 17 Z|a:M6 16.75 H10 M15.5 16.75 H18|d:M7 9.5 H17";
        d["slide.number"] = $"s:{Slide}|a:M10.5 8.5 V15.5 M13.5 8.5 V15.5 M8 10.5 H16 M8 13.5 H16";
        d["slide.number.skip"] = "s:R2.5 7 8.5 9 1.2 R13 7 8.5 9 1.2|a:M16.25 10 L17.75 9 V13.75|d:M5 11.5 H8.5";
        d["slide.size"] = "s:R3 9 14 10 1.5|a:M3 5.5 H17 M5 3.5 L3 5.5 L5 7.5 M15 3.5 L17 5.5 L15 7.5 M20.5 9 V19 M18.75 10.75 L20.5 9 L22.25 10.75 M18.75 17.25 L20.5 19 L22.25 17.25";
        d["duplicate"] = "d:M5.5 14.5 H5 A2 2 0 0 1 3 12.5 V6.5 A2 2 0 0 1 5 4.5 H14 A2 2 0 0 1 16 6.5 V7|s:R8 10 13 9.5 2|a:M14.5 12.25 V17.25 M12 14.75 H17";
        d["section"] = "s:R9.5 4 11.5 6 1.2 R9.5 14 11.5 6 1.2|A:M2.75 5 H7.25 L5 8.25 Z|d:M5 11.5 V19.5";
        d["section.collapse"] = "s:M4 4 H20 M4 20 H20|a:M9 8 L12 10.75 L15 8 M9 16 L12 13.25 L15 16";
        d["section.expand"] = "s:M4 4 H20 M4 20 H20|a:M9 10.5 L12 7.75 L15 10.5 M9 13.5 L12 16.25 L15 13.5";
        d["background"] = $"s:{Slide}|b:{Slide}|a:M3.75 14 L12 5.75 M6.5 18.25 L19 5.75 M13.5 18.25 L20.25 11.5";
        d["theme"] = $"s:{Slide}|a:M6.5 13.25 L9 7.75 L11.5 13.25 M7.4 11.5 H10.6|A:R6.5 15.25 3 1.75 0 R10.5 15.25 3 1.75 0 R14.5 15.25 3 1.75 0";
        d["master"] = "s:R3 3.5 14 8 1.5|a:R9 14.5 12 6 1.2|b:R9 14.5 12 6 1.2|d:M5.5 11.5 V17.5 H9";
        d["layout.add"] = $"s:{SlideCut}|d:M6.5 9 H17 M6.5 13 H11|a:{Plus}";
        d["placeholder"] = $"a:{Dashed}|s:M8 10 H16 M8 14 H13";
        d["placeholder.content"] = d["placeholder"];
        d["placeholder.text"] = d["textbox"];
        d["placeholder.picture"] = d["picture"];
        d["placeholder.chart"] = d["chart"];
        d["placeholder.table"] = d["table"];

        // text
        d["text.shadow"] = "d:M8 20.5 L14 6.5 L20 20.5 M10.2 15.5 H17.8|s:M4 18 L10 4 L16 18 M6.2 13 H13.8";
        d["char.spacing"] = "s:M3 13.5 L6.5 4.5 L10 13.5 M4.2 10.5 H8.8 M14 4.5 L17.5 13.5 L21 4.5|a:M4 18.5 H20 M6.5 16 L4 18.5 L6.5 21 M17.5 16 L20 18.5 L17.5 21";
        d["text.direction"] = "s:M3.5 15.5 L7.75 4.5 L12 15.5 M5.1 11.5 H10.4|a:M17.5 4.5 V19.5 M14.5 16.5 L17.5 19.5 L20.5 16.5";
        d["text.fit"] = "s:R3 4.5 18 15 2|a:M6.75 15.5 L9.5 8.5 L12.25 15.5 M7.75 13 H11.25 M16.25 8.5 V15.5 M14.25 13.5 L16.25 15.5 L18.25 13.5";
        d["fonts.check"] = "s:M2.5 16.5 L8 3.5 L13.5 16.5 M4.6 12 H11.4|a:O16.5 15.5 3.5 M19 18 L21.5 20.5";
        d["wordart"] = "s:M8 19.5 H4 L10 4.5 H14 L20 19.5 H16 L14.75 16 H9.25 Z M10.25 12.75 H13.75 L12 8 Z|b:M8 19.5 H4 L10 4.5 H14 L20 19.5 H16 L14.75 16 H9.25 Z";
        d["text.outline"] = "s:M7.5 15.5 H4 L10 2.5 H14 L20 15.5 H16.5 L15.25 12.5 H8.75 Z M10.1 9.5 H13.9 L12 5.25 Z";
        d["text.effects"] = $"s:M3 20 L8.5 6 L14 20 M5.2 15 H11.8|a:{Sparkle}";
        d["alt.text"] = "s:R3 4.5 18 15 2|a:M5.75 14.75 L7.75 9.25 L9.75 14.75 M6.5 13 H9 M12 9.25 V14.75 H14 M15 9.25 H18.5 M16.75 9.25 V14.75";

        // objects
        d["shape.styles"] = $"s:M11 17.5 H6 A3 3 0 0 1 3 14.5 V7.5 A3 3 0 0 1 6 4.5 H17 A3 3 0 0 1 20 7.5|b:M6 4.5 H17 A3 3 0 0 1 20 7.5 L13.5 14 L11 17.5 H6 A3 3 0 0 1 3 14.5 V7.5 A3 3 0 0 1 6 4.5 Z|a:{Brush}";
        d["shape.change"] = "s:R3 3 8.5 8.5 1.2|a:O16 16 4.75|b:O16 16 4.75|d:M14.5 5.5 H17 A1.5 1.5 0 0 1 18.5 7 V9 M5.5 14.5 V17 A1.5 1.5 0 0 0 7 18.5 H9";
        d["arrange"] = "s:M6 12.5 H5 A1.5 1.5 0 0 1 3.5 11 V5 A1.5 1.5 0 0 1 5 3.5 H11 A1.5 1.5 0 0 1 12.5 5 V6 M18 11.5 H19 A1.5 1.5 0 0 1 20.5 13 V19 A1.5 1.5 0 0 1 19 20.5 H13 A1.5 1.5 0 0 1 11.5 19 V18|a:R7.5 7.5 9 9 1.5|b:R7.5 7.5 9 9 1.5";
        d["front.all"] = "a:R3 3 10.5 10.5 1.8|b:R3 3 10.5 10.5 1.8|s:M15.75 7 A1.6 1.6 0 0 1 17.25 8.6 V15.6 A1.6 1.6 0 0 1 15.6 17.25 H8.6 A1.6 1.6 0 0 1 7 15.75|d:M19.5 10.75 A1.6 1.6 0 0 1 21 12.4 V19.4 A1.6 1.6 0 0 1 19.4 21 H12.4 A1.6 1.6 0 0 1 10.75 19.5";
        d["back.all"] = "s:R10.5 10.5 10.5 10.5 1.8|d:M8.25 17 A1.6 1.6 0 0 1 6.75 15.4 V8.4 A1.6 1.6 0 0 1 8.4 6.75 H15.4 A1.6 1.6 0 0 1 17 8.25|a:M4.5 13.25 A1.6 1.6 0 0 1 3 11.6 V4.6 A1.6 1.6 0 0 1 4.6 3 H11.6 A1.6 1.6 0 0 1 13.25 4.5";
        d["objects.group"] = "d:M6 4.5 H18 M19.5 6 V18 M18 19.5 H6 M4.5 18 V6|a:R3 3 3 3 0.4 R18 3 3 3 0.4 R3 18 3 3 0.4 R18 18 3 3 0.4|s:R7.5 7.5 5.5 5.5 0.8 O14.5 14.5 2.5";
        d["objects.ungroup"] = "s:R3.5 3.5 7.5 7.5 1.2 O16.25 16.25 4|a:M14 10 L20 4 M15.5 4 H20 V8.5";
        d["objects.regroup"] = $"s:R3.5 3.5 7 7 1.2 O17 7 3.5|d:M3.5 14.5 H10.5 M3.5 18.5 H10.5|a:{Refresh}";
        d["selection.pane"] = "s:R3 4 18 16 2 M13 4 V20|a:M15.5 8 H18.5 M15.5 12 H18.5 M15.5 16 H18.5|d:R5.75 9.5 4.5 5 0.8";
        d["distribute.h"] = "s:R3 7 4 10 1 R17 7 4 10 1|a:R10 7 4 10 1|b:R10 7 4 10 1";
        d["distribute.v"] = "s:R7 3 10 4 1 R7 17 10 4 1|a:R7 10 10 4 1|b:R7 10 10 4 1";
        d["align.slide"] = $"s:{Slide}|a:R5.5 8.5 6 7 1|b:R5.5 8.5 6 7 1|d:M14.5 12 H18.5";
        d["gradient"] = "s:R3.5 5 17 14 2|A:R5.5 7 3 10 0|b:R8.5 7 5 10 0|f:R13.5 7 5 10 0";
        d["pattern"] = "s:R3.5 5 17 14 2|a:M4.5 13 L11.5 6 M6.5 18 L18.5 6 M13 18.5 L19.5 12";
        d["effects"] = $"s:M11.5 8 H5.5 A2 2 0 0 0 3.5 10 V18.5 A2 2 0 0 0 5.5 20.5 H14 A2 2 0 0 0 16 18.5 V12.5|a:{Sparkle}";
        d["effect.shadow"] = $"s:R3.5 3.5 12.5 12.5 2|b:{Shade}|a:M20.5 10 V18.5 A2 2 0 0 1 18.5 20.5 H10";
        d["effect.reflection"] = "s:R4.5 3.5 15 7.5 1.5|d:M3 13.25 H21|b:R4.5 15.5 15 5 1|a:M4.5 20 V17 A1.5 1.5 0 0 1 6 15.5 H18 A1.5 1.5 0 0 1 19.5 17 V20";
        d["effect.glow"] = "s:R7.5 7.5 9 9 1.5|a:M12 2.5 V4.5 M12 19.5 V21.5 M2.5 12 H4.5 M19.5 12 H21.5 M5.3 5.3 L6.6 6.6 M17.4 17.4 L18.7 18.7 M18.7 5.3 L17.4 6.6 M6.6 17.4 L5.3 18.7";
        d["effect.soft"] = "q:R3 3 18 18 3|d:R5.25 5.25 13.5 13.5 2|a:R7.5 7.5 9 9 1|b:R7.5 7.5 9 9 1";

        // pictures and tables
        d["picture.light"] = d["paper.light"];
        d["picture.color"] = "s:M12 3.5 C9 7.5 6 10.5 6 14 A6 6 0 0 0 18 14 C18 10.5 15 7.5 12 3.5 Z|b:M6 14 H18 A6 6 0 0 1 6 14 Z|a:M6 14 H18";
        d["picture.opacity"] = "s:R3.5 4.5 17 15 2|b:R5 6 4.75 4 0 R14.25 6 4.75 4 0 R9.75 10 4.5 4 0 R5 14 4.75 4 0 R14.25 14 4.75 4 0";
        d["picture.style"] = $"s:{PictureCut}|A:O8 9 1.6|a:{Brush}";
        d["compress"] = "s:M10.5 4.5 H5 A2 2 0 0 0 3 6.5 V11.5 M13.5 19.5 H19 A2 2 0 0 0 21 17.5 V12.5|a:M20.5 4 L14.5 10 M14.5 5.5 V10 H19 M3.5 20 L9.5 14 M5 14 H9.5 V18.5";
        d["crop.ratio"] = "s:R3 5.5 18 13 1.5|a:M6.5 12 V9 H9.5 M17.5 12 V15 H14.5";
        d["crop.fill"] = "s:R7 7 10 10 1|b:R7 7 10 10 1|a:M4 7 V4 H7 M17 4 H20 V7 M20 17 V20 H17 M7 20 H4 V17";
        d["crop.fit"] = "s:R3 5 18 14 1.5|a:R7.5 5 9 14 0|b:R7.5 5 9 14 0";
        d["cell.margins"] = "s:R3 5 18 14 1.5|b:R6.5 8.5 11 7 0|a:M3 12 H6.5 M17.5 12 H21 M12 5 V8.5 M12 15.5 V19";

        // media
        d["video"] = $"s:{Slide}|a:M10 8.75 L15.25 12 L10 15.25 Z|b:M10 8.75 L15.25 12 L10 15.25 Z";
        d["placeholder.media"] = d["video"];
        d["audio"] = $"s:{Speaker}|a:M14.5 9 A4 4 0 0 1 14.5 15 M17 6.25 A7.5 7.5 0 0 1 17 17.75";
        d["volume"] = d["volume.high"] = d["audio"];
        d["volume.medium"] = $"s:{Speaker}|a:M14.5 9 A4 4 0 0 1 14.5 15";
        d["volume.low"] = $"s:{Speaker}|a:M14 10.75 A2 2 0 0 1 14 13.25";
        d["volume.mute"] = $"s:{Speaker}|a:M15 9.5 L20 14.5 M20 9.5 L15 14.5";
        d["play"] = "a:M7.5 4.5 L19 12 L7.5 19.5 Z|b:M7.5 4.5 L19 12 L7.5 19.5 Z";
        d["media.check"] = $"s:{SlideCut}|d:M8.5 8.5 L13 11.5 L8.5 14.5 Z|a:{Tick}";

        // transitions, animations
        d["preview"] = $"s:{StarLeft}|a:M15.5 14.5 L21.5 18 L15.5 21.5 Z|b:M15.5 14.5 L21.5 18 L15.5 21.5 Z";
        d["transition"] = "d:M3.5 8.5 V7.5 A1.5 1.5 0 0 1 5 6 H8.5 M3.5 15.5 V16.5 A1.5 1.5 0 0 0 5 18 H8.5|s:R12 6 9 12 1.5|b:R12 6 9 12 1.5|a:M3.5 12 H9.5 M7 9.5 L9.5 12 L7 14.5";
        d["effect.options"] = $"s:{Slide}|a:M12 15.5 V8.5 M9 11.5 L12 8.5 L15 11.5";
        d["duration"] = "s:O12 12 8.5|a:M12 7.5 V12 L15 14";
        d["delay"] = "s:M12 3.5 A8.5 8.5 0 1 1 3.5 12|a:M12 7.5 V12 L15 14|d:M4.7 8 L4.8 7.8 M7.5 5 L7.7 4.9";
        d["apply.all"] = $"s:R3 4.5 7.5 6 1 R13.5 4.5 7.5 6 1 R3 13.5 7.5 6 1|a:{Tick}";
        d["advance"] = $"s:{SlideCut}|a:M13.5 16.5 H21 M18 13.5 L21 16.5 L18 19.5";
        d["animation"] = $"a:{Star}|b:{Star}";
        d["animation.add"] = $"s:{StarLeft}|a:{Plus}";
        d["animation.pane"] = "s:R3 4 18 16 2|A:O6.75 8.25 1.2 O6.75 12 1.2 O6.75 15.75 1.2|a:M10 8.25 H13.5 M12 12 H16 M14.5 15.75 H18.5";
        d["animation.painter"] = $"s:R3 3.5 11 5 1.4 M14 6 H16 A1.5 1.5 0 0 1 17.5 7.5 V9 A1.5 1.5 0 0 1 16 10.5 H10 A1.5 1.5 0 0 0 8.5 12 V13.5 R7 13.5 3 6.5 1|a:{SmallStar}|b:{SmallStar}";
        d["anim.start"] = d["animstart.click"] = Mouse;
        d["animstart.with"] = "s:M4.5 4 V20|a:M8 8.5 H19.5 M8 15.5 H15";
        d["animstart.after"] = "s:M4.5 4 V20|a:M8 8.5 H13 M14.5 15.5 H20.5";
        d["order.earlier"] = "s:M11.5 6 H20.5 M11.5 12 H20.5 M11.5 18 H20.5|a:M6 18.5 V5.5 M3 8.5 L6 5.5 L9 8.5";
        d["order.later"] = "s:M11.5 6 H20.5 M11.5 12 H20.5 M11.5 18 H20.5|a:M6 5.5 V18.5 M3 15.5 L6 18.5 L9 15.5";

        // show, views, files
        d["show.start"] = $"s:{Screen}|a:M10.25 7 L14.5 9.75 L10.25 12.5 Z|b:M10.25 7 L14.5 9.75 L10.25 12.5 Z";
        d["show.setup"] = $"s:{Screen}|a:M8 8 H16 M8 11.5 H16 O10.5 8 1.1 O13.5 11.5 1.1";
        d["show.current"] = $"s:{Screen}|a:M8.75 7 V12.5 M11.75 7 L16 9.75 L11.75 12.5 Z|b:M11.75 7 L16 9.75 L11.75 12.5 Z";
        d["screen"] = "s:R3 4 18 12.5 2 M12 16.5 V20.5|a:M8 20.5 H16";
        d["view.normal"] = "s:R3 4 18 16 2 M8.5 4 V20|a:R11.5 8.5 6.5 5 0.8|b:R11.5 8.5 6.5 5 0.8|d:M5 8 H6.5 M5 12 H6.5 M5 16 H6.5";
        d["view.sorter"] = "s:R13.5 4.5 7.5 6 1 R3 13.5 7.5 6 1 R13.5 13.5 7.5 6 1|a:R3 4.5 7.5 6 1|b:R3 4.5 7.5 6 1";
        d["notes"] = $"s:{Sheet}|a:R8 6 8 5 0.8|b:R8 6 8 5 0.8|d:M8 14.5 H16 M8 17.5 H13";
        d["zoom.fit"] = "s:R7 8 10 8 1|a:M3 7 V4.5 H6 M18 4.5 H21 V7 M21 17 V19.5 H18 M6 19.5 H3 V17";
        d["file.size"] = $"s:{Page}|a:M8.75 17.5 V15.5 M12 17.5 V11.5 M15.25 17.5 V13.5";
        d["print"] = "s:M7 8.5 V3.5 H17 V8.5 M7 16.5 H5 A2 2 0 0 1 3 14.5 V10.5 A2 2 0 0 1 5 8.5 H19 A2 2 0 0 1 21 10.5 V14.5 A2 2 0 0 1 19 16.5 H17|a:R7 13.5 10 7 1";
        d["print.slides"] = $"s:{Slide}|a:R6.5 8.5 11 7 0.8|b:R6.5 8.5 11 7 0.8";
        d["print.handouts"] = $"s:{Sheet}|a:R8 6 8 4.5 0.8 R8 13.5 8 4.5 0.8|b:R8 6 8 4.5 0.8 R8 13.5 8 4.5 0.8";
        d["pdf"] = $"s:{Page}|a:M12 11 V17.5 M9.25 14.75 L12 17.5 L14.75 14.75";

        // the way something moves when it comes from a side
        d["dir.left"] = "a:M4 12 H20 M14.5 6.5 L20 12 L14.5 17.5";
        d["dir.right"] = "a:M20 12 H4 M9.5 6.5 L4 12 L9.5 17.5";
        d["dir.top"] = "a:M12 4 V20 M6.5 14.5 L12 20 L17.5 14.5";
        d["dir.bottom"] = "a:M12 20 V4 M6.5 9.5 L12 4 L17.5 9.5";
        d["dir.topLeft"] = "a:M6 6 L18 18 M10.5 18 H18 V10.5";
        d["dir.topRight"] = "a:M18 6 L6 18 M13.5 18 H6 V10.5";
        d["dir.bottomLeft"] = "a:M6 18 L18 6 M10.5 6 H18 V13.5";
        d["dir.bottomRight"] = "a:M18 18 L6 6 M13.5 6 H6 V13.5";

        // other choices of an effect
        d["option.smooth"] = $"s:{Slide}|b:{Slide}";
        d["option.black"] = $"s:{Slide}|F:R5.5 7.5 13 9 0.5";
        d["option.vertical"] = $"s:{Slide}|a:M8 8 V16 M12 8 V16 M16 8 V16";
        d["option.horizontal"] = $"s:{Slide}|a:M7 9 H17 M7 12 H17 M7 15 H17";
        d["option.vertical.out"] = $"s:{Slide}|d:M12 5 V19|a:M9.5 12 H5.5 M7.5 10 L5.5 12 L7.5 14 M14.5 12 H18.5 M16.5 10 L18.5 12 L16.5 14";
        d["option.vertical.in"] = $"s:{Slide}|d:M12 5 V19|a:M5.5 12 H9.5 M7.5 10 L9.5 12 L7.5 14 M18.5 12 H14.5 M16.5 10 L14.5 12 L16.5 14";
        d["option.horizontal.out"] = $"s:{Slide}|d:M3 12 H21|a:M12 10 V7 M10 8.75 L12 7 L14 8.75 M12 14 V17 M10 15.25 L12 17 L14 15.25";
        d["option.horizontal.in"] = $"s:{Slide}|d:M3 12 H21|a:M12 7 V10 M10 8.25 L12 10 L14 8.25 M12 17 V14 M10 15.75 L12 14 L14 15.75";
        d["option.in"] = "s:R9 9 6 6 1|a:M3.5 3.5 L7 7 M7 4 V7 H4 M20.5 20.5 L17 17 M17 20 V17 H20";
        d["option.out"] = "s:R9 9 6 6 1|a:M7 7 L3.5 3.5 M3.5 6.5 V3.5 H6.5 M17 17 L20.5 20.5 M20.5 17.5 V20.5 H17.5";
        d["option.wedge"] = "s:O12 12 8.5|a:M6 6 L12 12 L18 6";
        d["option.object"] = "a:R7 7 10 10 1.5|F:O12 12 1.4";
        d["option.slide"] = $"s:{Slide}|F:O12 12 1.4";
        foreach (var n in new[] { 1, 2, 3, 4, 8 })
            d["option.spokes" + n.ToString(CultureInfo.InvariantCulture)] = "s:O12 12 8.5|a:" + string.Join(' ', Enumerable.Range(0, n).Select(i =>
                string.Create(CultureInfo.InvariantCulture, $"M12 12 L{12 + 8.5 * Math.Sin(i * 2 * Math.PI / n):0.##} {12 - 8.5 * Math.Cos(i * 2 * Math.PI / n):0.##}")));
    }
}
