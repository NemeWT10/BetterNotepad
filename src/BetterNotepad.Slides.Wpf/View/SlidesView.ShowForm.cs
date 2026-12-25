using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Slides.Wpf.View;

// "Set up slide show": who runs it, which slides, with what, and the color of the pen. Kept in the file, as PowerPoint does.
public sealed partial class SlidesView
{
    private static readonly string[] ShowModes = ["present", "browse", "kiosk"];

    /// <summary>The pen's colors to choose from; the first is the usual one.</summary>
    private static readonly (string Hex, string Name)[] Pens = [("FF0000", "red"), ("000000", "black"), ("FFFFFF", "white"), ("0070C0", "blue"), ("00B050", "green"), ("FFC000", "orange"), ("FFFF00", "yellow"), ("7030A0", "purple")];

    private void ConnectShowForm()
    {
        Open("slides.show.setup", AskShow, () => Document.Slides.Length > 0);
        Mark("slides.show.timings", v => Editor.SetShow(Document.Show with { UseTimings = v }), () => Document.Show.UseTimings);
        Mark("slides.show.loop", v => Editor.SetShow(Document.Show with { Loop = v }), () => Document.Show.Loop);
    }

    private void AskShow()
    {
        var (now, count) = (Document.Show, Document.Slides.Length);
        var colors = Pens.Select(p => (Color: Hex(p.Hex), Name: Labels["pen." + p.Name])).ToList();
        var pen = now.PenColor is { } x ? x.Name == "a:schemeClr" ? ThemeHere.Color(x["val"] switch { "tx1" => "dk1", "bg1" => "lt1", "tx2" => "dk2", "bg2" => "lt2", var s => s ?? "" }) ?? colors[0].Color : Rgba.Parse(x["val"]) ?? colors[0].Color : colors[0].Color;
        var chosen = colors.FindIndex(c => c.Color == pen);
        // a color of the file that is not among them stands behind them
        if (chosen < 0) (chosen, colors) = (colors.Count, [.. colors, (pen, Labels["pen.own"])]);
        var row = new SwatchRow(colors, chosen);
        // the file counts from the first slide, people go by the numbers on the slides
        var off = Document.NumberOf(0) - 1;
        var (first, last) = now.Range is { } r ? (Math.Clamp(r.From, 1, count) + off, Math.Clamp(r.To, 1, count) + off) : (1 + off, count + off);
        OpenForm(new FormSpec(Labels["show.title"],
        [
            new FormChoice("mode", Labels["show.mode"], [.. ShowModes.Select(m => Labels["show." + m])], Math.Max(0, Array.IndexOf(ShowModes, now.Mode))), new FormChoice("part", Labels["show.slides"], [Labels["show.all"], Labels["show.some"]], now.Range is null ? 0 : 1),
            new FormNumber("from", Labels["show.from"], first, RibbonUnit.None, 1 + off, count + off), new FormNumber("to", Labels["show.to"], last, RibbonUnit.None, 1 + off, count + off), new FormCheck("loop", Labels["show.loop"], now.Loop),
            new FormCheck("timings", Labels["show.timings"], now.UseTimings), new FormCheck("silent", Labels["show.silent"], now.WithoutNarration), new FormCheck("still", Labels["show.still"], now.WithoutAnimation), new FormCustom("pen", Labels["show.pen"], row, () => row.Selected),
        ], Labels["ok"], v =>
        {
            var (mode, from, to, color) = (ShowModes[(int)v["mode"]], Number(v, "from"), Number(v, "to"), (int)v["pen"]);
            var next = now with
            {
                // a kiosk runs until somebody ends it
                Mode = mode, Loop = (bool)v["loop"] || mode == "kiosk", UseTimings = (bool)v["timings"], WithoutNarration = (bool)v["silent"], WithoutAnimation = (bool)v["still"], Range = IsPart(v) ? (from - off, to - off) : null,
            };
            if (color != chosen) next = next.WithPen(new ObjectColor(colors[color].Color));
            if (next != now) Edit(() => Editor.SetShow(next));
        })
        {
            Check = v => IsPart(v) && Number(v, "from") > Number(v, "to") ? Labels["show.wrong"] : null,
        });

        static int Number(IReadOnlyDictionary<string, object> v, string key) => (int)Math.Round((double)v[key]);

        // whoever types other numbers wants them
        bool IsPart(IReadOnlyDictionary<string, object> v) => (int)v["part"] == 1 || Number(v, "from") != first || Number(v, "to") != last;
    }
}
