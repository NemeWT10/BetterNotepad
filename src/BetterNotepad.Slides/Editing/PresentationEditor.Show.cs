using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

// How the show runs (presProps.xml).
public sealed partial class PresentationEditor
{
    /// <summary>What PowerPoint writes when somebody confirms its window without changing anything.</summary>
    private const string UsualShow = "<p:showPr showNarration=\"1\"><p:present/><p:sldAll/></p:showPr>";

    /// <summary>
    /// Kind of show, loop, animations, times, pen and range of slides, in one step: take <see cref="Presentation.Show"/> and change what is
    /// wished. What the file says besides (laser color, a custom show while the range stays) is kept.
    /// </summary>
    public void SetShow(ShowSettings settings)
    {
        var was = Presentation.Show;
        if (settings.Range is var (from, to))
        {
            var first = Math.Clamp(from, 1, Math.Max(Presentation.Slides.Length, 1));
            settings = settings with { Range = (first, Math.Clamp(to, first, Math.Max(Presentation.Slides.Length, first))) };
        }
        if (settings == was) return;
        var properties = Presentation.Properties.Change((e, root) =>
        {
            var show = root.Child("p:showPr") is { } there ? Fragment.Parse(Presentation.Properties.Fragment.Slice(there)) : Fragment.Parse(UsualShow);
            var edit = new XmlEdit(show);
            var x = show.Element;
            Flag("loop", settings.Loop, was.Loop, false);
            Flag("showNarration", !settings.WithoutNarration, !was.WithoutNarration, false);
            Flag("showAnimation", !settings.WithoutAnimation, !was.WithoutAnimation, true);
            Flag("useTimings", settings.UseTimings, was.UseTimings, true);
            if (settings.Mode != was.Mode) edit.SetOne(x, ["p:present", "p:browse", "p:kiosk"], settings.Mode switch { "browse" => "<p:browse/>", "kiosk" => "<p:kiosk/>", _ => "<p:present/>" }, Orders.Show);
            if (settings.Range != was.Range)
                edit.SetOne(x, ["p:sldAll", "p:sldRg", "p:custShow"], settings.Range is var (a, b) ? string.Create(CultureInfo.InvariantCulture, $"<p:sldRg st=\"{a}\" end=\"{b}\"/>") : "<p:sldAll/>", Orders.Show);
            if (!Equals(settings.PenColor, was.PenColor)) edit.Set(x, "p:penClr", settings.PenColor is { } pen ? $"<p:penClr>{XmlWriting.Write(pen)}</p:penClr>" : null, Orders.Show);
            e.Set(root, "p:showPr", edit.Apply(), Orders.PresentationProperties);

            void Flag(string name, bool on, bool before, bool usual)
            {
                if (on != before) edit.SetAttribute(x, name, on == usual ? null : on ? "1" : "0");
            }
        });
        Apply(SlideEditKind.Properties, Presentation with { Properties = properties }, Selection);
    }
}
