using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// How a film or sound plays in the show.
public sealed partial class SlidesView
{
    private static readonly Dictionary<string, double> Volumes = new() { ["low"] = 0.33, ["medium"] = 0.66, ["high"] = 1 };

    private MediaSettings? MediaHere => PictureHere is { Media: not null } p ? Editor.GetMedia(p.Id) : null;

    private void ConnectMedia(RibbonCommands c)
    {
        bool Media() => PictureHere is { Media: not null };
        bool Film() => PictureHere is { Media.IsVideo: true };
        Set<string>("slides.media.volume.set", v => Change(v == "mute" ? new MediaChange { Muted = true } : new MediaChange { Muted = false, Volume = Volumes[v] }),
            // the closest step
            () => MediaHere is { } m ? m.Muted ? "mute" : Volumes.MinBy(x => Math.Abs(x.Value - m.Volume)).Key : null, Media);
        Set<string>("slides.media.start", v => Change(new MediaChange { Start = v switch { "auto" => MediaStart.AtOnce, "click" => MediaStart.OnClick, _ => MediaStart.InSequence }, Length = LengthHere() }),
            () => MediaHere?.Start switch { MediaStart.AtOnce => "auto", MediaStart.OnClick => "click", MediaStart.InSequence => "sequence", _ => null }, () => Media() && FrontSlide is { Timing.IsReadable: true });
        Mark("slides.media.loop", v => Change(new MediaChange { Loops = v }), () => MediaHere?.Loops, Media);
        Mark("slides.media.across", v => Change(new MediaChange { AcrossSlides = v }), () => MediaHere?.AcrossSlides, () => Media() && !Film());
        Mark("slides.media.fullscreen", v => Change(new MediaChange { FullScreen = v }), () => MediaHere?.FullScreen, Film);
        Mark("slides.media.hide", v => Change(new MediaChange { Hidden = v }), () => MediaHere?.Hidden, Media);

        void Change(MediaChange change)
        {
            if (PictureHere is { } p) Editor.ChangeMedia(p.Id, change);
        }
    }

    /// <summary>Of the film in the file; one that only is linked stays unknown.</summary>
    private double LengthHere()
    {
        if (Front is not { } page || PictureHere is not { Media: { } m }) return 0;
        return Editor.Package.RelById(page.Part, m.EmbedRelId ?? m.RelId) is { External: false } r && Editor.Package.Exists(r.Target) ? MediaLength.Of(Editor.Package.ReadBytes(r.Target), System.IO.Path.GetExtension(r.Target)) : 0;
    }
}
