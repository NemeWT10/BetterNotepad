using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Slides.Wpf.View;

// Transitions and animations on the canvas: trying them out, the numbers beside animated objects, their names.
public sealed partial class SlidesView
{
    private FrameworkElement? _player;
    private readonly List<(Rect Box, int Effect)> _effectNumbers = [];
    private Dictionary<(EffectClass, int), string>? _effectNames;
    private (string Page, int Effect)? _chosenEffect;

    internal bool IsPlaying => _player is not null;

    /// <summary>The animation that is chosen in the panel or by its number: its place in the list of the slide; −1 = none.</summary>
    internal int ChosenEffect => _chosenEffect is { } c && c.Page == FrontSlide?.Part && c.Effect < FrontSlide.Timing.Effects.Length ? c.Effect : -1;

    internal bool CanPlay => _services.Player is not null && _mode != SlidesViewMode.Sorter;

    private bool HasEffects => FrontSlide is { Timing.Effects.IsEmpty: false };

    private void ConnectPlaying(RibbonCommands c)
    {
        c.Toggle("slides.transition.preview", () => { if (!StopPlaying()) Play(transition: true, animations: false); }, () => IsPlaying, () => CanPlay && FrontSlide?.Transition is not null);
        c.Toggle("slides.anim.preview", () => { if (!StopPlaying()) Play(transition: false, animations: true); }, () => IsPlaying, () => CanPlay && HasEffects);
        Check("slides.anim.preview.auto", v => Change(_options with { AutoPreview = v }), () => _options.AutoPreview);
        c.Toggle("slides.anim.pane", () => ToggleSide(SidePane.Animation), () => _side == SidePane.Animation);
    }

    /// <summary>Plays on the canvas what the show would do; a click or Esc ends it.</summary>
    internal void Play(bool transition, bool animations, int first = 0, int? count = null)
    {
        StopPlaying();
        if (_services.Player is not { } player || FrontSlide is not { } slide || _mode == SlidesViewMode.Sorter) return;
        CloseFloating();
        FrameworkElement? made = null;
        made = player.Create(new SlidePreview(Document, slide) { Transition = transition, Animations = animations, FirstEffect = first, Count = count }, () =>
        {
            if (_player == made) StopPlaying();
        });
        made.IsHitTestVisible = false;
        _player = made;
        _overlay.Children.Insert(0, made);
        PlacePlayer();
        _surface.RedrawOver();
        _surface.RedrawTop();
        RaiseState();
    }

    private bool StopPlaying()
    {
        if (_player is not { } p) return false;
        _player = null;
        _overlay.Children.Remove(p);
        _surface.RedrawOver();
        _surface.RedrawTop();
        RaiseState();
        return true;
    }

    /// <summary>Exactly over the slide.</summary>
    private void PlacePlayer()
    {
        if (_player is null) return;
        var r = _surface.Geometry.ToView(new Rect(_surface.Geometry.Page));
        (_player.Width, _player.Height) = (r.Width, r.Height);
        System.Windows.Controls.Canvas.SetLeft(_player, r.X);
        System.Windows.Controls.Canvas.SetTop(_player, r.Y);
    }

    // ───────────── numbers and names ─────────────

    /// <summary>For every effect the click that starts it: 1, 2…; 0 = by itself when the slide comes.</summary>
    internal static IReadOnlyList<int> ClicksOf(SlideTiming timing)
    {
        var list = new List<int>(timing.Effects.Length);
        var click = 0;
        foreach (var step in timing.Steps)
        {
            if (step.OnClick) click++;
            for (var i = 0; i < step.Effects.Length; i++) list.Add(click);
        }
        return list;
    }

    /// <summary>The name of an effect as the gallery has it, else PowerPoint's; paths drawn by hand and unknown numbers only say what kind they are.</summary>
    internal string NameOf(AnimationEffect e) => _ribbonLabels["anim." + (EffectName(e) ?? "")] is var known && EffectName(e) is not null ? known
        : EffectNames.Of(e.Class, e.Preset, Labels.Polish) ?? Labels[e.Class switch { EffectClass.Entrance => "anim.entrance", EffectClass.Exit => "anim.exit", EffectClass.Motion => "anim.motion", EffectClass.Media => "anim.media", _ => "anim.emphasis" }];

    /// <summary>"in.fly", "emph.spin"…; null for effects the gallery does not have.</summary>
    internal string? EffectName(AnimationEffect e)
    {
        if (_effectNames is null)
        {
            _effectNames = [];
            foreach (var name in SlidesEffects.Animations(_ribbonLabels, none: false).Select(static c => (string)c.Value))
                // effects whose direction is part of their number ("float") are there with each of their options
                foreach (var option in SlidesEffects.AnimationOptions(name, ThemeHere, _ribbonLabels).Select(static o => o.Value as string).Append(null))
                    if (SlidesEffects.Preset(name, option) is { } p) _effectNames.TryAdd((ClassOf(p.Class), p.Id), name);
        }
        return _effectNames.GetValueOrDefault((e.Class, e.Preset));
    }

    internal static EffectClass ClassOf(string name) => name switch { "entr" => EffectClass.Entrance, "exit" => EffectClass.Exit, "path" => EffectClass.Motion, "mediacall" => EffectClass.Media, _ => EffectClass.Emphasis };

    internal void ChooseEffect(int effect)
    {
        if (FrontSlide is not { } slide) return;
        _chosenEffect = effect < 0 ? null : (slide.Part, effect);
        if (effect >= 0 && effect < slide.Timing.Effects.Length && slide.Find(slide.Timing.Effects[effect].Target.Shape) is { } s && !SelectedIds.Contains(s.Id)) SelectShapes([s.Id]);
        UpdateSide();
        _surface.RedrawTop();
        RaiseState();
    }

    /// <summary>Small numbers at the left of animated objects, while the panel is open or an animated object is selected.</summary>
    private void PaintEffectNumbers(DrawingContext dc, Skin skin, TextScale scale)
    {
        _effectNumbers.Clear();
        if (IsPlaying || _mode != SlidesViewMode.Normal || FrontSlide is not { } slide || !HasEffects) return;
        var effects = slide.Timing.Effects;
        if (_side != SidePane.Animation && !effects.Any(e => SelectedIds.Contains(e.Target.Shape))) return;
        var clicks = ClicksOf(slide.Timing);
        var used = new Dictionary<(int Shape, int Click), Rect>();
        for (var i = 0; i < effects.Length; i++)
        {
            var id = effects[i].Target.Shape;
            // several effects of one click stand behind one number
            if (used.TryGetValue((id, clicks[i]), out var same))
            {
                _effectNumbers.Add((same, i));
                continue;
            }
            if (FrameOf(id) is not { } f) continue;
            var at = _surface.Geometry.ToView(Rect.Transform(new Rect(0, 0, f.Width, f.Height), f.ToPage).TopLeft);
            var before = used.Keys.Count(k => k.Shape == id);
            var box = new Rect(Math.Max(2, Math.Round(at.X) - 25), Math.Round(at.Y) + before * 19, 20, 17);
            used[(id, clicks[i])] = box;
            _effectNumbers.Add((box, i));
            var on = ChosenEffect >= 0 && effects[ChosenEffect].Target.Shape == id && clicks[ChosenEffect] == clicks[i];
            dc.DrawRoundedRectangle(on ? skin.AccentFill : skin.Surface, skin.Pen(on ? skin.Accent : skin.BorderStrong, 1), new Rect(box.X + 0.5, box.Y + 0.5, box.Width - 1, box.Height - 1), 4, 4);
            var t = Txt.Make(clicks[i].ToString(CultureInfo.InvariantCulture), 10.5, on ? skin.OnAccent : skin.Text, scale, semi: true);
            Txt.Line(dc, t, box.X + (box.Width - t.Width) / 2, box.Y + box.Height / 2, scale);
        }
    }

    private bool IsOnEffectNumber(Point at) => _effectNumbers.Any(n => n.Box.Contains(at));

    private bool PressEffectNumber(Point at)
    {
        var hit = _effectNumbers.FindIndex(n => n.Box.Contains(at));
        if (hit < 0) return false;
        ChooseEffect(_effectNumbers[hit].Effect);
        return true;
    }
}
