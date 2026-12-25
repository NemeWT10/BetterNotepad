using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Commands for selected objects: look, order, groups, alignment, size.
public sealed partial class SlidesView
{
    private bool _alignsToSlide;
    private IReadOnlyList<int> _lastGroup = [];

    private bool HasShapes => SelectedIds.Count > 0;

    /// <summary>Everything about the look of the first selected shape; null for tables, charts and the like.</summary>
    private PageShapeLook? LookHere => _wanted is { } w && SelectedShapes.FirstOrDefault(static s => s is AutoShape or PictureShape or ConnectorShape) is { } s && w.Page.Find(s.Id) is { } now ? PageResolver.Of(w.Presentation, w.Page).LookOf(now) : null;

    private static RibbonColor? ColorOf(Fill fill) => fill switch { SolidFill s => new RibbonColor(s.Color), NoFill => RibbonColor.None, _ => null };

    private void ConnectObjects(RibbonCommands c)
    {
        Set<string>("slides.shape.insert", DrawShape);
        Act("slides.textbox", () => DrawShape("textBox"));
        Set<string>("slides.shape.change", p => Editor.SetGeometry(p), () => LookHere?.Preset, () => SelectedShapes.Any(static s => s is AutoShape));
        Set<string>("slides.shape.style", v => { if (StyleOf(v) is { } s) Editor.SetShapeStyle(s); }, can: () => LookHere is not null);
        Set<RibbonColor>("slides.object.fill", v => Editor.SetFill(IsNone(v) ? FillSpec.None : FillSpec.Of(ToObject(v))), () => LookHere is { } l ? ColorOf(l.Fill) : null, () => LookHere is not null);
        Set<RibbonColor>("slides.object.outline", v => Editor.SetLine(IsNone(v) ? LineSpec.None : new LineSpec { Fill = FillSpec.Of(ToObject(v)) }), () => LookHere is { } l ? ColorOf(l.Line.Fill) : null, () => LookHere is not null);
        Set<double>("slides.object.outline.width", v => Editor.SetLine(new LineSpec { Width = v }), () => LookHere?.Line.Width, () => LookHere is not null);
        Set<string>("slides.object.outline.dash", v => Editor.SetLine(new LineSpec { Dash = v }), can: () => LookHere is not null);
        Set<string>("slides.object.outline.ends", SetEnds, () => LookHere is { Line: { } l } ? EndsOf(l) : null, () => SelectedShapes.Any(static s => s is ConnectorShape));

        Act("slides.object.front", () => Editor.OrderShapes(OrderMove.Forward), () => HasShapes);
        Act("slides.object.back", () => Editor.OrderShapes(OrderMove.Backward), () => HasShapes);
        Act("slides.object.front.all", () => Editor.OrderShapes(OrderMove.ToFront), () => HasShapes);
        Act("slides.object.back.all", () => Editor.OrderShapes(OrderMove.ToBack), () => HasShapes);
        Act("slides.object.group.make", () => Editor.GroupShapes(), () => SelectedIds.Count > 1);
        Act("slides.object.group.split", Split, () => SelectedShapes.Any(static s => s is GroupShape));
        Act("slides.object.group.again", () =>
        {
            SelectShapes([.. _lastGroup.Where(id => Front?.Find(id) is not null)]);
            if (SelectedIds.Count > 1) Editor.GroupShapes();
        }, () => _lastGroup.Count(id => Front?.Find(id) is not null) > 1);
        Set<string>("slides.object.align.set", Align, can: () => HasShapes);
        c.Add<string>("slides.object.align.to", v => { _alignsToSlide = v == "slide"; RaiseState(); }, () => new RibbonState(CanEdit && HasShapes, false, _alignsToSlide || SelectedIds.Count == 1 ? "slide" : "selection"));
        Act("slides.object.rotate.right", () => Editor.RotateShapes(90), () => HasShapes);
        Act("slides.object.rotate.left", () => Editor.RotateShapes(-90), () => HasShapes);
        Act("slides.object.flip.v", () => Editor.FlipShapes(true), () => HasShapes);
        Act("slides.object.flip.h", () => Editor.FlipShapes(false), () => HasShapes);
        Set<double>("slides.object.height", v => Resize(null, v), () => FirstFrame?.Height, () => HasShapes);
        Set<double>("slides.object.width", v => Resize(v, null), () => FirstFrame?.Width, () => HasShapes);
        Mark("slides.object.lock", Editor.SetAspectLock, () => SelectedShapes.All(static s => s.Locks.HasFlag(ShapeLocks.Aspect)), () => HasShapes);
        Open("slides.object.text", () => { if (OnlyShape is { } s) OpenShape(s, all: false); }, () => OnlyShape is AutoShape);
        c.Add("slides.object.save", () => SaveAsPicture(true), () => HasShapes);
    }

    private ShapeFrame? FirstFrame => SelectedIds.Count > 0 ? FrameOf(SelectedIds[0]) : null;

    private void Split()
    {
        _lastGroup = [.. SelectedShapes.OfType<GroupShape>().SelectMany(static g => g.Children).Select(static s => s.Id)];
        Editor.UngroupShapes();
    }

    private void Align(string how)
    {
        var toSlide = _alignsToSlide || SelectedIds.Count == 1;
        if (how is "distributeH" or "distributeV") Editor.DistributeShapes(how[^1] == 'V', toSlide || SelectedIds.Count < 3);
        else Editor.AlignShapes(how switch { "center" => AlignKind.Center, "right" => AlignKind.Right, "top" => AlignKind.Top, "middle" => AlignKind.Middle, "bottom" => AlignKind.Bottom, _ => AlignKind.Left }, toSlide);
    }

    /// <summary>A size typed in: from the upper left corner, the other side follows where the proportions are locked.</summary>
    private void Resize(double? width, double? height)
    {
        var boxes = new Dictionary<int, ShapeBox>();
        foreach (var (id, f) in MovableFrames())
        {
            double w = width ?? f.Width, h = height ?? f.Height;
            if (KeepsProportions(id) && f is { Width: > 0, Height: > 0 })
            {
                if (width is not null) h = f.Height * w / f.Width;
                else w = f.Width * h / f.Height;
            }
            boxes[id] = f.WithSize(Math.Max(0, w), Math.Max(0, h), 1, 1).ToBox();
        }
        if (boxes.Count > 0) Editor.SetBoxes(boxes);
    }

    private void SetEnds(string v)
    {
        var none = new ArrowHead(ArrowKind.None, 1, 1);
        ArrowHead Of(ArrowKind k) => new(k, 1, 1);
        Editor.SetLine(v switch
        {
            "end" => new LineSpec { Start = none, End = Of(ArrowKind.Triangle) }, "start" => new LineSpec { Start = Of(ArrowKind.Triangle), End = none }, "both" => new LineSpec { Start = Of(ArrowKind.Triangle), End = Of(ArrowKind.Triangle) },
            "stealth" => new LineSpec { Start = none, End = Of(ArrowKind.Stealth) }, "open" => new LineSpec { Start = none, End = Of(ArrowKind.Open) }, "oval" => new LineSpec { Start = Of(ArrowKind.Oval), End = Of(ArrowKind.Oval) },
            "diamond" => new LineSpec { Start = Of(ArrowKind.Diamond), End = Of(ArrowKind.Diamond) }, _ => new LineSpec { Start = none, End = none },
        });
    }

    private static string? EndsOf(LineLook l) => (l.Head.Kind, l.Tail.Kind) switch
    {
        (ArrowKind.None, ArrowKind.None) => "none", (ArrowKind.None, ArrowKind.Triangle) => "end", (ArrowKind.Triangle, ArrowKind.None) => "start", (ArrowKind.Triangle, ArrowKind.Triangle) => "both", (ArrowKind.None, ArrowKind.Stealth) => "stealth",
        (ArrowKind.None, ArrowKind.Open) => "open", (ArrowKind.Oval, ArrowKind.Oval) => "oval", (ArrowKind.Diamond, ArrowKind.Diamond) => "diamond", _ => null,
    };
}
