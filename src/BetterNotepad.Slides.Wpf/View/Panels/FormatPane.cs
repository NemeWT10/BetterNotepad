using System.Collections.Immutable;
using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>Everything about the look of what is selected, in numbers; with nothing selected the background of the slide.</summary>
internal sealed class FormatPane(SlidesView view) : RowsPart(view)
{
    private PageShapeLook? _look;
    private Shape? _shape;

    private PresentationEditor Editor => View.Editor;

    protected override string Kind => _shape switch
    {
        null => "background", PictureShape => "picture", ConnectorShape => "line", TableShape => "table", ChartShape => "frame", GroupShape => "group", AutoShape => "shape", _ => "frame",
    };

    public override string Title => Labels["format." + Kind];

    public override void Refresh()
    {
        _shape = Editor.SelectedShapes.FirstOrDefault();
        _look = View.FirstLook;
        base.Refresh();
    }

    protected override void Build()
    {
        if (Kind == "background")
        {
            Background();
            return;
        }
        if (_look is not null)
        {
            if (Kind != "line") Section("fill", FillRows);
            Section("line", LineRows);
            if (Kind == "picture") Section("picture", PictureRows);
            Section("shadow", ShadowRows, open: false);
            Section("effects", EffectRows, open: false);
        }
        if (Kind == "table") Section("cells", CellRows);
        Section("size", SizeRows);
        if (Kind == "shape") Section("textbox", TextRows, open: false);
        Section("alt", () =>
        {
            // the shape is named when the rows are read: the text goes to the one it was typed for
            Lines("alt.text", () => _shape?.Description ?? "", text =>
            {
                if (_altFor is { } id && Editor.Page?.Find(id) is { } s && s.Description != text) View.Edit(() => Editor.SetDescription(id, text));
            });
            Reads(() => _altFor = _shape?.Id);
            Note("alt.note");
        }, open: false);
    }

    private int? _altFor;

    // ───────────── fill and line ─────────────

    private static readonly string[] Fills = ["fill.none", "fill.solid", "fill.gradient", "fill.pattern", "fill.picture"];

    private static int KindOf(Fill? fill) => fill switch { SolidFill => 1, GradientFill => 2, PatternFill => 3, PictureFill => 4, _ => 0 };

    /// <summary>A color by its name in the theme where it has one.</summary>
    private ObjectColor Named(Rgba c) => View.Named(c);

    private ObjectColor FirstColor(Fill? fill) => fill switch { SolidFill s => Named(s.Color), GradientFill { Stops: [var a, ..] } => Named(a.Color), PatternFill p => Named(p.Foreground), _ => new ObjectColor(View.ThemeHere.Color("accent1"), "accent1") };

    private void FillRows() => FillRows(() => _look?.Fill, f => View.Edit(() => Editor.SetFill(f)), "slides.object.fill");

    /// <summary>The same rows for a shape and for the background.</summary>
    private void FillRows(Func<Fill?> get, Action<FillSpec> set, string command)
    {
        Radio(Fills, () => KindOf(get()), i =>
        {
            if (i == KindOf(get())) return;
            var c = FirstColor(get());
            if (i == 4) View.PickFillPicture(set);
            else set(i switch { 0 => FillSpec.None, 1 => FillSpec.Of(c), 2 => SlidesView.GradientOf("light.down", c), _ => new PatternFillSpec("pct25", c, new ObjectColor(null, "bg1")) });
        });
        When(Color("color", () => get() is SolidFill s ? s.Color with { Value = s.Color.Value | 0xFF000000 } : null, c => set(SlidesView.IsNone(c) ? FillSpec.None : FillSpec.Of(SlidesView.ToObject(c), Transparency()))), () => get() is SolidFill);
        When(Number("transparency", RibbonUnit.Percent, 0, 100, 5, () => Math.Round(Transparency() * 100), v =>
        {
            if (get() is SolidFill s) set(FillSpec.Of(Named(s.Color with { Value = s.Color.Value | 0xFF000000 }), v / 100));
        }), () => get() is SolidFill);

        // gradient: its colors from first to last, the way they run
        for (var i = 0; i < 4; i++)
        {
            var n = i;
            When(Color("stop" + (n + 1), () => get() is GradientFill g && n < g.Stops.Count ? g.Stops[n].Color : null, c =>
            {
                if (get() is GradientFill g && !SlidesView.IsNone(c)) set(Spec(g, stops => stops.SetItem(n, stops[n] with { Color = SlidesView.ToObject(c) })));
            }), () => get() is GradientFill g && n < g.Stops.Count);
        }
        When(Number("angle", RibbonUnit.None, 0, 359, 15, () => get() is GradientFill g ? Math.Round(g.Angle) : null, v =>
        {
            if (get() is GradientFill g) set(Spec(g) with { Angle = v });
        }), () => get() is GradientFill { Kind: GradientKind.Linear });
        When(Check("radial", () => get() is GradientFill { Kind: not GradientKind.Linear }, on =>
        {
            if (get() is GradientFill g) set(Spec(g) with { Path = on ? "circle" : null });
        }), () => get() is GradientFill);
        if (command.Length > 0)
            When(Choice("pattern", () => get() is PatternFill p ? p.Name : "", new RibbonPopup(new ChoicesPart(command + ".pattern", 4, 56, 40))), () => get() is PatternFill);

        double Transparency() => get() is SolidFill s ? 1 - s.Color.A / 255.0 : 0;

        GradientFillSpec Spec(GradientFill g, Func<ImmutableArray<GradientStop>, ImmutableArray<GradientStop>>? change = null)
        {
            ImmutableArray<GradientStop> stops = [.. g.Stops.Select(s => new GradientStop(s.Position, Named(s.Color with { Value = s.Color.Value | 0xFF000000 }), 1 - s.Color.A / 255.0))];
            return new GradientFillSpec(change?.Invoke(stops) ?? stops, g.Angle, g.Kind switch { GradientKind.Circle => "circle", GradientKind.Rectangle => "rect", _ => null });
        }
    }

    private void LineRows()
    {
        Color("color", () => _look?.Line.Fill is SolidFill s ? s.Color : null, c => View.Edit(() => Editor.SetLine(SlidesView.IsNone(c) ? LineSpec.None : new LineSpec { Fill = FillSpec.Of(SlidesView.ToObject(c)) })), "color.noline");
        Number("width", RibbonUnit.Points, 0, 1584, 0.25, () => _look?.Line.Width, v => View.Edit(() => Editor.SetLine(new LineSpec { Width = v })));
        Choice("dash", () => Labels[_look?.Line.Dash.Count > 0 ? "pane.dash.some" : "pane.dash.solid"], View.PopupOf("slides.object.outline.dash"));
        if (Kind == "line") Choice("ends", () => Labels[_look?.Line is { Head.Kind: ArrowKind.None, Tail.Kind: ArrowKind.None } ? "pane.ends.none" : "pane.ends.some"], View.PopupOf("slides.object.outline.ends"));
    }

    // ───────────── effects ─────────────

    private void ShadowRows()
    {
        Check("shadow.on", () => _look?.Shadow is not null, on => Shadow(on ? SlidesView.ShadowOf("bottomRight") : ShadowSpec.None));
        bool On() => _look?.Shadow is not null;
        When(Color("color", () => _look?.Shadow is { } s ? s.Color with { Value = s.Color.Value | 0xFF000000 } : null, c =>
        {
            if (Now() is { } s && !SlidesView.IsNone(c)) Shadow(s with { Color = SlidesView.ToObject(c) });
        }), On);
        When(Number("transparency", RibbonUnit.Percent, 0, 100, 5, () => Now() is { } s ? Math.Round(s.Transparency * 100) : null, v => Change(s => s with { Transparency = v / 100 })), On);
        When(Number("blur", RibbonUnit.Points, 0, 100, 1, () => Now()?.Blur, v => Change(s => s with { Blur = v })), On);
        When(Number("distance", RibbonUnit.Points, 0, 200, 1, () => Now()?.Distance, v => Change(s => s with { Distance = v })), On);
        When(Number("angle", RibbonUnit.None, 0, 359, 15, () => Now() is { } s ? Math.Round(s.Angle) : null, v => Change(s => s with { Angle = v })), On);

        ShadowSpec? Now() => _look?.Shadow is { } s ? new ShadowSpec(Named(s.Color with { Value = s.Color.Value | 0xFF000000 }), 1 - s.Color.A / 255.0, s.Blur, s.Distance, s.Angle, s.ScaleX) : null;
        void Shadow(ShadowSpec s) => View.Edit(() => Editor.SetEffects(new EffectSpec { Shadow = s }));
        void Change(Func<ShadowSpec, ShadowSpec> change)
        {
            if (Now() is { } s) Shadow(change(s));
        }
    }

    private void EffectRows()
    {
        double Points(string child, string attribute) => (_look?.Effects?.Child(child)?.Double(attribute) ?? 0) / 12700;
        Number("glow", RibbonUnit.Points, 0, 150, 1, () => Points("a:glow", "rad"), v => View.Edit(() => Editor.SetEffects(new EffectSpec { Glow = (v, new ObjectColor(null, "accent1"), 0.6) })));
        Number("softedge", RibbonUnit.Points, 0, 100, 1, () => Points("a:softEdge", "rad"), v => View.Edit(() => Editor.SetEffects(new EffectSpec { SoftEdge = v })));
        Number("reflection", RibbonUnit.Percent, 0, 100, 5, () => (_look?.Effects?.Child("a:reflection") is { } r ? (r.Double("endPos") ?? 100000) : 0) / 1000,
            v => View.Edit(() => Editor.SetEffects(new EffectSpec { Reflection = v <= 0 ? ReflectionSpec.None : new ReflectionSpec(0.5, v / 100, 0, 0.5) })));
    }

    // ───────────── size, text, picture, cells ─────────────

    private void SizeRows()
    {
        var command = View.Commands;
        Number("height", RibbonUnit.Centimeters, 0, 420, 0.1, () => View.FirstBox?.Height, v => command.Execute("slides.object.height", v));
        Number("width.size", RibbonUnit.Centimeters, 0, 420, 0.1, () => View.FirstBox?.Width, v => command.Execute("slides.object.width", v));
        if (Kind is not ("table" or "frame")) Number("rotation", RibbonUnit.None, -360, 360, 15, () => View.FirstBox?.Rotation is { } r ? Math.Round(r, 1) : null, v => Move(b => b with { Rotation = (v % 360 + 360) % 360 }));
        Number("x", RibbonUnit.Centimeters, -420, 420, 0.1, () => View.FirstBox?.X, v => Move(b => b with { X = Objects.ShapeFrame.Emu(v) }));
        Number("y", RibbonUnit.Centimeters, -420, 420, 0.1, () => View.FirstBox?.Y, v => Move(b => b with { Y = Objects.ShapeFrame.Emu(v) }));
        Check("aspect", () => _shape?.Locks.HasFlag(ShapeLocks.Aspect), on => View.Edit(() => Editor.SetAspectLock(on)));

        void Move(Func<ShapeBox, ShapeBox> change)
        {
            if (_shape is { } s) View.Edit(() => Editor.SetBoxes(new Dictionary<int, ShapeBox> { [s.Id] = change(Editor.BoxOnPage(s.Id)) }));
        }
    }

    private BodyLook? Body => _shape is AutoShape s && Editor.Page is { } page ? Editor.Resolver(page).BodyOf(s) : null;

    private void TextRows()
    {
        void Set(BodyFormat f) => View.Edit(() => Editor.FormatBody(f));
        Radio(["fit.none", "fit.shrink", "fit.grow"], () => Body?.Autofit switch { AutofitKind.Shrink => 1, AutofitKind.Grow => 2, _ => 0 }, i => Set(new BodyFormat { Autofit = i switch { 1 => AutofitKind.Shrink, 2 => AutofitKind.Grow, _ => AutofitKind.None } }));
        Check("wrap", () => Body?.Wrap, on => Set(new BodyFormat { Wrap = on }));
        Number("left", RibbonUnit.Centimeters, 0, 55, 0.05, () => Body?.Left, v => Set(new BodyFormat { Left = v }));
        Number("right", RibbonUnit.Centimeters, 0, 55, 0.05, () => Body?.Right, v => Set(new BodyFormat { Right = v }));
        Number("top", RibbonUnit.Centimeters, 0, 55, 0.05, () => Body?.Top, v => Set(new BodyFormat { Top = v }));
        Number("bottom", RibbonUnit.Centimeters, 0, 55, 0.05, () => Body?.Bottom, v => Set(new BodyFormat { Bottom = v }));
        Number("columns", RibbonUnit.None, 1, 16, 1, () => Body?.Columns, v => Set(new BodyFormat { Columns = (int)Math.Round(v) }));
        When(Number("columngap", RibbonUnit.Centimeters, 0, 55, 0.1, () => Body?.ColumnGap, v => Set(new BodyFormat { ColumnGap = v })), () => Body?.Columns > 1);
    }

    private void PictureRows()
    {
        foreach (var (name, min, max, step) in new[] { ("brightness", -100, 100, 5), ("contrast", -100, 100, 5), ("transparency", 0, 100, 5) })
            Number(name, RibbonUnit.Percent, min, max, step, () => View.Commands.State("slides.picture." + name).Value as double?, v => View.RunCommand("slides.picture." + name, v));
        Choice("recolor", () => Labels["pane.choose"], View.PopupOf("slides.picture.recolor"));
        Button("picture.reset", () => View.RunCommand("slides.picture.reset"));
    }

    private void CellRows()
    {
        Color("color", () => View.CellFill, c => View.RunCommand("slides.table.shading", c));
        Choice("margins", () => View.Commands.State("slides.table.margins.set").Value is string m ? Labels["pane.margins." + m] : Labels["pane.choose"], View.PopupOf("slides.table.margins.set"));
        Number("height", RibbonUnit.Centimeters, 0, 420, 0.1, () => View.Commands.State("slides.table.height").Value as double?, v => View.RunCommand("slides.table.height", v));
        Number("width.size", RibbonUnit.Centimeters, 0, 420, 0.1, () => View.Commands.State("slides.table.width").Value as double?, v => View.RunCommand("slides.table.width", v));
    }

    // ───────────── background ─────────────

    private void Background()
    {
        Fill? Now() => View.Front is { } page ? Editor.Resolver(page).BackgroundOf(page).Fill : null;
        Section("background", () =>
        {
            FillRows(Now, f => View.Edit(() => Editor.SetBackground(f)), "");
            When(Check("background.hide", () => View.Front is Slide { ShowsMasterShapes: false }, on => View.Edit(() => Editor.ShowMasterShapes(!on))), () => View.Front is Slide or SlideLayout);
            Button("background.all", () => View.RunCommand("slides.background.all"));
            Button("background.reset", () => View.RunCommand("slides.background.reset"));
        });
        Note("background.note");
    }
}
