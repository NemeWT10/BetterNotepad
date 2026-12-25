using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Objects;

namespace BetterNotepad.Slides.Wpf.View;

// Equations are edited in place: the equation editor lies over the equation, the text around makes room while typing.
public sealed partial class SlidesView
{
    private Border? _mathFrame;
    private MathEditorBox? _math;
    private TextPosition _mathAt;
    private bool _mathNew;

    internal MathEditorBox? MathBox => _math;

    private void ConnectEquations(RibbonCommands c)
    {
        bool Can() => Front is not null && _mode != SlidesViewMode.Sorter;
        Open("slides.equation", () => InsertEquation(null), Can);
        Open<MathGalleryItem>("slides.equation.insert", i => InsertEquation(i.Omml), Can);
        Open<MathGalleryItem>("slides.equation.piece", i => WithMath(e => e.Insert(i.Content)), Can);
        Open<string>("slides.equation.symbol", s => WithMath(e => e.Type(s)), Can);
        c.Add("slides.equation.done", () => CloseMath(true, focus: true), () => _math is not null);
        c.Toggle("slides.equation.display", () => SetDisplay(true), () => EquationHere?.Display == true, () => CanEdit && EquationHere is not null);
        c.Toggle("slides.equation.inline", () => SetDisplay(false), () => EquationHere?.Display == false, () => CanEdit && EquationHere is not null);
    }

    private EquationObject? ObjectAt(TextPosition at) => Editor.TextOf(at.Text) is { } body && at.Paragraph < body.Paragraphs.Length && at.Offset < body.Paragraphs[at.Paragraph].Length ? body.Paragraphs[at.Paragraph].ObjectAt(at.Offset) as EquationObject : null;

    /// <summary>The equation that is open, the one in front of or behind the caret, or the one that fills the selected box.</summary>
    private TextPosition? EquationPlace => EquationAtCaret ?? EquationInBox;

    private TextPosition? EquationAtCaret => _math is not null ? _mathAt : Editor.Selection.Text is not { } t ? null : ObjectAt(t.Start) is not null ? t.Start : t.Start.Offset > 0 && ObjectAt(t.Start.At(t.Start.Offset - 1)) is not null ? t.Start.At(t.Start.Offset - 1) : null;

    /// <summary>The equation of a selected box that holds nothing else.</summary>
    private TextPosition? EquationInBox
    {
        get
        {
            if (OnlyShape is not AutoShape { Text: { } body } box || Front is not { } page) return null;
            TextPosition? found = null;
            for (var i = 0; i < body.Paragraphs.Length; i++)
            {
                var p = body.Paragraphs[i];
                for (var at = 0; at < p.Length; at++)
                    if (p.ObjectAt(at) is EquationObject) found ??= new TextPosition(new TextRef(page.Part, box.Id), i, at);
                    else if (!char.IsWhiteSpace(p.Text[at])) return null;
            }
            return found;
        }
    }

    private EquationObject? EquationHere => EquationPlace is { } at ? ObjectAt(at) : null;

    /// <summary>Puts an equation at the caret, without one into a text box of its own; null = one to be written, with the editor open.</summary>
    internal void InsertEquation(string? omml)
    {
        if (!Writable()) return;
        CloseMath(true);
        // alone in its paragraph it stands on a line of its own
        var display = Editor.Selection.Text is not { } t || Editor.TextOf(t.Text) is { } body && body.Paragraphs[t.Start.Paragraph].Text.Trim().Length == 0;
        var before = Document;
        Edit(() => Editor.InsertEquation(omml ?? "<m:oMath/>", display));
        if (omml is not null || ReferenceEquals(before, Document) || Editor.Selection.Text is not { } now || now.Start.Offset == 0) return;
        _mathNew = true;
        EditEquation(now.Start.At(now.Start.Offset - 1));
    }

    private Rect? BoxOfEquation(TextPosition at) => PlaceOf(at.Text) is { } place && place.Flow.BoxesOf(new TextPoint(at.Paragraph, at.Offset), new TextPoint(at.Paragraph, at.Offset + 1)) is { Count: > 0 } boxes
        ? Rect.Transform(boxes.Aggregate(Rect.Union), place.To) : null;

    /// <summary>The equation under the pointer.</summary>
    private TextPosition? EquationUnder(Point at)
    {
        if (_scene is not { } scene || !CanEdit) return null;
        var page = _surface.Geometry.ToPage(at);
        if (ShapeHits.At(scene, page, 1) is not [var hit, ..] || hit.Piece.Shape is not AutoShape { Text: not null } s) return null;
        var text = new TextRef(scene.Page.Part, s.Id);
        if (TextAt(text, page) is not { Position: var p }) return null;
        foreach (var x in new[] { p.Offset, p.Offset - 1 })
            if (x >= 0 && ObjectAt(p.At(x)) is not null && BoxOfEquation(p.At(x)) is { } box && box.Contains(page)) return p.At(x);
        return null;
    }

    /// <summary>Opens the editor over an equation.</summary>
    /// <param name="click">Where the caret goes, units of the surface; null = to its end.</param>
    internal void EditEquation(TextPosition at, Point? click = null)
    {
        if (!Writable()) return;
        CloseMath(true);
        if (ObjectAt(at) is not { Math: { } omml } || BoxOfEquation(at) is null) return;
        var isNew = _mathNew;
        Select(new TextRange(at.At(at.Offset + 1)));
        _mathNew = isNew;
        _mathAt = at;
        var body = Editor.TextOf(at.Text)!;
        var p = body.Paragraphs[at.Paragraph];
        var look = Editor.StylesOf(at.Text).Of(p, p.PropsAt(at.Offset));
        var scale = Editor.BodyOf(at.Text) is { Autofit: AutofitKind.Shrink } b ? b.FontScale : 1;
        var ink = look.Fill is SolidFill f ? f.Color : Rgba.Black;
        _math = new MathEditorBox { Zoom = _surface.Geometry.Zoom, Clipboard = new EquationClipboard(this) };
        _math.Load(omml, new MathFactory(MathSettings.Presentation), look.Size * scale, Color.FromRgb(ink.R, ink.G, ink.B), Math.Max(60, _surface.Geometry.Page.Width));
        var ground = GroundUnder(at.Text.Shape);
        var brush = new SolidColorBrush(Color.FromRgb(ground.R, ground.G, ground.B));
        brush.Freeze();
        // on a slide of any color: a line in the accent that shows there, with a white one around it
        var line = new Border { Child = _math, Padding = new Thickness(2), CornerRadius = new CornerRadius(3), BorderThickness = new Thickness(1), Background = brush };
        line.BorderBrush = _math.Accent = Skin.Of(this).OnAny.Accent;
        _mathFrame = new Border { Child = line, CornerRadius = new CornerRadius(4), BorderThickness = new Thickness(1), BorderBrush = Brushes.White, Background = Brushes.White, UseLayoutRounding = true, SnapsToDevicePixels = true };
        _mathFrame.MouseDown += static (_, e) => e.Handled = true;
        _math.Changed += (_, _) =>
        {
            if (_math is not { } m) return;
            var now = m.Omml;
            Try(e => e.ReplaceEquation(_mathAt, now));
            PlaceMath();
            RaiseState();
        };
        _math.CaretMoved += (_, _) => RaiseState();
        _math.Committed += (_, _) => CloseMath(true, focus: true);
        _math.Cancelled += (_, _) => CloseMath(true, focus: true);
        _math.Emptied += (_, _) => CloseMath(true, focus: true);
        _math.Exited += (_, side) => CloseMath(true, focus: true, before: side is MathExit.Left or MathExit.Up);
        _overlay.Children.Add(_mathFrame);
        PlaceMath();
        UpdateCaret();
        if (click is { } c)
        {
            _overlay.UpdateLayout();
            _math.PlaceCaret(new Point((c.X - Canvas.GetLeft(_mathFrame) - 4) / _math.Scale, (c.Y - Canvas.GetTop(_mathFrame) - 4) / _math.Scale));
        }
        else _math.Enter(_mathNew ? MathExit.Left : MathExit.Right);
        _math.Focus();
        RaiseState();
    }

    /// <summary>The color behind the text of a shape: its own fill, or the slide.</summary>
    private Rgba GroundUnder(int shape)
    {
        if (Front is not { } page) return Rgba.White;
        var look = Editor.Resolver(page);
        if (page.Find(shape) is AutoShape s && look.LookOf(s).Fill is SolidFill f) return f.Color;
        return look.BackgroundOf(page).Fill is SolidFill b ? b.Color : Rgba.White;
    }

    private void PlaceMath()
    {
        if (_mathFrame is null || _math is null || BoxOfEquation(_mathAt) is not { } box) return;
        _math.Zoom = _surface.Geometry.Zoom;
        var r = _surface.Geometry.ToView(box);
        Canvas.SetLeft(_mathFrame, Math.Round(r.X) - 4);
        Canvas.SetTop(_mathFrame, Math.Round(r.Y) - 4);
    }

    /// <summary>Takes the edited equation into the presentation as one step; one left empty goes away.</summary>
    private void CloseMath(bool keep, bool focus = false, bool before = false)
    {
        if (_math is not { } box) return;
        var (at, omml, changed, isNew) = (_mathAt, box.Omml, box.Editor.CanUndo, _mathNew);
        var empty = box.Editor.Equation.Lines.All(static x => x.Items.Length == 0);
        _overlay.Children.Remove(_mathFrame);
        (_math, _mathFrame, _mathNew) = (null, null, false);
        EndTrying();
        if (ObjectAt(at) is not null)
        {
            if (empty)
            {
                if (isNew) Editor.Undo();
                else
                {
                    Editor.Select(new TextRange(at, at.At(at.Offset + 1)));
                    Editor.DeleteSelection(SlideEditKind.Equation);
                }
            }
            else
            {
                if (keep && changed)
                {
                    if (isNew) Editor.Amend(() => Editor.ReplaceEquation(at, omml));
                    else Editor.ReplaceEquation(at, omml);
                }
                Select(new TextRange(before ? at : at.At(at.Offset + 1)));
            }
        }
        UpdateCaret();
        if (focus) FocusDocument();
        RaiseState();
    }

    /// <summary>Runs something on the open equation, on the one at the caret, or on a new one.</summary>
    private void WithMath(Action<MathEditor> run)
    {
        if (_math is null)
        {
            if (EquationPlace is { } at) EditEquation(at);
            else InsertEquation(null);
        }
        if (_math is not { } m) return;
        run(m.Editor);
        m.Focus();
    }

    /// <summary>Between a line of its own and the line of the text.</summary>
    private void SetDisplay(bool display)
    {
        if (EquationPlace is not { } at || !Writable()) return;
        CloseMath(true);
        if (ObjectAt(at) is not { Math: { } omml } o || o.Display == display) return;
        var row = OmmlWriter.Write(new MathEquation(OmmlReader.Read(omml).Lines[0]));
        Edit(() => Editor.Group(SlideEditKind.Equation, () =>
        {
            Editor.Select(new TextRange(at, at.At(at.Offset + 1)));
            Editor.InsertEquation(row, display);
        }));
    }

    /// <summary>Parts of equations travel as OMML, and as text for everything else.</summary>
    private sealed class EquationClipboard(SlidesView view) : IMathClipboard
    {
        public (string? Omml, string? Text) Read() => view._services.GetClipboard() is { } d ? (d.GetData(MathEditorBox.ClipboardFormat) as string, d.GetData(DataFormats.UnicodeText) as string) : (null, null);

        public void Write(string omml, string text)
        {
            var data = new DataObject();
            data.SetData(MathEditorBox.ClipboardFormat, OmmlWriter.Write(OmmlReader.Read(omml), declareNamespaces: true));
            data.SetText(text);
            view._services.SetClipboard(data);
        }
    }
}
