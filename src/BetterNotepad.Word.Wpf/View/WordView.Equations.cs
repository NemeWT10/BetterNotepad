using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Word.Wpf.View;

// Equations are edited in place: a borderless editor lies exactly over the equation, the text around makes room while typing.
public sealed partial class WordView
{
    private Border? _mathFrame;
    private MathEditorBox? _math;
    private DocPosition _mathAt;
    private bool _mathNew;

    internal MathEditorBox? MathBox => _math;

    /// <summary>Puts an equation at the caret; empty = one to be written, with the editor open.</summary>
    public void InsertEquation(string? omml = null)
    {
        if (!Writable()) return;
        CloseMath(true);
        var empty = omml is null;
        var p = Document.ParagraphAt(Editor.Selection.Start);
        // alone in its paragraph it is a displayed one
        var display = Editor.Selection.IsEmpty && p.Text.Trim().Length == 0;
        DocPosition at = default;
        Edit(() => at = Editor.InsertEquation(omml ?? "<m:oMath/>", display));
        if (!empty) return;
        _mathNew = true;
        EditEquation(at);
    }

    /// <summary>Opens the editor over an equation.</summary>
    internal void EditEquation(DocPosition at, Point? click = null)
    {
        if (!Writable()) return;
        CloseMath(true);
        _host.WaitForPages();
        if (PlaceOf(at) is not { Object: MathObject m } o || o.Page >= _surface.Stack.Count) return;
        var factory = _services.Math as MathFactory ?? new MathFactory();
        _mathAt = at;
        // the editor shows the equation, so the frame of the selection goes
        Select(new DocRange(at));
        var piece = Layout?.Find(at, false, _page)?.Line.Objects().Where(x => x.Offset == at.Offset).Select(x => x.Piece).FirstOrDefault() as MathPiece;
        _math = new MathEditorBox { Zoom = _surface.Zoom, Clipboard = new MathClipboard(this) };
        _math.Load(m.Xml, factory, piece?.FontSize ?? 11, _surface.Paper.IsDark ? Color.FromRgb(0xE4, 0xE6, 0xEC) : Colors.Black, ColumnAt(o).Width);
        _mathFrame = new Border { Child = _math, Padding = new Thickness(3), CornerRadius = new CornerRadius(4), BorderThickness = new Thickness(1), Background = _surface.Paper.Paper };
        _mathFrame.BorderBrush = _math.Accent = PageSkin.Accent;
        _mathFrame.MouseDown += static (_, e) => e.Handled = true;
        _math.Changed += (_, _) => PreviewMath();
        _math.CaretMoved += (_, _) => RaiseState();
        _math.Committed += (_, _) => CloseMath(true, focus: true);
        _math.Cancelled += (_, _) => CloseMath(true, focus: true);
        _math.Emptied += (_, _) => CloseMath(true, focus: true);
        _math.Exited += (_, side) => CloseMath(true, focus: true, before: side is MathExit.Left or MathExit.Up);
        _math.LostKeyboardFocus += (_, e) =>
        {
            // ribbon buttons and their popups work on the open equation
            if (_math is not null && e.NewFocus is DependencyObject d && IsAncestorOf(d as Visual ?? this) && ReferenceEquals(d, _surface)) CloseMath(true);
        };
        _overlay.Children.Add(_mathFrame);
        PlaceMath();
        if (click is { } c) _math.PlaceCaret(c);
        else _math.Enter(_mathNew ? MathExit.Left : MathExit.Right);
        _math.Focus();
        RaiseState();
    }

    private void PreviewMath()
    {
        if (_math is null) return;
        var omml = _math.Omml;
        var scratch = new DocumentEditor(Document, Editor.Package);
        scratch.ReplaceEquation(_mathAt, omml);
        _preview = (scratch.Document, _mathAt);
        ShowDocument(scratch.Document);
        PlaceMath();
        RaiseState();
    }

    private void PlaceMath()
    {
        if (_mathFrame is null || Layout is not { } l || ObjectPlace.Find(l, _mathAt, _page) is not { } o || o.Page >= _surface.Stack.Count) return;
        var r = _surface.ToSurface(o.Page, o.Bounds);
        _math!.Zoom = _surface.Zoom;
        Canvas.SetLeft(_mathFrame, r.X - 4);
        Canvas.SetTop(_mathFrame, r.Y - 4);
    }

    /// <summary>Takes the edited equation into the document as one step; one left empty goes away.</summary>
    private void CloseMath(bool keep, bool focus = false, bool before = false)
    {
        if (_math is not { } box) return;
        var at = _mathAt;
        var omml = box.Omml;
        var changed = box.Editor.CanUndo;
        var empty = box.Editor.Equation.Lines.All(static x => x.Items.Length == 0);
        _overlay.Children.Remove(_mathFrame);
        _math = null;
        _mathFrame = null;
        var isNew = _mathNew;
        _mathNew = false;
        _preview = null;
        if (empty)
        {
            if (isNew) Editor.Undo();
            else Editor.Delete(new DocRange(at, at.At(at.Offset + 1)), EditKind.Equation);
        }
        else
        {
            if (keep && changed)
            {
                if (isNew) Editor.Amend(() => Editor.ReplaceEquation(at, omml));
                else Editor.ReplaceEquation(at, omml);
            }
            else ShowDocument(Document);
            Select(new DocRange(before ? at : at.At(at.Offset + 1)));
        }
        if (focus) FocusDocument();
        RaiseState();
    }

    /// <summary>Runs something on the open equation, or on a new one.</summary>
    private void WithMath(Action<MathEditor> run)
    {
        if (_math is null)
        {
            if (SelectedObject is { Object: MathObject } o) EditEquation(o.At);
            else InsertEquation();
        }
        if (_math is not { } m) return;
        run(m.Editor);
        m.Focus();
    }

    private void InsertMathPiece(string piece)
    {
        if (!MathPieces.TryGetValue(piece, out var omml)) return;
        WithMath(e =>
        {
            var row = OmmlReader.Read("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">" + omml + "</m:oMath>").Lines[0];
            e.Insert(row);
        });
    }

    private static readonly Dictionary<string, string> MathPieces = MakePieces();

    private static Dictionary<string, string> MakePieces()
    {
        const string e = "<m:e/>";
        string Frac(string? type) => "<m:f>" + (type is null ? "" : "<m:fPr><m:type m:val=\"" + type + "\"/></m:fPr>") + "<m:num/><m:den/></m:f>";
        string T(string s) => "<m:r><m:t>" + s + "</m:t></m:r>";
        string Nary(string c, bool limits, string place = "undOvr") => "<m:nary><m:naryPr><m:chr m:val=\"" + c + "\"/><m:limLoc m:val=\"" + place + "\"/>" + (limits ? "" : "<m:subHide m:val=\"1\"/><m:supHide m:val=\"1\"/>") + "</m:naryPr><m:sub/><m:sup/>" + e + "</m:nary>";
        string Bracket(string open, string close, string inner = e) => "<m:d><m:dPr><m:begChr m:val=\"" + open + "\"/><m:endChr m:val=\"" + close + "\"/></m:dPr>" + inner + "</m:d>";
        string Function(string name) => "<m:func><m:fName><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>" + name + "</m:t></m:r></m:fName>" + e + "</m:func>";
        string Accent(string c) => "<m:acc><m:accPr><m:chr m:val=\"" + c + "\"/></m:accPr>" + e + "</m:acc>";
        string Limit(string name) => "<m:func><m:fName><m:limLow><m:e><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>" + name + "</m:t></m:r></m:e><m:lim/></m:limLow></m:fName>" + e + "</m:func>";
        string Matrix(int rows, int columns) => "<m:m>" + string.Concat(Enumerable.Repeat("<m:mr>" + string.Concat(Enumerable.Repeat(e, columns)) + "</m:mr>", rows)) + "</m:m>";
        return new Dictionary<string, string>
        {
            ["fraction.bar"] = Frac(null), ["fraction.skewed"] = Frac("skw"), ["fraction.linear"] = Frac("lin"), ["fraction.small"] = "<m:box>" + "<m:e><m:argPr><m:argSz m:val=\"-1\"/></m:argPr>" + Frac(null) + "</m:e></m:box>",
            ["script.sup"] = "<m:sSup>" + e + "<m:sup/></m:sSup>", ["script.sub"] = "<m:sSub>" + e + "<m:sub/></m:sSub>", ["script.subsup"] = "<m:sSubSup>" + e + "<m:sub/><m:sup/></m:sSubSup>", ["script.presub"] = "<m:sPre><m:sub/><m:sup/>" + e + "</m:sPre>",
            ["radical.square"] = "<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/>" + e + "</m:rad>", ["radical.cube"] = "<m:rad><m:deg>" + T("3") + "</m:deg>" + e + "</m:rad>", ["radical.nth"] = "<m:rad><m:deg/>" + e + "</m:rad>",
            ["integral.single"] = Nary("∫", false, "subSup"), ["integral.limits"] = Nary("∫", true, "subSup"), ["integral.double"] = Nary("∬", false, "subSup"), ["integral.contour"] = Nary("∮", false, "subSup"),
            ["operator.sum"] = Nary("∑", true), ["operator.product"] = Nary("∏", true), ["operator.union"] = Nary("⋃", true), ["operator.intersection"] = Nary("⋂", true),
            ["bracket.round"] = Bracket("(", ")"), ["bracket.square"] = Bracket("[", "]"), ["bracket.curly"] = Bracket("{", "}"), ["bracket.abs"] = Bracket("|", "|"), ["bracket.norm"] = Bracket("‖", "‖"),
            ["bracket.cases"] = Bracket("{", "", "<m:e><m:eqArr>" + e + e + "</m:eqArr></m:e>"),
            ["function.sin"] = Function("sin"), ["function.cos"] = Function("cos"), ["function.tan"] = Function("tan"), ["function.ln"] = Function("ln"), ["function.exp"] = Function("exp"),
            ["function.log"] = "<m:func><m:fName><m:sSub><m:e><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>log</m:t></m:r></m:e><m:sub/></m:sSub></m:fName>" + e + "</m:func>",
            ["accent.hat"] = Accent("\u0302"), ["accent.bar"] = Accent("\u0305"), ["accent.vector"] = Accent("\u20D7"), ["accent.dot"] = Accent("\u0307"), ["accent.ddot"] = Accent("\u0308"), ["accent.tilde"] = Accent("\u0303"),
            ["limit.lim"] = Limit("lim"), ["limit.max"] = Limit("max"), ["limit.min"] = Limit("min"),
            ["matrix.2x2"] = Matrix(2, 2), ["matrix.3x3"] = Matrix(3, 3), ["matrix.1x3"] = Matrix(1, 3), ["matrix.3x1"] = Matrix(3, 1), ["matrix.round2x2"] = Bracket("(", ")", "<m:e>" + Matrix(2, 2) + "</m:e>"), ["matrix.square2x2"] = Bracket("[", "]", "<m:e>" + Matrix(2, 2) + "</m:e>"),
        };
    }

    /// <summary>Ready-made equations of the Insert tab (linear format, which the parser builds up).</summary>
    private static readonly (string Pl, string En, string Linear)[] ReadyEquations =
    [
        ("Pole koła", "Area of a circle", "A=πr^2"), ("Twierdzenie Pitagorasa", "Pythagorean theorem", "a^2+b^2=c^2"), ("Równanie kwadratowe", "Quadratic formula", "x=(-b±√(b^2-4ac))/2a"),
        ("Dwumian Newtona", "Binomial theorem", "(x+a)^n=∑_(k=0)^n▒(n¦k)x^k a^(n-k)"), ("Szereg Taylora", "Taylor expansion", "e^x=1+x/1!+x^2/2!+x^3/3!+⋯"), ("Szereg Fouriera", "Fourier series", "f(x)=a_0+∑_(n=1)^∞▒(a_n cos⁡(nπx/L)+b_n sin⁡(nπx/L))"),
        ("Tożsamość trygonometryczna", "Trig identity", "sin^2⁡α+cos^2⁡α=1"), ("Średnia", "Mean", "x̅=1/n ∑_(i=1)^n▒x_i"),
    ];

    private void InsertReadyEquation(int index)
    {
        if (index < 0 || index >= ReadyEquations.Length) return;
        InsertEquation(OmmlWriter.Write(LinearParser.Parse(ReadyEquations[index].Linear)));
    }
}
