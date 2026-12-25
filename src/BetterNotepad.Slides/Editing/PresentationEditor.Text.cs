using System.Collections.Immutable;
using System.Diagnostics.CodeAnalysis;
using BetterNotepad.Office;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Typing and deleting.
public sealed partial class PresentationEditor
{
    /// <summary>What a shape without a text body has as soon as something is typed: in the middle, as new shapes.</summary>
    private static readonly TextBody NoText = TextBody.Read(Fragment.Parse("<p:txBody><a:bodyPr rtlCol=\"0\" anchor=\"ctr\"/><a:lstStyle/><a:p><a:pPr algn=\"ctr\"/></a:p></p:txBody>"));

    /// <summary>The page of a text or shape, to be changed; a damaged one cannot be.</summary>
    private SlidePage Editable(string page)
    {
        var p = Presentation.Page(page) ?? throw new SlideEditException(SlideEditProblem.NothingSelected);
        return p.Problem is null ? p : throw new SlideEditException(SlideEditProblem.DamagedPage);
    }

    private Presentation WithText(Presentation d, TextRef text, TextBody body)
    {
        var page = d.Page(text.Page)!;
        if (page.Problem is not null) throw new SlideEditException(SlideEditProblem.DamagedPage);
        return d.With(page.WithShape(text.Shape, s => s switch
        {
            AutoShape a => a.With(body),
            TableShape t => t.With(t.Table.With(text.Row, text.Column, t.Table[text.Row, text.Column].With(body))),
            _ => s,
        }));
    }

    /// <summary>The text styles that count for a text.</summary>
    public TextStyles StylesOf(TextRef text)
    {
        var page = Presentation.Page(text.Page)!;
        var look = Resolver(page);
        return page.Find(text.Shape) switch { AutoShape a => look.StylesOf(a), TableShape t => look.LookOf(t.Table)[text.Row, text.Column].Styles, _ => look.PlainStyles };
    }

    /// <summary>How a text stands in its shape or cell.</summary>
    public BodyLook BodyOf(TextRef text)
    {
        var page = Presentation.Page(text.Page)!;
        var look = Resolver(page);
        return page.Find(text.Shape) switch { AutoShape a => look.BodyOf(a), TableShape t => look.LookOf(t.Table)[text.Row, text.Column].Body, _ => new BodyLook() };
    }

    /// <summary>Where typing goes: the selected text, else the end of the only selected shape's text.</summary>
    private bool TryTarget(out TextRange range, [NotNullWhen(true)] out TextBody? body)
    {
        body = null;
        range = default;
        if (Selection.Text is { } t) range = t;
        else if (Selection.Shapes is [var id] && Page?.Find(id) is AutoShape && TextOf(new TextRef(Selection.Page, id)) is { } own)
            range = new TextRange(new TextPosition(new TextRef(Selection.Page, id), own.Paragraphs.Length - 1, own.Paragraphs[^1].Length));
        else return false;
        body = TextOf(range.Text);
        return body is not null;
    }

    private SlideSelection At(TextPosition at) => Selection with { Page = at.Text.Page, Shapes = [at.Text.Shape], Text = new TextRange(at), Cells = null, InsertAt = null };

    /// <summary>What typed text looks like at a place: as what stands before it, but a link does not go on at its end.</summary>
    private RunProps TypingAt(TextBody body, TextPosition at)
    {
        var p = body.Paragraphs[at.Paragraph];
        var props = p.TypingProps(at.Offset);
        if (props.Values.Click is not null && (at.Offset == 0 || at.Offset == p.Length || !Equals(p.PropsAt(at.Offset).Values.Click, props.Values.Click))) props = PropsEdit.WithoutLinks(props);
        return Language is { } language && props.Values.Language is null ? PropsEdit.WithLanguage(props, language) : props;
    }

    /// <summary>Puts typed text in place of the selected text. Lines become paragraphs.</summary>
    public void TypeText(string text) => InsertText(text, SlideEditKind.Typing, "type");

    /// <summary>The same for text that was pasted or put in by a command.</summary>
    public void InsertPlainText(string text, SlideEditKind kind = SlideEditKind.Paste) => InsertText(text, kind, null);

    private void InsertText(string text, SlideEditKind kind, string? joins)
    {
        if (text.Length == 0 || !TryTarget(out var range, out var body)) return;
        var props = _pending ?? (range.IsEmpty ? TypingAt(body, range.Start) : body.Paragraphs[range.Start.Paragraph].PropsAt(range.Start.Offset));
        body = ParagraphEdit.Delete(body, range.Start, range.End);
        var arrangement = body.Paragraphs[range.Start.Paragraph].Props;
        var lines = Clean(text).Split('\r');
        (body, var end) = ParagraphEdit.Insert(body, range.Start, [.. lines.Select(l => new TextParagraph(l, l.Length == 0 ? [] : [new TextSpan(l.Length, props)], [], arrangement, props))]);
        Apply(kind, WithText(Presentation, range.Text, body), At(end), joins is null || lines.Length > 1 ? null : $"{joins} {range.Text}");
        ForgetPending();
    }

    /// <summary>Paragraphs end with "\r" here, line breaks inside one are "\n" as in <see cref="TextParagraph.Text"/>.</summary>
    private static string Clean(string text)
    {
        text = text.Replace("\r\n", "\r", StringComparison.Ordinal).Replace('\n', '\r').Replace('\u2029', '\r').Replace('\v', '\n').Replace('\u2028', '\n').Replace(TextParagraph.Object, ' ');
        return text.Any(static c => c < ' ' && c is not ('\t' or '\n' or '\r')) ? string.Concat(text.Where(static c => c >= ' ' || c is '\t' or '\n' or '\r')) : text;
    }

    private void ForgetPending()
    {
        if (_pending is null) return;
        _pending = null;
        if (_group == 0) SelectionChanged?.Invoke();
    }

    /// <summary>Enter.</summary>
    public void InsertParagraph()
    {
        if (!TryTarget(out var range, out var body)) return;
        var props = _pending ?? TypingAt(body, range.Start);
        body = ParagraphEdit.Delete(body, range.Start, range.End);
        var at = range.Start;
        var p = body.Paragraphs[at.Paragraph];
        TextParagraph first = ParagraphEdit.Slice(p, 0, at.Offset), second = ParagraphEdit.Slice(p, at.Offset, p.Length);
        if (at.Offset == 0) first = new TextParagraph("", [], [], p.Props, p.Length > 0 ? PropsEdit.WithoutLinks(p.PropsAt(0)) : p.EndProps);
        if (at.Offset == p.Length) second = new TextParagraph("", [], [], p.Props, props);
        body = body.With([.. body.Paragraphs.Take(at.Paragraph), first, second, .. body.Paragraphs.Skip(at.Paragraph + 1)]);
        Apply(SlideEditKind.Typing, WithText(Presentation, range.Text, body), At(new TextPosition(at.Text, at.Paragraph + 1, 0)));
        ForgetPending();
    }

    /// <summary>Shift + Enter.</summary>
    public void InsertLineBreak() => InsertText("\v", SlideEditKind.Typing, null);

    /// <summary>Deletes the selected text or, without any, the selected cells' text, shapes or slides.</summary>
    public void DeleteSelection(SlideEditKind kind = SlideEditKind.Delete)
    {
        if (Selection.Text is { } range)
        {
            if (!range.IsEmpty) Delete(range, kind);
        }
        else if (Selection.Cells is not null) ChangeTexts(kind, static (_, body, _) => body.IsEmpty ? body : ParagraphEdit.Delete(body, default, new TextPosition(default, body.Paragraphs.Length - 1, body.Paragraphs[^1].Length)));
        else if (!Selection.Shapes.IsEmpty) DeleteShapes(kind);
        else if (Page is Slide) DeleteSlides(kind);
    }

    public void Delete(TextRange range, SlideEditKind kind = SlideEditKind.Delete) => Delete(range.Start, range.End, kind, null);

    private void Delete(TextPosition start, TextPosition end, SlideEditKind kind, string? joins)
    {
        if (start == end || TextOf(start.Text) is not { } body) return;
        Apply(kind, WithText(Presentation, start.Text, ParagraphEdit.Delete(body, start, end)), At(start), joins);
        ForgetPending();
    }

    public void Backspace(bool word = false)
    {
        if (Selection.Text is not { IsEmpty: true } range || TextOf(range.Text) is not { } body)
        {
            DeleteSelection();
            return;
        }
        var at = range.Focus;
        var p = body.Paragraphs[at.Paragraph];
        if (at.Offset > 0)
        {
            Delete(at.At(word ? TextNavigator.PreviousWord(p.Text, at.Offset) : TextNavigator.Previous(p.Text, at.Offset)), at, SlideEditKind.Delete, $"back {range.Text}");
            return;
        }
        // at the start of a paragraph first the bullet goes, then the paragraph joins the one before
        if (StylesOf(range.Text).Of(p).Bullet is not NoBullet)
        {
            var plain = PropsEdit.Apply(p.Props, new ParagraphFormat { Bullet = new BulletFormat(Bullet.None), MarginLeft = 0, Indent = 0 }, static _ => "");
            Apply(SlideEditKind.List, WithText(Presentation, range.Text, body.With(at.Paragraph, ParagraphEdit.With(p, plain))));
        }
        else if (at.Paragraph > 0) Delete(new TextPosition(at.Text, at.Paragraph - 1, body.Paragraphs[at.Paragraph - 1].Length), at, SlideEditKind.Delete, null);
    }

    public void DeleteForward(bool word = false)
    {
        if (Selection.Text is not { IsEmpty: true } range || TextOf(range.Text) is not { } body)
        {
            DeleteSelection();
            return;
        }
        var at = range.Focus;
        var p = body.Paragraphs[at.Paragraph];
        if (at.Offset < p.Length) Delete(at, at.At(word ? TextNavigator.NextWord(p.Text, at.Offset) : TextNavigator.Next(p.Text, at.Offset)), SlideEditKind.Delete, $"forward {range.Text}");
        else if (at.Paragraph + 1 < body.Paragraphs.Length) Delete(at, new TextPosition(at.Text, at.Paragraph + 1, 0), SlideEditKind.Delete, null);
    }

    /// <summary>Replaces text by a correction that undo takes back before the typing itself.</summary>
    public void AutoCorrect(TextRange range, string with)
    {
        if (TextOf(range.Text) is not { } body || range.Start.Paragraph != range.End.Paragraph) return;
        var p = body.Paragraphs[range.Start.Paragraph];
        var props = p.PropsAt(range.Start.Offset);
        with = Clean(with).Replace('\r', ' ');
        var changed = ParagraphEdit.Insert(ParagraphEdit.Delete(p, range.Start.Offset, range.End.Offset), range.Start.Offset, with, props);
        var caret = Selection.Caret;
        if (caret is { } c && c.Text == range.Text && c.Paragraph == range.Start.Paragraph && c.Offset >= range.End.Offset) caret = c.At(c.Offset + with.Length - (range.End.Offset - range.Start.Offset));
        Apply(SlideEditKind.AutoCorrect, WithText(Presentation, range.Text, body.With(range.Start.Paragraph, changed)), caret is { } to ? At(to) : null);
        Seal();
    }

    // ───────────── fields and equations ─────────────

    private void InsertObject(TextObject o, SlideEditKind kind)
    {
        if (!TryTarget(out var range, out var body)) return;
        var props = _pending ?? TypingAt(body, range.Start);
        body = ParagraphEdit.Delete(body, range.Start, range.End);
        var at = range.Start;
        body = body.With(at.Paragraph, ParagraphEdit.Insert(body.Paragraphs[at.Paragraph], at.Offset, o, props));
        Apply(kind, WithText(Presentation, range.Text, body), At(at.At(at.Offset + 1)));
        ForgetPending();
    }

    /// <summary>A slide number or date at the caret. <paramref name="type"/>: "slidenum", "datetime1"….</summary>
    public void InsertField(string type)
    {
        var language = Selection.Text is { } t && TextOf(t.Text) is { } body ? TypingAt(body, t.Start).Values.Language ?? Language : Language;
        int? number = Page is Slide s ? Presentation.NumberOf(Presentation.IndexOf(s.Part)) : null;
        InsertObject(NewField(type, language, number), SlideEditKind.Insert);
    }

    /// <summary>An equation at the caret; without a caret in a new text box. <paramref name="omml"/>: m:oMath or m:oMathPara.</summary>
    public void InsertEquation(string omml, bool display = true) => Group(SlideEditKind.Equation, () =>
    {
        if (Selection.Text is null && Selection.Shapes.Length != 1)
        {
            var (w, h) = Presentation.SlideSize;
            AddTextBox(new ShapeBox(w / 4, h * 2 / 5, w / 2, 0));
        }
        InsertObject(new EquationObject { Xml = EquationXml.ForSlide(omml, display) }, SlideEditKind.Equation);
    });

    public void ReplaceEquation(TextPosition at, string omml)
    {
        if (TextOf(at.Text) is not { } body || body.Paragraphs[at.Paragraph] is var p && p.ObjectAt(at.Offset) is not EquationObject old) return;
        p = body.Paragraphs[at.Paragraph];
        var made = ParagraphEdit.Insert(ParagraphEdit.Slice(p, 0, at.Offset), at.Offset, new EquationObject { Xml = EquationXml.ForSlide(omml, old.Display) }, p.PropsAt(at.Offset));
        made = ParagraphEdit.Insert(made, at.Offset + 1, ParagraphEdit.Slice(p, at.Offset + 1, p.Length));
        Apply(SlideEditKind.Equation, WithText(Presentation, at.Text, body.With(at.Paragraph, ParagraphEdit.WithEnd(made, p.EndProps))), Selection);
    }
}

/// <summary>Equations as PowerPoint keeps them: the same as in Word, but their letters have DrawingML properties.</summary>
internal static class EquationXml
{
    private const string Letters = "<a:latin typeface=\"Cambria Math\" panose=\"02040503050406030204\" pitchFamily=\"18\" charset=\"0\"/>";

    /// <param name="omml">m:oMath or m:oMathPara as our equation editor writes it.</param>
    public static string ForSlide(string omml, bool display)
    {
        var f = Fragment.Parse(omml);
        var edit = new XmlEdit(f);
        foreach (var e in f.Element.Descendants())
            if (e.Name == "w:rPr") edit.Replace(e, $"<a:rPr{(e.Child("w:i") is not null && e.OnOff("w:i") == false ? "" : " i=\"1\"")}>{Letters}</a:rPr>");
            else if (e.Name == "m:r" && e.Child("w:rPr") is null && e.Child("a:rPr") is null)
            {
                var plain = e.Child("m:rPr") is { } own && (own.Child("m:nor") is not null || own.Child("m:sty")?["m:val"] is "p" or "b");
                var xml = $"<a:rPr{(plain ? "" : " i=\"1\"")}>{Letters}</a:rPr>";
                if (e.Child("m:rPr") is { } first) edit.InsertAfter(first, xml);
                else edit.Replace(e.ContentStart, e.ContentStart, xml);
            }
        var math = edit.Apply();
        var name = f.Element.Name;
        if (display && name == "m:oMath") math = "<m:oMathPara><m:oMathParaPr><m:jc m:val=\"centerGroup\"/></m:oMathParaPr>" + math + "</m:oMathPara>";
        else if (!display && name == "m:oMathPara")
        {
            var inner = Fragment.Parse(math);
            math = string.Concat(inner.Element.ChildrenNamed("m:oMath").Select(inner.Slice));
        }
        return "<a14:m>" + math + "</a14:m>";
    }
}
