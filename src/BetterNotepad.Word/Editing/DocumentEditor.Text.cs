using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Typing, Enter, Backspace, Delete, breaks inside the text.
public sealed partial class DocumentEditor
{
    /// <summary>Text as typed or as plain text from outside: only characters a paragraph can hold; line ends become "\n".</summary>
    internal static string Clean(string text)
    {
        var ok = true;
        foreach (var c in text)
            if (c < ' ' && c != '\t' || c is '\uFFFC' or '\uFFFE' or '\uFFFF' or '\u007F' || char.IsSurrogate(c))
            {
                ok = false;
                break;
            }
        if (ok) return text;
        var sb = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c == '\r')
            {
                if (i + 1 < text.Length && text[i + 1] == '\n') i++;
                sb.Append('\n');
            }
            else if (c is '\n' or '\t') sb.Append(c);
            else if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) sb.Append(c).Append(text[++i]);
            else if (c >= ' ' && !char.IsSurrogate(c) && c is not ('\uFFFC' or '\uFFFE' or '\uFFFF' or '\u007F')) sb.Append(c);
        }
        return sb.ToString();
    }

    /// <summary>The formatting text typed at a place gets: that of the character before it.</summary>
    public RunProps TypingFormat(DocPosition at) => _pending is { } p && at == Caret ? p : TypingFormat(Document, Document.ParagraphAt(at), at.Offset);

    private static RunProps TypingFormat(WordDocument d, Paragraph p, int offset)
    {
        if (p.Text.Length == 0) return p.MarkProps;
        // behind a note's number the text goes on like in front of it
        var from = offset;
        while (from > 0 && p.Text[from - 1] == Paragraph.Object && p.ObjectAtOffset(from - 1) is NoteReference or NoteNumber) from--;
        var props = from == 0 && offset > 0 && offset < p.Text.Length ? p.PropsAt(offset) : p.PropsAt(Math.Max(0, from - 1));
        if (from == 0 && offset > 0 && offset == p.Text.Length) props = p.MarkProps with { VertAlign = null, Style = null };
        if (props.NoProof == true && from > 0 && p.Text[from - 1] == Paragraph.Object) props = props with { NoProof = null };
        if (props.Style is null) return props;
        // text behind a link is not a link
        var slot = ParaEdit.SlotAt(p, offset);
        if (LinkAround(p, slot) || d.Styles.Get(props.Style) is not { } style || !style.Name.Equals("Hyperlink", StringComparison.OrdinalIgnoreCase)) return props;
        return offset < p.Text.Length && p.PropsAt(offset) is var next && next.Style != props.Style ? next : props with { Style = null, Color = null, Underline = null };
    }

    /// <summary>Is the slot among the marks inside of a link?</summary>
    private static bool LinkAround(Paragraph p, int slot)
    {
        var depth = 0;
        for (var i = 0; i < slot; i++)
            if (p.Marks[i].Mark.Kind == MarkKind.LinkStart || IsLinkField(p.Marks[i].Mark)) depth++;
            else if (p.Marks[i].Mark.Kind == MarkKind.LinkEnd || (p.Marks[i].Mark.Kind == MarkKind.FieldEnd && p.Marks.Take(i).Any(m => m.Mark.Id == p.Marks[i].Mark.Id
                && IsLinkField(m.Mark)))) depth--;
        return depth > 0;
    }

    private static bool IsLinkField(InlineMark m) => m is { Kind: MarkKind.FieldStart, FieldType: "HYPERLINK" };

    // ───────────── typing ─────────────

    /// <summary>Types text over the selection. Line ends make paragraphs.</summary>
    public void TypeText(string text)
    {
        text = Clean(text);
        if (text.Length == 0) return;
        if (text.Contains('\n'))
        {
            InsertPlainText(text, EditKind.Typing);
            return;
        }
        var (d, at) = (Document, Selection.Start);
        RunProps props;
        if (Selection.IsEmpty)
        {
            var p = d.ParagraphAt(at);
            props = _pending ?? TypingFormat(d, p, at.Offset);
            _pending = null;
            Apply(EditKind.Typing, d.WithBlock(at.Story, at.Path, ParaEdit.Insert(p, at.Offset, text, props)), at.At(at.Offset + text.Length), JoinsTyping(text, p, at.Offset) ? "type" : null);
            return;
        }
        props = _pending ?? FirstFormat(Selection);
        _pending = null;
        (d, at) = RangeDelete.Run(d, Selection);
        var q = d.ParagraphAt(at);
        Apply(EditKind.Typing, d.WithBlock(at.Story, at.Path, ParaEdit.Insert(q, at.Offset, text, props)), at.At(at.Offset + text.Length), "type");
    }

    /// <summary>Long typing is undone in pieces that begin with a word.</summary>
    private bool JoinsTyping(string text, Paragraph p, int offset)
    {
        if (_undo.Count == 0 || _undo[^1].Count < TypingRun / 2) return true;
        var wordStart = !char.IsWhiteSpace(text[0]) && (offset == 0 || char.IsWhiteSpace(p.Text[offset - 1]));
        if (wordStart) Seal();
        else if (_undo[^1].Count >= TypingRun - 1) _undo[^1].Count--; // in the middle of a word the step may still grow
        return true;
    }

    /// <summary>What replaces a selection is formatted like its first character.</summary>
    private RunProps FirstFormat(DocRange r)
    {
        foreach (var part in Document.PartsOf(r))
            if (part.To > part.From && part.Paragraph.Text[part.From] != Paragraph.Object) return part.Paragraph.PropsAt(part.From);
        return TypingFormat(Document, Document.ParagraphAt(r.Start), r.Start.Offset);
    }

    /// <summary>Plain text from outside: each line a paragraph, formatted like the place it goes to.</summary>
    public void InsertPlainText(string text, EditKind kind = EditKind.Paste)
    {
        text = Clean(text);
        if (text.Length == 0) return;
        var props = Selection.IsEmpty ? _pending ?? TypingFormat(Document, Document.ParagraphAt(Caret), Caret.Offset) : FirstFormat(Selection);
        _pending = null;
        var (d, at) = RangeDelete.Run(Document, Selection);
        var lines = text.Split('\n');
        var p = d.ParagraphAt(at);
        if (lines.Length == 1)
        {
            Apply(kind, d.WithBlock(at.Story, at.Path, ParaEdit.Insert(p, at.Offset, text, props)), at.At(at.Offset + text.Length));
            return;
        }
        var (first, second) = ParaEdit.Split(p, at.Offset);
        var blocks = new Block[lines.Length];
        blocks[0] = ParaEdit.Insert(first, first.Text.Length, lines[0], props, first.Marks.Length).WithSection(null);
        for (var i = 1; i < lines.Length - 1; i++)
            blocks[i] = new Paragraph { Text = lines[i], Runs = lines[i].Length == 0 ? [] : [new RunSpan(lines[i].Length, props)], Props = p.Props with { PageBreakBefore = null }, MarkProps = props };
        blocks[^1] = ParaEdit.Insert(second.Fresh().WithSection(p.Section), 0, lines[^1], props, 0).With(props: p.Props with { PageBreakBefore = null });
        Apply(kind, d.Splice(at.Story, at.Path.Container, at.Path.Last, 1, blocks), new DocPosition(at.Story, at.Path.WithLast(at.Path.Last + lines.Length - 1), lines[^1].Length));
    }

    /// <summary>A line break inside the paragraph (Shift+Enter).</summary>
    public void InsertLineBreak() => InsertCharacter(Paragraph.LineBreak, EditKind.Typing);

    /// <summary>A no-break space, a hyphen that does not break or only shows at a line end, an em dash… (one character).</summary>
    public void InsertSymbol(char c, string? font = null)
    {
        var props = Selection.IsEmpty ? TypingFormat(Caret) : FirstFormat(Selection);
        InsertCharacter(c, EditKind.Insert, font is null ? props : props with { Fonts = WFonts.All(font) });
    }

    private void InsertCharacter(char c, EditKind kind, RunProps? props = null)
    {
        props ??= Selection.IsEmpty ? TypingFormat(Caret) : FirstFormat(Selection);
        _pending = null;
        var (d, at) = RangeDelete.Run(Document, Selection);
        Apply(kind, d.WithBlock(at.Story, at.Path, ParaEdit.Insert(d.ParagraphAt(at), at.Offset, c.ToString(), props)), at.At(at.Offset + 1));
    }

    // ───────────── Enter ─────────────

    /// <summary>
    /// Enter: a new paragraph. Behind a heading its following style comes next, a list goes on, in an empty list item the list moves up
    /// a level and finally ends.
    /// </summary>
    public void InsertParagraph()
    {
        var pending = Selection.IsEmpty ? _pending : null;
        var (d, at) = RangeDelete.Run(Document, Selection);
        var p = d.ParagraphAt(at);
        if (p.Text.Length == 0 && Selection.IsEmpty && d.Styles.Resolve(p.Props).NumId > 0)
        {
            var f = d.Styles.Resolve(p.Props);
            var props = f.NumLevel > 0 ? p.Props with { NumId = f.NumId, NumLevel = f.NumLevel - 1, Extra = WithoutRaw(p.Props.Extra, "w:numPr") } : WithoutList(d, p.Props, keepIndent: false);
            Apply(EditKind.List, d.WithBlock(at.Story, at.Path, p.With(props: props)), at);
            return;
        }
        var typing = pending ?? TypingFormat(d, p, at.Offset);
        _pending = null;
        var (first, second) = SplitAt(d, p, at.Offset, typing);
        var after = d.Splice(at.Story, at.Path.Container, at.Path.Last, 1, [first, second]);
        Apply(EditKind.Typing, after, new DocPosition(at.Story, at.Path.WithLast(at.Path.Last + 1), 0));
    }

    /// <summary>Both halves of a paragraph with the properties Enter gives them.</summary>
    private static (Paragraph First, Paragraph Second) SplitAt(WordDocument d, Paragraph p, int offset, RunProps typing)
    {
        var (first, second) = ParaEdit.Split(p, offset);
        var style = d.Styles.Get(d.Styles.Resolve(p.Props).StyleId);
        var next = style?.Next is { } n && n != style.Id && d.Styles.Get(n) is { Kind: StyleKind.Paragraph } s ? s.Id == d.Styles.DefaultParagraphStyle ? "" : s.Id : null;
        var firstProps = p.Props;
        var secondProps = p.Props with { PageBreakBefore = null };
        var mark = typing.Style is not null && d.Styles.Get(typing.Style)?.Name is "Hyperlink" ? typing with { Style = null } : typing;
        if (next is not null && offset == p.Text.Length && p.Text.Length > 0)
        {
            secondProps = new ParaProps { Style = next.Length == 0 ? null : next };
            mark = RunProps.Empty;
        }
        else if (next is not null && offset == 0 && p.Text.Length > 0)
        {
            // an empty line above a heading is not a heading
            firstProps = new ParaProps { Style = next.Length == 0 ? null : next, PageBreakBefore = p.Props.PageBreakBefore };
            return (first.WithSection(null).With(props: firstProps, markProps: RunProps.Empty).Fresh(), second.With(props: secondProps));
        }
        first = first.WithSection(null).With(markProps: offset == 0 ? p.MarkProps : mark);
        second = second.Fresh().WithSection(p.Section).With(props: secondProps, markProps: second.Text.Length == 0 ? mark : p.MarkProps);
        return (first.Props == firstProps ? first : first.With(props: firstProps), second);
    }

    // ───────────── deleting ─────────────

    /// <summary>Deletes the selection (Delete or Backspace with something selected, Cut).</summary>
    public void DeleteSelection(EditKind kind = EditKind.Delete)
    {
        if (Selection.IsEmpty) return;
        var (d, at) = RangeDelete.Run(Document, Selection);
        Apply(kind, d, at);
    }

    public void Delete(DocRange range, EditKind kind = EditKind.Delete)
    {
        var (d, at) = RangeDelete.Run(Document, Real(range));
        Apply(kind, d, at);
    }

    /// <summary>
    /// Backspace: the character before the caret; at the start of a list item the number goes first, then an indent; then the paragraph
    /// joins the one before.
    /// </summary>
    public void Backspace(bool word = false)
    {
        if (!Selection.IsEmpty)
        {
            DeleteSelection();
            return;
        }
        var at = Caret;
        var p = Document.ParagraphAt(at);
        if (at.Offset > 0)
        {
            var from = word ? TextNavigator.PreviousWord(p.Text, at.Offset) : TextNavigator.Previous(p.Text, at.Offset);
            var (d, caret) = RangeDelete.Run(Document, new DocRange(at.At(from), at));
            Apply(EditKind.Delete, d, caret, word ? null : "back");
            return;
        }
        var f = Document.Styles.Resolve(p.Props);
        if (f.NumId > 0)
        {
            Apply(EditKind.List, Document.WithBlock(at.Story, at.Path, p.With(props: WithoutList(Document, p.Props, keepIndent: true))), at);
            return;
        }
        if ((p.Props.IndentFirst is not null and not 0) || (p.Props.IndentStart is not null and not 0))
        {
            var props = p.Props.IndentFirst is not null and not 0 ? p.Props with { IndentFirst = null, IndentFirstChars = null } : p.Props with { IndentStart = null, IndentStartChars = null };
            // where the style itself indents, only an explicit zero helps
            var r = Document.Styles.Resolve(props);
            if (p.Props.IndentFirst is not null and not 0 && r.IndentFirst != 0) props = props with { IndentFirst = 0 };
            else if (p.Props.IndentFirst is null or 0 && r.IndentStart != 0) props = props with { IndentStart = 0 };
            Apply(EditKind.ParagraphFormat, Document.WithBlock(at.Story, at.Path, p.With(props: props)), at);
            return;
        }
        if ((f.IndentStart > 0 || f.IndentFirst != 0) && Document.Styles.Get(p.Props.Style)?.Name.Equals("List Paragraph", StringComparison.OrdinalIgnoreCase) == true)
        {
            // what is left of a list item after its number went
            Apply(EditKind.ParagraphFormat, Document.WithBlock(at.Story, at.Path, p.With(props: p.Props with { Style = null, IndentStart = null, IndentFirst = null })), at);
            return;
        }
        if (Before(at) is not { } prev) return;
        Join(prev, at, prev);
    }

    /// <summary>Delete: the character behind the caret; at the end of a paragraph the next one is joined.</summary>
    public void DeleteForward(bool word = false)
    {
        if (!Selection.IsEmpty)
        {
            DeleteSelection();
            return;
        }
        var at = Caret;
        var p = Document.ParagraphAt(at);
        if (at.Offset < p.Text.Length)
        {
            var to = word ? TextNavigator.NextWord(p.Text, at.Offset) : TextNavigator.Next(p.Text, at.Offset);
            var (d, caret) = RangeDelete.Run(Document, new DocRange(at, at.At(to)));
            Apply(EditKind.Delete, d, caret, word ? null : "delete");
            return;
        }
        if (After(at) is not { } next) return;
        Join(at, next, at);
    }

    /// <summary>The end of the paragraph before in the same container; an empty paragraph behind a table is not joined into it.</summary>
    private DocPosition? Before(DocPosition at)
    {
        var blocks = Document.ContainerArray(at.Story, at.Path.Container);
        for (var i = at.Path.Last - 1; i >= 0; i--)
        {
            if (blocks[i] is Paragraph p) return new DocPosition(at.Story, at.Path.WithLast(i), p.Text.Length);
            if (blocks[i] is Table) return null;
        }
        return null;
    }

    private DocPosition? After(DocPosition at)
    {
        var blocks = Document.ContainerArray(at.Story, at.Path.Container);
        for (var i = at.Path.Last + 1; i < blocks.Length; i++)
        {
            if (blocks[i] is Paragraph) return new DocPosition(at.Story, at.Path.WithLast(i), 0);
            if (blocks[i] is Table) return null;
        }
        return null;
    }

    private void Join(DocPosition end, DocPosition start, DocPosition caret)
    {
        var (d, at) = RangeDelete.Run(Document, new DocRange(end, start));
        Apply(EditKind.Delete, d, d.IsValid(caret) ? at : d.Nearest(at));
    }

    // ───────────── breaks ─────────────

    /// <summary>A page break at the caret (Ctrl+Enter): a paragraph of its own holds it, the text goes on behind.</summary>
    public void InsertPageBreak() => InsertBreak(Paragraph.PageBreak);

    public void InsertColumnBreak() => InsertBreak(Paragraph.ColumnBreak);

    private void InsertBreak(char c) => Group(EditKind.Break, () =>
    {
        if (Caret.Story.Kind == StoryKind.TextBox) return; // a box is on one page
        if (!Selection.IsEmpty) DeleteSelection();
        InsertCharacter(c, EditKind.Break);
        InsertParagraph();
    });

    /// <summary>The raw children without one of them.</summary>
    internal static string? WithoutRaw(string? extra, string name)
    {
        if (extra is null || !extra.Contains(name[(name.IndexOf(':') + 1)..], StringComparison.Ordinal)) return extra;
        var rest = string.Concat(Fragment.Split(extra).Where(e => e.Name != name).Select(e => e.Raw));
        return rest.Length == 0 ? null : rest;
    }
}
