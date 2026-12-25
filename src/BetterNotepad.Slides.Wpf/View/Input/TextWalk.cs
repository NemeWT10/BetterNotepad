using BetterNotepad.Office;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Input;

/// <summary>Where the arrow keys lead in a text: over whole characters (emoji, letters with marks), words, paragraphs.</summary>
internal static class TextWalk
{
    public static TextPosition Left(TextBody body, TextPosition at)
    {
        if (at.Offset > 0) return at.At(TextNavigator.Previous(body.Paragraphs[at.Paragraph].Text, at.Offset));
        return at.Paragraph > 0 ? new TextPosition(at.Text, at.Paragraph - 1, body.Paragraphs[at.Paragraph - 1].Length) : at;
    }

    public static TextPosition Right(TextBody body, TextPosition at)
    {
        var text = body.Paragraphs[at.Paragraph].Text;
        if (at.Offset < text.Length) return at.At(TextNavigator.Next(text, at.Offset));
        return at.Paragraph < body.Paragraphs.Length - 1 ? new TextPosition(at.Text, at.Paragraph + 1, 0) : at;
    }

    /// <summary>To the start of the word on the left.</summary>
    public static TextPosition WordLeft(TextBody body, TextPosition at) => at.Offset == 0 ? Left(body, at) : at.At(TextNavigator.PreviousWord(body.Paragraphs[at.Paragraph].Text, at.Offset));

    /// <summary>To the start of the next word.</summary>
    public static TextPosition WordRight(TextBody body, TextPosition at) => at.Offset == body.Paragraphs[at.Paragraph].Length ? Right(body, at) : at.At(TextNavigator.NextWord(body.Paragraphs[at.Paragraph].Text, at.Offset));

    public static TextPosition ParagraphUp(TextPosition at) => at.Offset > 0 ? at with { Offset = 0 } : at.Paragraph > 0 ? new TextPosition(at.Text, at.Paragraph - 1, 0) : at;

    public static TextPosition ParagraphDown(TextBody body, TextPosition at) => at.Paragraph < body.Paragraphs.Length - 1 ? new TextPosition(at.Text, at.Paragraph + 1, 0) : End(body, at.Text);

    public static TextPosition Start(TextRef text) => new(text, 0, 0);

    public static TextPosition End(TextBody body, TextRef text) => new(text, body.Paragraphs.Length - 1, body.Paragraphs[^1].Length);

    /// <summary>The word at a place; empty where there is none.</summary>
    public static TextRange WordAt(TextBody body, TextPosition at)
    {
        var (from, to) = TextNavigator.WordAt(body.Paragraphs[at.Paragraph].Text, at.Offset);
        return new TextRange(at.At(from), at.At(to));
    }
}
