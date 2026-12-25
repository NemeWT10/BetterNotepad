using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>Reads the paragraphs of a cell: plain text, or pieces with their own letters; links are noted.</summary>
internal sealed class OdsText
{
    private readonly StringBuilder _text = new();
    private readonly List<(int Start, string? Style)> _runs = [];
    private readonly Stack<string?> _spans = new();
    private bool _blank;

    public int Paragraphs { get; private set; }

    /// <summary>The first address in the cell.</summary>
    public string? Link { get; private set; }

    /// <summary>Whether a piece of the text has letters of its own.</summary>
    public bool IsRich { get; private set; }

    public string Text => _text.ToString();

    public void Clear()
    {
        _text.Clear();
        _runs.Clear();
        _spans.Clear();
        (Paragraphs, Link, IsRich) = (0, null, false);
    }

    /// <summary>Takes one text:p (or text:h) from its start tag to its end tag.</summary>
    public void Add(ref OdsTags tags, ReadOnlySpan<byte> data)
    {
        if (Paragraphs++ > 0) _text.Append('\n');
        _blank = true;
        if (tags.IsEmpty) return;
        Mark(null);
        Inside(ref tags, data, 0);
    }

    /// <summary>A paragraph that turned out not to be the only one.</summary>
    public void AddPlain(ReadOnlySpan<byte> letters)
    {
        if (Paragraphs++ > 0) _text.Append('\n');
        Mark(null);
        _text.Append(Encoding.UTF8.GetString(letters));
    }

    private void Mark(string? style)
    {
        if (_runs.Count > 0 && _runs[^1].Start == _text.Length) _runs[^1] = (_text.Length, style);
        else if (_runs.Count == 0 || _runs[^1].Style != style) _runs.Add((_text.Length, style));
        if (style is not null) IsRich = true;
    }

    private void Inside(ref OdsTags tags, ReadOnlySpan<byte> data, int depth)
    {
        if (depth > 100) throw new InvalidDataException("The document is damaged: spans inside of spans.");
        while (tags.Next())
        {
            Letters(data[tags.TextStart..tags.Start]);
            if (tags.IsEnd) return;
            var name = tags.Name;
            if (name.SequenceEqual("text:s"u8))
            {
                var count = 1;
                while (tags.NextAttribute(out var n, out var v))
                    if (n.SequenceEqual("text:c"u8)) count = Math.Clamp(OdsTags.Int(v, 1), 0, 32767);
                _text.Append(' ', count);
                _blank = false;
                if (!tags.IsEmpty) tags.SkipElement();
            }
            else if (name.SequenceEqual("text:tab"u8) || name.SequenceEqual("text:line-break"u8))
            {
                _text.Append(name[5] == 't' ? '\t' : '\n');
                _blank = name[5] != 't';
                if (!tags.IsEmpty) tags.SkipElement();
            }
            else if (name.SequenceEqual("office:annotation"u8) || name.StartsWith("draw:"u8) || name.SequenceEqual("text:note"u8) || name.SequenceEqual("text:ruby-text"u8) || name.SequenceEqual("office:event-listeners"u8))
            {
                if (!tags.IsEmpty) tags.SkipElement();
            }
            else
            {
                string? style = null;
                var link = name.SequenceEqual("text:a"u8);
                while (tags.NextAttribute(out var n, out var v))
                {
                    if (link && n.SequenceEqual("xlink:href"u8)) Link ??= OdsTags.Decode(v);
                    else if (!link && n.SequenceEqual("text:style-name"u8) && name.SequenceEqual("text:span"u8)) style = Encoding.UTF8.GetString(v);
                }
                if (tags.IsEmpty) continue;
                if (style is null)
                {
                    Inside(ref tags, data, depth + 1);
                    continue;
                }
                _spans.Push(style);
                Mark(style);
                Inside(ref tags, data, depth + 1);
                _spans.Pop();
                Mark(_spans.TryPeek(out var outer) ? outer : null);
            }
        }
    }

    private void Letters(ReadOnlySpan<byte> piece)
    {
        if (piece.IsEmpty) return;
        foreach (var c in OdsTags.Decode(piece))
        {
            var blank = c is ' ' or '\t' or '\n' or '\r';
            if (blank && _blank) continue;
            _text.Append(blank ? ' ' : c);
            _blank = blank;
        }
    }

    /// <summary>The pieces as runs of a shared string.</summary>
    /// <param name="font">The letters of a text style in this cell.</param>
    public string ToRuns(Func<string?, string> font)
    {
        var sb = new StringBuilder();
        var text = _text.ToString();
        for (var i = 0; i < _runs.Count; i++)
        {
            var end = i + 1 < _runs.Count ? _runs[i + 1].Start : text.Length;
            if (end <= _runs[i].Start) continue;
            sb.Append("<r><rPr>").Append(font(_runs[i].Style)).Append("</rPr><t xml:space=\"preserve\">").Append(Utf8Xml.CellText(text[_runs[i].Start..end])).Append("</t></r>");
        }
        return sb.ToString();
    }
}
