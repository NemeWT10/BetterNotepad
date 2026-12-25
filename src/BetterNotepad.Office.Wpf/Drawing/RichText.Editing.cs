using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>A paragraph as it was laid out: its characters with their widths, and the looks with where each ends.</summary>
internal sealed record LaidParagraph(string Text, double[] Widths, List<(int End, TextLook Look)> Looks, string Align);

/// <summary>A line: its characters, where the next one begins, and its place. Points.</summary>
internal readonly record struct LaidLine(int Paragraph, int Start, int End, int Next, double X, double Top, double Bottom, double Baseline, string Align);

/// <summary>What an editor asks: caret, clicks, selection, lines.</summary>
internal sealed partial class RichText
{
    private readonly List<LaidParagraph> _blocks = [];
    private readonly List<LaidLine> _rows = [];

    public XElem Content => content;

    internal void Add(LaidParagraph block) => _blocks.Add(block);

    internal void Add(LaidLine row) => _rows.Add(row);

    private int RowOf(TextSpot at)
    {
        var found = 0;
        for (var i = 0; i < _rows.Count; i++)
        {
            var r = _rows[i];
            if (r.Paragraph > at.Paragraph) break;
            if (r.Paragraph < at.Paragraph || r.Start > at.Offset) continue;
            if (at.AtLineEnd && r.Start == at.Offset && i > 0 && _rows[i - 1].Paragraph == at.Paragraph && _rows[i - 1].End == at.Offset) break;
            found = i;
        }
        return found;
    }

    private double XOf(in LaidLine r, int offset)
    {
        var x = r.X;
        var w = _blocks[r.Paragraph].Widths;
        for (var i = r.Start; i < Math.Min(offset, r.End); i++) x += w[i];
        // spaces at the end of a line hang over the edge; the caret waits there
        return width > 0 && x > width && offset > r.Start ? Math.Max(width, r.X) : x;
    }

    private TextLook LookBefore(int paragraph, int offset)
    {
        var looks = _blocks[paragraph].Looks;
        foreach (var (end, look) in looks)
            if (end >= offset && end > 0) return look;
        return looks[^1].Look;
    }

    public Rect CaretAt(TextSpot at)
    {
        if (_rows.Count == 0) return new Rect(0, 0, 0, 12);
        var r = _rows[RowOf(at)];
        var look = LookBefore(r.Paragraph, at.Offset == r.Start && at.Offset < _blocks[r.Paragraph].Text.Length ? at.Offset + 1 : at.Offset);
        double up = look.Face.Ascent * look.Size, down = look.Face.Descent * look.Size;
        return new Rect(XOf(r, at.Offset), r.Baseline - up, 0, up + down);
    }

    public TextSpot HitTest(Point p)
    {
        if (_rows.Count == 0) return default;
        var r = _rows.FindIndex(x => p.Y < x.Bottom) is >= 0 and var i ? _rows[i] : _rows[^1];
        return In(r, p.X);
    }

    private TextSpot In(in LaidLine r, double x)
    {
        var b = _blocks[r.Paragraph];
        var at = r.X;
        for (var i = r.Start; i < r.End;)
        {
            var n = Math.Min(System.Globalization.StringInfo.GetNextTextElementLength(b.Text.AsSpan(i)), r.End - i);
            double w = 0;
            for (var k = i; k < i + n; k++) w += b.Widths[k];
            if (x < at + w / 2) return new TextSpot(r.Paragraph, i);
            at += w;
            i += n;
        }
        return new TextSpot(r.Paragraph, r.End, AtLineEnd: r.Next == r.End && r.End < b.Text.Length);
    }

    public bool IsOnText(Point p)
    {
        const double near = 3;
        foreach (var r in _rows)
            if (r.End > r.Start && p.Y >= r.Top - near && p.Y <= r.Bottom + near && p.X >= r.X - near && p.X <= XOf(r, r.End) + near) return true;
        return false;
    }

    public IReadOnlyList<Rect> BoxesOf(TextSpot from, TextSpot to)
    {
        var boxes = new List<Rect>();
        foreach (var r in _rows)
        {
            if (new TextSpot(r.Paragraph, r.Next) < from || new TextSpot(r.Paragraph, r.Start) > to) continue;
            var starts = new TextSpot(r.Paragraph, r.Start) >= from;
            var goesOn = to > new TextSpot(r.Paragraph, r.End);
            double x0 = XOf(r, starts ? r.Start : from.Offset), x1 = XOf(r, goesOn ? r.End : to.Offset);
            if (goesOn && r.Next >= _blocks[r.Paragraph].Text.Length && from <= new TextSpot(r.Paragraph, r.End)) x1 += 3; // the end of the paragraph is selected too
            if (x1 > x0) boxes.Add(new Rect(x0, r.Top, x1 - x0, r.Bottom - r.Top));
        }
        return boxes;
    }

    public TextSpot? MoveLine(TextSpot from, int lines, double x)
    {
        var to = RowOf(from) + lines;
        return to < 0 || to >= _rows.Count ? null : In(_rows[to], x);
    }

    public (TextSpot Start, TextSpot End) LineOf(TextSpot at)
    {
        if (_rows.Count == 0) return (at, at);
        var r = _rows[RowOf(at)];
        return (new TextSpot(r.Paragraph, r.Start), new TextSpot(r.Paragraph, r.End, AtLineEnd: r.Next == r.End && r.End < _blocks[r.Paragraph].Text.Length));
    }

    public IReadOnlyList<(TextSpot From, TextSpot To, LetterLook Look)> LooksOf(TextSpot from, TextSpot to)
    {
        var found = new List<(TextSpot, TextSpot, LetterLook)>();
        if (_blocks.Count == 0) return found;
        if (from == to)
        {
            found.Add((from, to, Of(LookBefore(Math.Min(from.Paragraph, _blocks.Count - 1), from.Offset))));
            return found;
        }
        for (var i = from.Paragraph; i <= Math.Min(to.Paragraph, _blocks.Count - 1); i++)
        {
            var b = _blocks[i];
            int a = i == from.Paragraph ? from.Offset : 0, e = i == to.Paragraph ? to.Offset : b.Text.Length, start = 0;
            if (b.Text.Length == 0) found.Add((new TextSpot(i, 0), new TextSpot(i, 0), Of(b.Looks[^1].Look)));
            foreach (var (end, look) in b.Looks)
            {
                if (Math.Min(e, end) > Math.Max(a, start)) found.Add((new TextSpot(i, Math.Max(a, start)), new TextSpot(i, Math.Min(e, end)), Of(look)));
                start = end;
            }
        }
        return found;

        static LetterLook Of(TextLook l) => new(l.Family, l.Size, l.Bold, l.Italic, l.Underline ? l.DoubleLine ? "dbl" : "sng" : "none", l.Strike, l.Color, l.Baseline);
    }

    public string AlignOf(int paragraph) => _blocks.Count == 0 ? "l" : _blocks[Math.Clamp(paragraph, 0, _blocks.Count - 1)].Align;
}
