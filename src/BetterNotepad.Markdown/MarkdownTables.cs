using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using WTable = System.Windows.Documents.Table;

namespace BetterNotepad.Markdown;

/// <summary>
/// Column widths of one rendered table, worked out here from the measured text and the room there is.
/// Left to itself a flow table gives the first columns all they ask for and squeezes the last ones to a letter or out of the page.
/// Every column always gets a share: first the texts wrap at spaces, then the table uses the free page margins,
/// then its text gets a little smaller, and only then words are broken.
/// </summary>
internal sealed class TableFit
{
    private readonly WTable _table;
    private readonly double _inset;
    private readonly double _fontSize;
    private readonly double _lineHeight;
    private readonly double _outer;
    private readonly double[] _word;
    private readonly double[] _line;
    private readonly ColumnInfo[] _columns;
    private readonly List<(TextElement Element, double Size)> _sized;
    private int _step;

    /// <summary>How far the table reaches into the page margin on each side.</summary>
    public double Over { get; private set; }

    /// <param name="inset">Width taken by the lists and quotes around the table.</param>
    /// <param name="word">Per column: the widest text that should not be broken, without padding.</param>
    /// <param name="line">Per column: the widest text on one line, without padding.</param>
    /// <param name="columns">Per column: the width its pictures may take.</param>
    /// <param name="sized">Texts with a font size of their own (code), which have to follow the scale.</param>
    public TableFit(WTable table, double inset, double[] word, double[] line, ColumnInfo[] columns, List<(TextElement, double)> sized)
    {
        _table = table;
        _inset = inset;
        _word = word;
        _line = line;
        _columns = columns;
        _sized = sized;
        _fontSize = table.FontSize;
        _lineHeight = table.LineHeight;
        _outer = table.BorderThickness.Left + table.BorderThickness.Right;
    }

    /// <param name="contentWidth">Width of the readable column.</param>
    /// <param name="overhang">Free page margin on each side that a wide table may use.</param>
    public void Fit(double contentWidth, double overhang)
    {
        var room = Math.Max(40, contentWidth - _inset - _outer);
        var wide = _inset > 0 ? room : room + 2 * overhang;
        var (widths, step) = TableWidths.Of(_word, _line, room, wide);
        if (step != _step) Restyle(step);

        var side = TableWidths.Steps[step].Side;
        for (var i = 0; i < widths.Length; i++)
        {
            var column = _table.Columns[i];
            if (Math.Abs(column.Width.Value - widths[i]) > 0.01 || !column.Width.IsAbsolute) column.Width = new GridLength(widths[i]);
            _columns[i].ContentWidth = Math.Max(8, widths[i] - 2 * side - 1);
        }

        Over = Math.Max(0, Math.Round((widths.Sum() - room) / 2, 2));
    }

    private void Restyle(int step)
    {
        _step = step;
        var scale = TableWidths.Steps[step].Scale;
        _table.FontSize = Math.Round(_fontSize * scale, 1);
        _table.LineHeight = Math.Round(_lineHeight * scale);
        foreach (var (element, size) in _sized) element.FontSize = Math.Round(size * scale, 1);
        var padding = Padding(step);
        foreach (var group in _table.RowGroups)
        foreach (var row in group.Rows)
        foreach (var cell in row.Cells)
            cell.Padding = padding;
    }

    /// <summary>Padding of a cell in the normal look.</summary>
    public static Thickness NormalPadding => Padding(0);

    private static Thickness Padding(int step) => new(TableWidths.Steps[step].Side, Math.Max(4, 8 - step), TableWidths.Steps[step].Side, Math.Max(4, 8 - step));
}

/// <summary>
/// Widths of the texts in table cells: the longest line and the longest piece that has no place to break.
/// Every letter is measured once per font and remembered, so it is kept for the life of the renderer.
/// </summary>
internal sealed class TextWidths
{
    private readonly record struct Face(FontFamily Family, FontWeight Weight, FontStyle Style, double Size);

    private readonly Dictionary<Face, Dictionary<int, double>> _faces = new();
    private List<(TextElement, double)> _sized = [];
    private double _line;
    private double _word;
    private double _longestLine;
    private double _longestWord;

    /// <param name="sized">Receives the texts that have a font size of their own.</param>
    public (double Word, double Line) Measure(IEnumerable<Block> blocks, FontFamily family, FontWeight weight, double size, List<(TextElement, double)> sized)
    {
        _sized = sized;
        _line = _word = _longestLine = _longestWord = 0;
        foreach (var block in blocks)
        {
            if (block is Paragraph p) Walk(p.Inlines, new Face(family, weight, FontStyles.Normal, size));
            EndLine();
        }

        return (Math.Ceiling(_longestWord), Math.Ceiling(_longestLine));
    }

    private void Walk(InlineCollection inlines, Face face)
    {
        foreach (var inline in inlines)
        {
            var own = face;
            if (inline.ReadLocalValue(TextElement.FontFamilyProperty) is FontFamily family) own = own with { Family = family };
            if (inline.ReadLocalValue(TextElement.FontWeightProperty) is FontWeight weight) own = own with { Weight = weight };
            if (inline.ReadLocalValue(TextElement.FontStyleProperty) is FontStyle style) own = own with { Style = style };
            if (inline.ReadLocalValue(TextElement.FontSizeProperty) is double size)
            {
                own = own with { Size = size };
                _sized.Add((inline, size));
            }

            switch (inline)
            {
                case Run run: Text(run.Text, own); break;
                case Span span: Walk(span.Inlines, own); break;
                case LineBreak: EndLine(); break;
                case InlineUIContainer { Child: ImageHost image }:
                    // pictures shrink to their column
                    Add(image.NaturalWidth, Math.Min(image.NaturalWidth, 90));
                    break;
                case InlineUIContainer { Child: FrameworkElement other }:
                    other.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                    Add(other.DesiredSize.Width, other.DesiredSize.Width);
                    break;
            }
        }
    }

    private void Text(string text, Face face)
    {
        if (!_faces.TryGetValue(face, out var widths)) _faces[face] = widths = new Dictionary<int, double>();
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c is '\n' or '\r')
            {
                EndLine();
                continue;
            }

            int code = c;
            if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) code = char.ConvertToUtf32(c, text[++i]);
            if (!widths.TryGetValue(code, out var width)) widths[code] = width = WidthOf(char.ConvertFromUtf32(char.IsSurrogate(c) && code == c ? 0xFFFD : code), face);

            if (c is ' ' or '\t')
            {
                _line += width;
                // "1 234 567" stays together
                if (i > 0 && char.IsDigit(text[i - 1]) && i + 1 < text.Length && char.IsDigit(text[i + 1])) _word += width;
                else EndWord();
                continue;
            }

            if (code >= 0x2E80 && code is < 0x1F000 or > 0x1FFFF) EndWord(); // Chinese, Japanese and Korean break anywhere
            _line += width;
            _word += width;
            // the text formatter also breaks after these, unless a digit follows (dates, numbers)
            if (c is '-' or '/' && i + 1 < text.Length && char.IsLetter(text[i + 1])) EndWord();
        }
    }

    /// <summary>The wider of the two ways a window can draw text: Display rounds every letter to whole pixels.</summary>
    private static double WidthOf(string text, Face face)
    {
        var typeface = new Typeface(face.Family, face.Style, face.Weight, FontStretches.Normal);
        double In(TextFormattingMode mode) =>
            new FormattedText(text, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, typeface, face.Size, Brushes.Black, null, mode, 1).WidthIncludingTrailingWhitespace;
        return Math.Max(In(TextFormattingMode.Ideal), In(TextFormattingMode.Display));
    }

    private void Add(double line, double word)
    {
        EndWord();
        _line += line;
        _word = word;
        EndWord();
    }

    private void EndWord()
    {
        _longestWord = Math.Max(_longestWord, _word);
        _word = 0;
    }

    private void EndLine()
    {
        EndWord();
        _longestLine = Math.Max(_longestLine, _line);
        _line = 0;
    }
}
