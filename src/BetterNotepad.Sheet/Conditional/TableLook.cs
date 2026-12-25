namespace BetterNotepad.Sheet.Conditional;

/// <summary>Puts the style of a table under the cells' own formats.</summary>
internal sealed class TableLook(Worksheet sheet)
{
    private readonly Dictionary<SheetTable, int[]?> _visible = new(ReferenceEqualityComparer.Instance);

    public CellStyle Over(CellStyle own, int row, int column)
    {
        if (sheet.TableAt(row, column) is not { StyleName: { } name } t) return own;
        // the same cells are asked for again with every drawing; an edit makes a new object of this class
        if (_known.TryGetValue((row, column), out var known)) return known;
        if (sheet.Workbook.Styles.TableStyle(name) is not { } style) return own;
        var sum = new StyleSum(style, row, column);
        Parts(t, style, row, column, sum);
        if (_known.Count >= 20_000) _known.Clear();
        return _known[(row, column)] = sum.Under(own, sheet.Workbook.Styles.NormalFont);
    }

    private readonly Dictionary<(int Row, int Column), CellStyle> _known = [];

    /// <summary>The parts covering a cell, the less important first.</summary>
    private void Parts(SheetTable t, TableStyle style, int row, int column, StyleSum sum)
    {
        var r = t.Range;
        var body = t.Body;
        sum.Add(TableElement.Whole, r);
        if (row >= body.Top && row <= body.Bottom)
        {
            if (t.ColumnStripes)
            {
                int a = style[TableElement.ColumnStripe1]?.Size ?? 1, b = style[TableElement.ColumnStripe2]?.Size ?? 1, i = (column - r.Left) % (a + b), from = column - (i < a ? i : i - a);
                sum.Add(i < a ? TableElement.ColumnStripe1 : TableElement.ColumnStripe2, new CellRange(body.Top, from, body.Bottom, from + (i < a ? a : b) - 1));
            }
            if (t.RowStripes)
            {
                int a = style[TableElement.RowStripe1]?.Size ?? 1, b = style[TableElement.RowStripe2]?.Size ?? 1, i = VisibleIndex(t, body, row) % (a + b), from = row - (i < a ? i : i - a);
                sum.Add(i < a ? TableElement.RowStripe1 : TableElement.RowStripe2, new CellRange(from, r.Left, from + (i < a ? a : b) - 1, r.Right));
            }
        }
        if (t.LastColumn && column == r.Right) sum.Add(TableElement.LastColumn, r with { Left = r.Right });
        if (t.FirstColumn && column == r.Left) sum.Add(TableElement.FirstColumn, r with { Right = r.Left });
        if (t.HasHeader && row == r.Top)
        {
            var head = r with { Bottom = r.Top };
            sum.Add(TableElement.Header, head);
            if (t.FirstColumn && column == r.Left) sum.Add(TableElement.FirstHeaderCell, head with { Right = r.Left });
            if (t.LastColumn && column == r.Right) sum.Add(TableElement.LastHeaderCell, head with { Left = r.Right });
        }
        if (t.HasTotals && row == r.Bottom)
        {
            var totals = r with { Top = r.Bottom };
            sum.Add(TableElement.Totals, totals);
            if (t.FirstColumn && column == r.Left) sum.Add(TableElement.FirstTotalCell, totals with { Right = r.Left });
            if (t.LastColumn && column == r.Right) sum.Add(TableElement.LastTotalCell, totals with { Left = r.Right });
        }
    }

    /// <summary>Stripes count only the rows a filter shows.</summary>
    private int VisibleIndex(SheetTable t, CellRange body, int row)
    {
        if (t.Filter is not { IsActive: true }) return row - body.Top;
        if (!_visible.TryGetValue(t, out var index))
        {
            index = new int[body.Rows];
            var n = 0;
            for (var i = 0; i < index.Length; i++) index[i] = sheet.IsRowHidden(body.Top + i) ? n : n++;
            _visible[t] = index;
        }
        return index![row - body.Top];
    }
}

/// <summary>Adds up the parts of a style that cover one cell: later ones win. Lines inside a part are its horizontal and vertical ones.</summary>
internal sealed class StyleSum(TableStyle style, int row, int column)
{
    private bool _any;
    private bool? _bold, _italic, _strike;
    private UnderlineKind? _underline;
    private SheetColor _color;
    private CellFill? _fill;
    private BorderLine _left, _right, _top, _bottom;

    public void Add(TableElement e, CellRange area)
    {
        if (style[e]?.Style is not { } d) return;
        _any = true;
        _bold = d.Bold ?? _bold;
        _italic = d.Italic ?? _italic;
        _strike = d.Strike ?? _strike;
        _underline = d.Underline ?? _underline;
        if (d.FontColor.IsSet) _color = d.FontColor;
        if (d.Fill is { IsNone: false }) _fill = d.Fill;
        if (d.Border is not { } b) return;
        Line(ref _left, column == area.Left ? b.Left : b.Vertical);
        Line(ref _right, column == area.Right ? b.Right : b.Vertical);
        Line(ref _top, row == area.Top ? b.Top : b.Horizontal);
        Line(ref _bottom, row == area.Bottom ? b.Bottom : b.Horizontal);
    }

    private static void Line(ref BorderLine to, BorderLine l)
    {
        if (l.IsSet) to = l;
        else if (l == BorderLine.NoLine) to = default;
    }

    /// <summary>What the cell sets itself wins; its font sets a color when it is another one than the normal font's.</summary>
    public CellStyle Under(CellStyle own, CellFont normal)
    {
        if (!_any) return own;
        var f = own.Font;
        f = f with
        {
            Bold = f.Bold || (_bold ?? false), Italic = f.Italic || (_italic ?? false), Strike = f.Strike || (_strike ?? false), Underline = f.Underline != UnderlineKind.None ? f.Underline : _underline ?? UnderlineKind.None,
            Color = _color.IsSet && (f.Color == normal.Color || !f.Color.IsSet || f.Color == SheetColor.Theme(1)) ? _color : f.Color,
        };
        var border = own.Border;
        if (_left.IsSet || _right.IsSet || _top.IsSet || _bottom.IsSet)
            border = border with { Left = border.Left.IsSet ? border.Left : _left, Right = border.Right.IsSet ? border.Right : _right, Top = border.Top.IsSet ? border.Top : _top, Bottom = border.Bottom.IsSet ? border.Bottom : _bottom };
        return own with { Font = f, Fill = own.Fill.IsNone && _fill is not null ? DiffStyle.CellFillOf(_fill) : own.Fill, Border = border };
    }
}
