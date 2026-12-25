using System.Globalization;
using System.Text;
using BetterNotepad.Sheet.Reading;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet.Writing;

/// <summary>
/// Writes the rows of a sheet: a row nobody touched is the slice of the old XML, others are written from the model, taking over what
/// the old row had that the model does not know.
/// </summary>
internal sealed class RowsWriter
{
    private readonly Worksheet _sheet;
    private readonly byte[] _old;
    private readonly int _end;
    private readonly byte[] _rowOpen, _rowClose;
    private readonly string _p;
    private readonly Func<int, int> _string;
    private readonly int _dynamicMeta;
    private int _at, _oldRow; // reading position in the old rows, number of the last row found there
    private int _slice = -1, _sliceEnd; // neighbouring untouched rows waiting to be copied at once

    /// <param name="sheet">The sheet to write.</param>
    /// <param name="old">The old part.</param>
    /// <param name="from">Behind the sheetData start tag.</param>
    /// <param name="to">Before its end tag.</param>
    /// <param name="prefix">Prefix of the part's elements.</param>
    /// <param name="stringIndex">Place of a text in the shared strings part.</param>
    /// <param name="dynamicMeta">Value of "cm" for dynamic arrays, 0 = there is no such metadata.</param>
    public RowsWriter(Worksheet sheet, byte[] old, int from, int to, string prefix, Func<int, int> stringIndex, int dynamicMeta)
    {
        (_sheet, _old, _at, _end, _p, _string, _dynamicMeta) = (sheet, old, from, to, prefix, stringIndex, dynamicMeta);
        _rowOpen = Encoding.UTF8.GetBytes("<" + prefix + "row");
        _rowClose = Encoding.UTF8.GetBytes("</" + prefix + "row>");
    }

    /// <summary>An error the file cannot name was written as #VALUE!: whoever opens it should compute the formulas.</summary>
    public bool LosesErrors { get; private set; }

    public void Write(Utf8Buffer o)
    {
        MarkBrokenShares();
        foreach (var chunk in _sheet.Store.Chunks)
            for (var i = 0; i < chunk.RowCount; i++)
            {
                ref readonly var r = ref chunk.Rows[i];
                if (r is { Count: 0, StyleId: 0, Height: 0, Outline: 0 } && (r.Flags & ~(RowFlags.Dirty | RowFlags.Exists)) == 0 && (r.Source == 0 || r.Has(RowFlags.Dirty))) continue;
                var row = chunk.Start + i;
                var (start, end) = r.Source > 0 ? Find(r.Source) : (-1, -1);
                if (start >= 0 && !r.Has(RowFlags.Dirty) && r.Source == row + 1)
                {
                    if (_slice >= 0 && _sliceEnd == start) _sliceEnd = end;
                    else
                    {
                        FlushSlice(o);
                        (_slice, _sliceEnd) = (start, end);
                    }
                    continue;
                }
                FlushSlice(o);
                Row(o, row, r, chunk.CellsOf(i), start);
            }
        FlushSlice(o);
    }

    private void FlushSlice(Utf8Buffer o)
    {
        if (_slice >= 0) o.Raw(_old.AsSpan(_slice, _sliceEnd - _slice));
        _slice = -1;
    }

    /// <summary>
    /// A shared formula of the file whose first cell changed or moved: its other cells can no longer refer to it, so their rows are
    /// written in full.
    /// </summary>
    private void MarkBrokenShares()
    {
        var state = new Dictionary<FormulaTemplate, bool>(ReferenceEqualityComparer.Instance);
        FormulaTemplate? last = null;
        var ok = true;
        foreach (var chunk in _sheet.Store.Chunks)
            for (var i = 0; i < chunk.RowCount; i++)
                foreach (var c in chunk.CellsOf(i))
                {
                    if (c.Extra == 0 || _sheet.Extras[c.Extra].Info is not FormulaTemplate { FileIndex: >= 0 } t) continue;
                    if (!ReferenceEquals(t, last))
                    {
                        last = t;
                        if (!state.TryGetValue(t, out ok)) state[t] = ok = Intact(t);
                    }
                    if (!ok) chunk.Rows[i].Flags |= RowFlags.Dirty;
                }
        foreach (var (t, intact) in state)
            if (!intact) t.FileIndex = -1;
    }

    private bool Intact(FormulaTemplate t) => t.Text == t.FileText && _sheet.Store.Properties(t.Row).Source == t.Row + 1 && _sheet.Store.TryGet(t.Row, t.Column, out var c) && c.Extra != 0 && ReferenceEquals(_sheet.Extras[c.Extra].Info, t);

    /// <summary>The old row with a number; rows are asked for in rising order.</summary>
    private (int Start, int End) Find(int number)
    {
        var s = _old.AsSpan(0, _end);
        while (_at < _end)
        {
            var open = s[_at..].IndexOf(_rowOpen);
            if (open < 0) break;
            var start = _at + open;
            var tagEnd = start + s[start..].IndexOf((byte)'>');
            var end = tagEnd + 1;
            if (s[tagEnd - 1] != '/') end += s[end..].IndexOf(_rowClose) + _rowClose.Length;
            var n = NumberOf(s[start..tagEnd]) is > 0 and var x ? x : _oldRow + 1;
            if (n > number) return (-1, -1);
            _at = end;
            _oldRow = n;
            if (n == number) return (start, end);
        }
        return (-1, -1);
    }

    private static int NumberOf(ReadOnlySpan<byte> tag)
    {
        var at = tag.IndexOf(" r=\""u8);
        if (at < 0) return 0;
        var v = tag[(at + 4)..];
        return Utf8Numbers.Int(v[..v.IndexOf((byte)'"')]);
    }

    private void Row(Utf8Buffer o, int row, in RowData r, ReadOnlySpan<Cell> cells, int old)
    {
        var tag = old >= 0 ? StartTag.Parse(Encoding.UTF8.GetString(_old, old, _old.AsSpan(old).IndexOf((byte)'>') + 1)) : new StartTag(_p + "row");
        tag.Set("r", row + 1).Set("spans", (string?)null);
        tag.Set("s", r.StyleId > 0 ? r.StyleId - 1 : (int?)null).Flag("customFormat", r.StyleId > 0);
        tag.Set("ht", r.Height > 0 ? r.Height.ToString("R", CultureInfo.InvariantCulture) : null).Flag("hidden", r.Has(RowFlags.Hidden)).Flag("customHeight", r.Has(RowFlags.CustomHeight));
        tag.Set("outlineLevel", r.Outline > 0 ? r.Outline : (int?)null).Flag("collapsed", r.Has(RowFlags.Collapsed));
        o.Raw(tag.Write(cells.Length == 0));
        if (cells.Length == 0) return;
        foreach (ref readonly var c in cells) Cell(o, row, c);
        o.Raw(_rowClose);
    }

    private void Cell(Utf8Buffer o, int row, in Cell c)
    {
        CellExtra extra = c.Extra != 0 ? _sheet.Extras[c.Extra] : default;
        o.Raw("<"u8);
        o.Raw(_p);
        o.Raw("c r=\""u8);
        o.Cell(row, c.Column);
        o.Raw("\""u8);
        if (c.Style != 0)
        {
            o.Raw(" s=\""u8);
            o.Number(c.Style);
            o.Raw("\""u8);
        }
        if (extra.Info is CellAttributes a) o.Raw(a.Xml);
        var dynamic = extra.Info is ArrayFormula { Dynamic: true };
        if (dynamic && _dynamicMeta > 0)
        {
            o.Raw(" cm=\""u8);
            o.Number(_dynamicMeta);
            o.Raw("\""u8);
        }
        var hasFormula = extra.HasFormula;
        if (c.Kind == CellKind.Error && extra.Info is not CellAttributes && (CellError)(byte)c.Number is CellError.Spill or CellError.Calc)
        {
            var named = false;
            foreach (var (number, error) in _sheet.Workbook.RichErrors)
                if (error == (CellError)(byte)c.Number)
                {
                    o.Raw(" vm=\""u8);
                    o.Number(number);
                    o.Raw("\""u8);
                    named = true;
                    break;
                }
            LosesErrors |= !named;
        }
        if (c.Kind == CellKind.Blank && !hasFormula)
        {
            o.Raw("/>"u8);
            return;
        }
        var direct = extra.Text is not null || hasFormula; // texts of formulas stand in the cell itself
        o.Raw(c.Kind switch { CellKind.Text => direct ? " t=\"str\">"u8 : " t=\"s\">"u8, CellKind.Bool => " t=\"b\">"u8, CellKind.Error => " t=\"e\">"u8, _ => ">"u8 });
        if (hasFormula) Formula(o, row, c, extra);
        if (c.Kind != CellKind.Blank)
        {
            o.Raw("<"u8);
            o.Raw(_p);
            o.Raw("v>"u8);
            switch (c.Kind)
            {
                case CellKind.Text when direct: o.Text(_sheet.TextOf(c)); break;
                case CellKind.Text: o.Number(_string((int)c.Number)); break;
                case CellKind.Number: o.Number(c.Number); break;
                case CellKind.Bool: o.Number(c.Number != 0 ? 1 : 0); break;
                // the format has no word for the newest errors: Excel would call the file damaged
                default: o.Raw((CellError)(byte)c.Number is CellError.Spill or CellError.Calc ? "#VALUE!" : CellValue.ErrorText((CellError)(byte)c.Number)); break;
            }
            o.Raw("</"u8);
            o.Raw(_p);
            o.Raw("v>"u8);
        }
        o.Raw("</"u8);
        o.Raw(_p);
        o.Raw("c>"u8);
    }

    private void Formula(Utf8Buffer o, int row, in Cell c, in CellExtra extra)
    {
        o.Raw("<"u8);
        o.Raw(_p);
        o.Raw("f"u8);
        string text;
        if (extra.Info is ArrayFormula a)
        {
            if (a.DataTable is not null)
            {
                o.Raw(" " + a.TableAttributes(row, c.Column) + "/>");
                return;
            }
            o.Raw($" t=\"array\" ref=\"{a.At(row, c.Column)}\"");
            text = extra.Formula ?? "";
        }
        else
        {
            if (extra.Info is FormulaTemplate { FileIndex: >= 0 } t && t.Row == row && t.Column == c.Column) o.Raw($" t=\"shared\" ref=\"{t.FileRange}\" si=\"{StyleXml.I(t.FileIndex)}\"");
            text = _sheet.FormulaOf(c, row, c.Column)!;
        }
        o.Raw(">"u8);
        o.Text(text);
        o.Raw("</"u8);
        o.Raw(_p);
        o.Raw("f>"u8);
    }
}
