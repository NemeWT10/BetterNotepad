using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>One sheet of an .xlsb written as the part of an .xlsx: here its cells, in <c>Rules</c> and <c>Page</c> what stands around them.</summary>
internal sealed partial class XlsbSheet
{
    public const string Ns14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", Ns15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
    private const string Ns = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    /// <summary>The elements behind the cells, in the order the format wants.</summary>
    private enum Slot
    {
        Protection, ProtectedRanges, Scenarios, Filter, Sort, Merged, Conditions, Validations, Links, PrintOptions, Margins, Setup, Header, RowBreaks, ColumnBreaks, Ignored, Drawing, LegacyDrawing,
        LegacyDrawingHeader, Picture, Objects, Tables, Extensions, Count,
    }

    /// <summary>A formula several cells share: the number it has in the new file, or -1 when every cell gets a text of its own.</summary>
    private readonly record struct Shared(int Number, XlsbFormula.Place Formula);

    private readonly BrtReader _r;
    private readonly XlsbBook _book;
    private readonly XlsbStyles _styles;
    private readonly XlsbFormula _formula;
    private readonly Utf8Xml _out = new();
    private readonly StringBuilder?[] _slots = new StringBuilder?[(int)Slot.Count];
    private readonly Dictionary<(int Row, int Column), Shared> _shared = [];
    private readonly Func<string, bool> _hasLink;
    private readonly bool _marks;

    private int _row = -1, _column = -1, _cellMeta, _valueMeta, _sharedCount, _standardHeight = -1;
    private bool _rowOpen, _inData;

    private XlsbSheet(byte[] data, XlsbBook book, XlsbStyles styles, Func<string, bool> hasLink, bool marks) =>
        (_r, _book, _styles, _formula, _hasLink, _marks) = (new BrtReader(data), book, styles, new XlsbFormula(book), hasLink, marks);

    /// <param name="hasLink">Whether the new part has the link with this id: what points to something left behind goes too.</param>
    /// <param name="marks">Whether the workbook has the part the marks of cells (spilling, new errors) point into.</param>
    public static ReadOnlyMemory<byte> ToXml(byte[] data, XlsbBook book, XlsbStyles styles, Func<string, bool> hasLink, bool marks) => new XlsbSheet(data, book, styles, hasLink, marks).Run();

    private StringBuilder At(Slot slot) => _slots[(int)slot] ??= new StringBuilder();

    private ReadOnlyMemory<byte> Run()
    {
        _out.Raw(Utf8Xml.Head).Raw($"<worksheet {Ns}>");
        var written = false;
        while (_r.Next())
        {
            if (_inData)
            {
                if (_r.Type == Brt.EndSheetData) EndData();
                else Cell();
                continue;
            }
            if (_r.Type == Brt.BeginSheetData)
            {
                if (written) break; // cells come once
                (_inData, written) = (true, true);
                FinishBefore();
                _out.Raw("<sheetData>"u8);
            }
            else if (written) Behind();
            else Before();
        }
        if (_inData) EndData();
        else if (!written)
        {
            FinishBefore();
            _out.Raw("<sheetData/>"u8);
        }
        FinishRules();
        foreach (var slot in _slots)
            if (slot is not null)
                foreach (var piece in slot.GetChunks()) _out.Raw(piece.Span);
        return _out.Raw("</worksheet>"u8).Written;
    }

    private void EndData()
    {
        if (_rowOpen) _out.Raw("</row>"u8);
        (_rowOpen, _inData) = (false, false);
        _out.Raw("</sheetData>"u8);
    }

    // ───────────── cells ─────────────

    private void Cell()
    {
        var type = _r.Type;
        switch (type)
        {
            case Brt.RowHdr: Row(); return;
            case Brt.CellMeta: _cellMeta = _r.I32(); return;
            case Brt.ValueMeta: _valueMeta = _r.I32(); return;
            case Brt.Table: DataTable(); return;
            case >= Brt.CellBlank and <= Brt.ShortIsst or Brt.CellRString: break;
            default: return;
        }
        if (!_rowOpen) return;
        if (type is >= Brt.ShortBlank and <= Brt.ShortIsst)
        {
            // short forms stand right of the cell before them
            _column++;
            type -= Brt.ShortBlank - Brt.CellBlank;
        }
        else
        {
            var column = _r.I32();
            if (column <= _column) return; // out of order: Excel takes such a file for damaged
            _column = column;
        }
        if (_column > XlsXml.NewLastColumn) return;
        var look = _r.U8() | _r.U8() << 8 | _r.U8() << 16;
        _r.Skip(1);
        _out.Raw("<c r=\""u8).Cell(_row, _column).Raw("\""u8);
        if (look != 0) _out.Raw(" s=\""u8).Int(look).Raw("\""u8);
        switch (type)
        {
            case Brt.CellBlank: End(); return;
            case Brt.CellRk:
                Open().Number(Rk(_r.I32()));
                break;
            case Brt.CellReal:
                Open().Number(_r.F64());
                break;
            case Brt.CellError:
                _out.Raw(" t=\"e\""u8);
                Open().Raw(XlsbFormula.Error(_r.U8()));
                break;
            case Brt.CellBool:
                _out.Raw(" t=\"b\""u8);
                Open().Int(_r.U8() != 0 ? 1 : 0);
                break;
            case Brt.CellIsst:
                _out.Raw(" t=\"s\""u8);
                Open().Int(_r.I32());
                break;
            case Brt.CellSt:
                _r.Chars(out var text);
                _out.Raw(" t=\"inlineStr\""u8);
                Meta();
                _out.Raw("><is>"u8).Letters(text).Raw("</is></c>"u8);
                return;
            case Brt.CellRString:
                _out.Raw(" t=\"inlineStr\""u8);
                Meta();
                _out.Raw("><is>"u8);
                XlsbTexts.Rich(_r, _out, _styles);
                _out.Raw("</is></c>"u8);
                return;
            default: Formula(type); return;
        }
        _out.Raw("</v></c>"u8);

        Utf8Xml Open()
        {
            Meta();
            _out.Raw(">"u8);
            if (_table is not null) _out.Raw(_table);
            _table = null;
            return _out.Raw("<v>"u8);
        }

        void End()
        {
            Meta();
            _out.Raw("/>"u8);
        }
    }

    private void Meta()
    {
        if (_cellMeta > 0 && _marks) _out.Raw(" cm=\""u8).Int(_cellMeta).Raw("\""u8);
        if (_valueMeta > 0 && _marks) _out.Raw(" vm=\""u8).Int(_valueMeta).Raw("\""u8);
        _cellMeta = _valueMeta = 0;
    }

    /// <summary>A number of 30 bits: a whole one or the front of a double, both also in hundredths.</summary>
    private static double Rk(int bits)
    {
        var number = (bits & 2) != 0 ? bits >> 2 : BitConverter.Int64BitsToDouble((long)(bits & ~3) << 32);
        return (bits & 1) != 0 ? number / 100 : number;
    }

    private void Formula(int type)
    {
        double number = 0;
        var code = 0;
        ReadOnlySpan<char> text = default;
        switch (type)
        {
            case Brt.FmlaNum: number = _r.F64(); break;
            case Brt.FmlaString:
                _r.Chars(out text);
                _out.Raw(" t=\"str\""u8);
                break;
            case Brt.FmlaBool:
                code = _r.U8();
                _out.Raw(" t=\"b\""u8);
                break;
            default:
                code = _r.U8();
                _out.Raw(" t=\"e\""u8);
                break;
        }
        Meta();
        _out.Raw(">"u8);
        var always = (_r.U16() & 2) != 0;
        var place = XlsbFormula.Place.Read(_r);
        // in place of a formula the cell where it is: one shared by several cells, an array, a table of results
        if (place.Length == 5 && place.ExtraLength >= 4 && _r.Data[place.At] == 0x01)
        {
            var row = BitConverter.ToInt32(_r.Data, place.At + 1);
            var column = BitConverter.ToInt32(_r.Data, place.ExtraAt);
            if (_r.Peek() == Brt.ShrFmla)
            {
                _r.Next();
                WriteShared(always);
            }
            else if (_r.Peek() == Brt.ArrFmla)
            {
                _r.Next();
                WriteArray(always);
            }
            else if (_shared.TryGetValue((row, column), out var shared))
            {
                if (shared.Number >= 0) _out.Raw(always ? "<f t=\"shared\" ca=\"1\" si=\""u8 : "<f t=\"shared\" si=\""u8).Int(shared.Number).Raw("\"/>"u8);
                else WriteText(_formula.ToText(_r.Data, shared.Formula, _row, _column), always);
            }
        }
        else WriteText(_formula.ToText(_r.Data, place, _row, _column), always);
        switch (type)
        {
            case Brt.FmlaNum: _out.Raw("<v>"u8).Number(number); break;
            case Brt.FmlaString: _out.Raw("<v>"u8).Text(text); break;
            case Brt.FmlaBool: _out.Raw("<v>"u8).Int(code != 0 ? 1 : 0); break;
            default: _out.Raw("<v>"u8).Raw(XlsbFormula.Error(code)); break;
        }
        _out.Raw("</v></c>"u8);
    }

    private void WriteText(string? formula, bool always)
    {
        if (formula is { Length: > 0 }) _out.Raw(always ? "<f ca=\"1\">"u8 : "<f>"u8).Text(formula).Raw("</f>"u8);
    }

    private void WriteShared(bool always)
    {
        var area = BrtArea.Read(_r);
        var place = XlsbFormula.Place.Read(_r);
        var text = _formula.ToText(_r.Data, place, _row, _column);
        // over the edge of the sheet the two formats count differently: then every cell gets its own text
        var whole = text is { Length: > 0 } && _row == area.Row1 && _column == area.Column1 && !_formula.Wrapped;
        foreach (var (row, column) in (ReadOnlySpan<(int, int)>)[(area.Row1, area.Column2), (area.Row2, area.Column1), (area.Row2, area.Column2)])
            if (whole && (_formula.ToText(_r.Data, place, row, column) is null || _formula.Wrapped)) whole = false;
        _shared[(_row, _column)] = new Shared(whole ? _sharedCount : -1, place);
        if (!whole)
        {
            WriteText(text, always);
            return;
        }
        _out.Raw("<f t=\"shared\""u8);
        if (always) _out.Raw(" ca=\"1\""u8);
        _out.Raw(" ref=\""u8).Raw(area.ToString()).Raw("\" si=\""u8).Int(_sharedCount++).Raw("\">"u8).Text(text).Raw("</f>"u8);
    }

    private void WriteArray(bool always)
    {
        var area = BrtArea.Read(_r);
        var flags = _r.U8();
        if (_formula.ToText(_r.Data, XlsbFormula.Place.Read(_r), _row, _column) is not { Length: > 0 } text) return;
        _out.Raw("<f t=\"array\""u8);
        if ((flags & 1) != 0) _out.Raw(" aca=\"1\""u8);
        if (always) _out.Raw(" ca=\"1\""u8);
        _out.Raw(" ref=\""u8).Raw(area.ToString()).Raw("\">"u8).Text(text).Raw("</f>"u8);
    }

    /// <summary>A "what if" table on its way into the cell behind it.</summary>
    private string? _table;

    private void DataTable()
    {
        var area = BrtArea.Read(_r);
        int row1 = _r.I32(), column1 = _r.I32(), row2 = _r.I32(), column2 = _r.I32(), flags = _r.U8();
        static string Input(int row, int column) => (uint)row <= XlsXml.NewLastRow && (uint)column <= XlsXml.NewLastColumn ? XlsXml.Cell(row, column) : "A1";
        _table = $"<f t=\"dataTable\" ref=\"{area}\" dt2D=\"{flags >> 1 & 1}\" dtr=\"{flags & 1}\"{((flags & 4) != 0 ? " del1=\"1\"" : "")}{((flags & 8) != 0 ? " del2=\"1\"" : "")} r1=\"{Input(row1, column1)}\"{((flags & 2) != 0 ? $" r2=\"{Input(row2, column2)}\"" : "")}/>";
    }

    // ───────────── rows ─────────────

    private void Row()
    {
        if (_rowOpen) _out.Raw("</row>"u8);
        _rowOpen = false;
        int row = _r.I32(), look = _r.I32(), height = _r.U16(), edges = _r.U8(), flags = _r.U8();
        var phonetic = _r.U8();
        if (row <= _row || row > XlsXml.NewLastRow) return;
        (_row, _column, _rowOpen) = (row, -1, true);
        _out.Raw("<row r=\""u8).Int(row + 1).Raw("\""u8);
        if ((flags & 0x40) != 0) _out.Raw(" s=\""u8).Int(look & 0xFFFFFF).Raw("\" customFormat=\"1\""u8);
        if ((flags & 0x20) != 0 || (height != _standardHeight && height > 0)) _out.Raw(" ht=\""u8).Number(height / 20.0).Raw("\""u8);
        if ((flags & 0x10) != 0) _out.Raw(" hidden=\"1\""u8);
        if ((flags & 0x20) != 0) _out.Raw(" customHeight=\"1\""u8);
        if ((flags & 7) != 0) _out.Raw(" outlineLevel=\""u8).Int(flags & 7).Raw("\""u8);
        if ((flags & 8) != 0) _out.Raw(" collapsed=\"1\""u8);
        if ((edges & 1) != 0) _out.Raw(" thickTop=\"1\""u8);
        if ((edges & 2) != 0) _out.Raw(" thickBot=\"1\""u8);
        if ((phonetic & 1) != 0) _out.Raw(" ph=\"1\""u8);
        _out.Raw(">"u8);
    }

    // ───────────── in front of the cells ─────────────

    private readonly StringBuilder _views = new(), _columns = new();
    private string _properties = "", _dimension = "", _sizes = "";

    private void FinishBefore()
    {
        _out.Raw(_properties).Raw(_dimension);
        if (_views.Length > 0) _out.Raw($"<sheetViews>{_views}</sheetViews>");
        _out.Raw(_sizes);
        if (_columns.Length > 0) _out.Raw($"<cols>{_columns}</cols>");
    }

    private void Before()
    {
        switch (_r.Type)
        {
            case Brt.WsProp: _properties = Properties(); break;
            case Brt.WsDim: _dimension = $"<dimension ref=\"{BrtArea.Read(_r)}\"/>"; break;
            case Brt.BeginWsView: _views.Append(View()); break;
            case Brt.WsFmtInfo: _sizes = StandardSizes(); break;
            case Brt.ColInfo: _columns.Append(ColumnInfo()); break;
        }
    }

    private string Properties()
    {
        var flags = _r.U8() | _r.U8() << 8 | _r.U8() << 16;
        var color = XlsbStyles.Color(_r);
        _r.Skip(8);
        var code = _r.TextOrNull();
        const string start = "<sheetPr";
        var sb = new StringBuilder(start);
        if ((flags & 0x4000) != 0) sb.Append(" transitionEvaluation=\"1\"");
        if ((flags & 0x8000) != 0) sb.Append(" transitionEntry=\"1\"");
        if (code is { Length: > 0 }) sb.Append($" codeName=\"{XlsXml.Attr(code)}\"");
        if ((flags & 0x10000) != 0) sb.Append(" filterMode=\"1\"");
        var bare = sb.Length == start.Length;
        sb.Append('>');
        if (color is not (null or "auto=\"1\"")) sb.Append($"<tabColor {color}/>");
        var outline = ((flags & 0x20) != 0 ? " applyStyles=\"1\"" : "") + ((flags & 0x40) == 0 ? " summaryBelow=\"0\"" : "") + ((flags & 0x80) == 0 ? " summaryRight=\"0\"" : "") + ((flags & 0x400) == 0 ? " showOutlineSymbols=\"0\"" : "");
        if (outline.Length > 0) sb.Append($"<outlinePr{outline}/>");
        var page = ((flags & 1) == 0 ? " autoPageBreaks=\"0\"" : "") + ((flags & 0x100) != 0 ? " fitToPage=\"1\"" : "");
        if (page.Length > 0) sb.Append($"<pageSetUpPr{page}/>");
        return bare && sb.Length == start.Length + 1 ? "" : sb.Append("</sheetPr>").ToString();
    }

    /// <summary>One way to look at the sheet with the panes and selections in it; ends at the end of the view.</summary>
    private string View()
    {
        int flags = _r.U16(), kind = _r.I32(), top = _r.I32(), left = _r.I32(), color = _r.U8();
        _r.Skip(3);
        int zoom = _r.U16(), normal = _r.U16(), breaks = _r.U16(), layout = _r.U16(), window = _r.I32();
        var sb = new StringBuilder("<sheetView");
        void Flag(int bit, string name, bool usual)
        {
            if ((flags >> bit & 1) != 0 != usual) sb.Append($" {name}=\"{(usual ? 0 : 1)}\"");
        }
        Flag(0, "windowProtection", false);
        Flag(1, "showFormulas", false);
        Flag(2, "showGridLines", true);
        Flag(3, "showRowColHeaders", true);
        Flag(4, "showZeros", true);
        Flag(5, "rightToLeft", false);
        Flag(6, "tabSelected", false);
        Flag(7, "showRuler", true);
        Flag(8, "showOutlineSymbols", true);
        Flag(9, "defaultGridColor", true);
        if (kind == 2) Flag(10, "showWhiteSpace", true);
        if (kind is 1 or 2) sb.Append(kind == 1 ? " view=\"pageBreakPreview\"" : " view=\"pageLayout\"");
        if (top > 0 || left > 0) sb.Append($" topLeftCell=\"{XlsXml.Cell(top & XlsXml.NewLastRow, left & XlsXml.NewLastColumn)}\"");
        if (color != 64) sb.Append($" colorId=\"{color}\"");
        if (zoom is >= 10 and <= 400 and not 100) sb.Append($" zoomScale=\"{zoom}\"");
        if (normal is >= 10 and <= 400) sb.Append($" zoomScaleNormal=\"{normal}\"");
        if (breaks is >= 10 and <= 400) sb.Append($" zoomScaleSheetLayoutView=\"{breaks}\"");
        if (layout is >= 10 and <= 400) sb.Append($" zoomScalePageLayoutView=\"{layout}\"");
        sb.Append($" workbookViewId=\"{Math.Max(0, window)}\">");
        string[] panes = ["bottomRight", "topRight", "bottomLeft", "topLeft"];
        while (_r.Next() && _r.Type != Brt.EndWsView)
        {
            if (_r.Type == Brt.Pane)
            {
                double x = _r.F64(), y = _r.F64();
                int row = _r.I32(), column = _r.I32(), active = _r.I32(), state = _r.U8();
                sb.Append("<pane");
                if (x > 0) sb.Append($" xSplit=\"{XlsXml.Number(x)}\"");
                if (y > 0) sb.Append($" ySplit=\"{XlsXml.Number(y)}\"");
                sb.Append($" topLeftCell=\"{XlsXml.Cell(row & XlsXml.NewLastRow, column & XlsXml.NewLastColumn)}\"");
                if (active is >= 0 and < 3) sb.Append($" activePane=\"{panes[active]}\"");
                if ((state & 1) != 0) sb.Append((state & 2) != 0 ? " state=\"frozen\"" : " state=\"frozenSplit\"");
                sb.Append("/>");
            }
            else if (_r.Type == Brt.Sel)
            {
                int pane = _r.I32(), row = _r.I32(), column = _r.I32(), at = _r.I32();
                var areas = BrtArea.List(_r);
                if (pane == 3 && areas == "A1") continue; // the usual one
                sb.Append("<selection");
                if (pane is >= 0 and < 3) sb.Append($" pane=\"{panes[pane]}\"");
                if (row > 0 || column > 0) sb.Append($" activeCell=\"{XlsXml.Cell(row & XlsXml.NewLastRow, column & XlsXml.NewLastColumn)}\"");
                if (at > 0) sb.Append($" activeCellId=\"{at}\"");
                if (areas is not ("" or "A1")) sb.Append($" sqref=\"{areas}\"");
                sb.Append("/>");
            }
        }
        return sb.Append("</sheetView>").ToString();
    }

    private string StandardSizes()
    {
        int width = _r.I32(), letters = _r.U16(), height = _r.U16(), flags = _r.U16(), rows = _r.U8(), columns = _r.U8();
        _standardHeight = height;
        return "<sheetFormatPr" + (letters != 8 ? $" baseColWidth=\"{letters}\"" : "") + (width >= 0 ? $" defaultColWidth=\"{XlsXml.Number(width / 256.0)}\"" : "") + $" defaultRowHeight=\"{XlsXml.Number(height / 20.0)}\""
            + ((flags & 1) != 0 ? " customHeight=\"1\"" : "") + ((flags & 2) != 0 ? " zeroHeight=\"1\"" : "") + ((flags & 4) != 0 ? " thickTop=\"1\"" : "") + ((flags & 8) != 0 ? " thickBottom=\"1\"" : "")
            + (rows > 0 ? $" outlineLevelRow=\"{Math.Min(rows, 7)}\"" : "") + (columns > 0 ? $" outlineLevelCol=\"{Math.Min(columns, 7)}\"" : "") + "/>";
    }

    private string ColumnInfo()
    {
        int first = _r.I32(), last = _r.I32(), width = _r.I32(), look = _r.I32(), flags = _r.U16();
        if (first < 0 || last < first || first > XlsXml.NewLastColumn) return "";
        return $"<col min=\"{first + 1}\" max=\"{Math.Min(last, XlsXml.NewLastColumn) + 1}\" width=\"{(width / 256.0).ToString("R", CultureInfo.InvariantCulture)}\"" + (look > 0 ? $" style=\"{look}\"" : "")
            + ((flags & 1) != 0 ? " hidden=\"1\"" : "") + ((flags & 4) != 0 ? " bestFit=\"1\"" : "") + ((flags & 2) != 0 ? " customWidth=\"1\"" : "") + ((flags & 8) != 0 ? " phonetic=\"1\"" : "")
            + ((flags >> 8 & 7) is > 0 and var level ? $" outlineLevel=\"{level}\"" : "") + ((flags & 0x1000) != 0 ? " collapsed=\"1\"" : "") + "/>";
    }
}
