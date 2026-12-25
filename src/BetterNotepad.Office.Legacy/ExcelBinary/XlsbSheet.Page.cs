using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>What stands behind the cells: protection, filter, links, print settings, and the parts a sheet points to.</summary>
internal sealed partial class XlsbSheet
{
    private static readonly string[] Rights =
        ["formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows", "selectLockedCells", "sort", "autoFilter", "pivotTables", "selectUnlockedCells"];

    private static readonly string[] Ignored =
        ["evalError", "emptyCellReference", "numberStoredAsText", "formulaRange", "formula", "twoDigitTextYear", "unlockedFormula", "listDataValidation", "calculatedColumn"];

    private readonly StringBuilder _slicers = new(), _tableSlicers = new(), _timelines = new();
    private readonly List<string> _tables = [], _objects = [], _ranges = [], _links = [], _merged = [], _ignored = [];
    private bool _hashedRanges, _isTableSlicer;

    private void Behind()
    {
        switch (_r.Type)
        {
            // files say it in the old way too, for older versions
            case Brt.SheetProtectionIso:
                var spins = _r.I32();
                Protection(spins);
                break;
            case Brt.SheetProtection when _slots[(int)Slot.Protection] is null: Protection(-1); break;
            case Brt.RangeProtectionIso:
                if (!_hashedRanges) _ranges.Clear();
                _hashedRanges = true;
                spins = _r.I32();
                Range(spins);
                break;
            case Brt.RangeProtection when !_hashedRanges: Range(-1); break;
            case Brt.BeginScenMan: Scenarios(); break;
            case Brt.BeginAFilter: At(Slot.Filter).Clear().Append(XlsbFilter.Read(_r)); break;
            case Brt.BeginSortState: At(Slot.Sort).Clear().Append(XlsbFilter.Sort(_r)); break;
            case Brt.MergeCell: _merged.Add($"<mergeCell ref=\"{BrtArea.Read(_r)}\"/>"); break;
            case Brt.BeginConditionalFormatting: Conditions(false); break;
            case Brt.BeginConditionalFormatting14: Conditions(true); break;
            case Brt.DVal: Check(false); break;
            case Brt.DVal14: Check(true); break;
            case Brt.BeginSparklineGroup: SparklineGroup(); break;
            case Brt.HLink: Link(); break;
            case Brt.PrintOptions:
                var print = _r.U16();
                if ((print & 15) != 0) At(Slot.PrintOptions).Append($"<printOptions{Flag(print, 0, "horizontalCentered")}{Flag(print, 1, "verticalCentered")}{Flag(print, 2, "headings")}{Flag(print, 3, "gridLines")}/>");
                break;
            case Brt.Margins: At(Slot.Margins).Clear().Append(Margins(_r)); break;
            case Brt.PageSetup: At(Slot.Setup).Clear().Append(Setup()); break;
            case Brt.BeginHeaderFooter: At(Slot.Header).Clear().Append(HeaderFooter(_r)); break;
            case Brt.BeginRwBrk: Breaks(Slot.RowBreaks, "rowBreaks", Brt.EndRwBrk); break;
            case Brt.BeginColBrk: Breaks(Slot.ColumnBreaks, "colBreaks", Brt.EndColBrk); break;
            case Brt.CellIgnoreEc:
                var errors = _r.I32();
                if (string.Concat(Ignored.Select((n, i) => Flag(errors, i, n))) is { Length: > 0 } kinds) _ignored.Add($"<ignoredError sqref=\"{BrtArea.List(_r)}\"{kinds}/>");
                break;
            case Brt.Drawing: Rel(Slot.Drawing, "drawing"); break;
            case Brt.LegacyDrawing: Rel(Slot.LegacyDrawing, "legacyDrawing"); break;
            case Brt.LegacyDrawingHf: Rel(Slot.LegacyDrawingHeader, "legacyDrawingHF"); break;
            case Brt.BkHim: Rel(Slot.Picture, "picture"); break;
            case Brt.OleObject: Object(); break;
            case Brt.ListPart when _r.Text() is var table && _hasLink(table): _tables.Add($"<tablePart r:id=\"{XlsXml.Attr(table)}\"/>"); break;
            // slicers of tables came with Excel 2013 (version 15), those of pivot tables with 2010
            case Brt.FrtBegin: _isTableSlicer = _r.I32() >> 8 is >= 15 and < 256; break;
            case Brt.BeginSlicerEx:
                if (_r.NewLink() is var slicer && _hasLink(slicer)) (_isTableSlicer ? _tableSlicers : _slicers).Append($"<x14:slicer r:id=\"{XlsXml.Attr(slicer)}\"/>");
                break;
            case Brt.BeginTimelineEx:
                if (_r.NewLink() is var timeline && _hasLink(timeline)) _timelines.Append($"<x15:timelineRef r:id=\"{XlsXml.Attr(timeline)}\"/>");
                break;
        }
    }

    private static string Flag(int flags, int bit, string name) => (flags >> bit & 1) != 0 ? $" {name}=\"1\"" : "";

    private void Rel(Slot slot, string name)
    {
        if (_r.TextOrNull() is { Length: > 0 } id && _hasLink(id)) At(slot).Clear().Append($"<{name} r:id=\"{XlsXml.Attr(id)}\"/>");
    }

    private void FinishPage()
    {
        void List(Slot slot, string name, List<string> items, bool count = true)
        {
            if (items.Count > 0) At(slot).Clear().Append(count ? $"<{name} count=\"{items.Count}\">" : $"<{name}>").AppendJoin("", items).Append($"</{name}>");
        }
        List(Slot.ProtectedRanges, "protectedRanges", _ranges, false);
        List(Slot.Merged, "mergeCells", _merged);
        List(Slot.Links, "hyperlinks", _links, false);
        List(Slot.Ignored, "ignoredErrors", _ignored, false);
        List(Slot.Objects, "oleObjects", _objects, false);
        List(Slot.Tables, "tableParts", _tables);
    }

    // ───────────── protection ─────────────

    /// <param name="spins">-1: the old form with a short hash of the password.</param>
    private void Protection(int spins)
    {
        var password = spins < 0 ? XlsbBook.Password("password", _r.U16()) : "";
        if (_r.I32() == 0) return;
        var sb = new StringBuilder(" sheet=\"1\"");
        // the records say "allowed", the format says "locked"
        if (_r.I32() == 0) sb.Append(" objects=\"1\"");
        if (_r.I32() == 0) sb.Append(" scenarios=\"1\"");
        foreach (var name in Rights)
        {
            var allowed = _r.I32() != 0;
            var usual = name.StartsWith("select", StringComparison.Ordinal);
            if (allowed != usual) sb.Append($" {name}=\"{(allowed ? 0 : 1)}\"");
        }
        if (spins >= 0) password = XlsbBook.Hash(_r, "", spins);
        At(Slot.Protection).Clear().Append($"<sheetProtection{password}{sb}/>");
    }

    private void Range(int spins)
    {
        var password = spins < 0 ? XlsbBook.Password("password", _r.U16()) : "";
        var cells = BrtArea.List(_r);
        var name = _r.Text();
        if (spins >= 0)
        {
            // who may edit without the password: names of accounts, which mean nothing here
            _r.Skip(_r.I32());
            password = XlsbBook.Hash(_r, "", spins);
        }
        if (cells.Length > 0 && name.Length > 0) _ranges.Add($"<protectedRange{password} sqref=\"{cells}\" name=\"{XlsXml.Attr(name)}\"/>");
    }

    private void Scenarios()
    {
        int current = _r.I16(), shown = _r.I16();
        var list = new StringBuilder();
        while (_r.Next() && _r.Type != Brt.EndScenMan)
        {
            if (_r.Type != Brt.BeginSct) continue;
            _r.Skip(2);
            bool locked = _r.I32() != 0, hidden = _r.I32() != 0;
            var name = _r.Text();
            string? comment = _r.TextOrNull(), user = _r.TextOrNull();
            var cells = new List<string>();
            while (_r.Next() && _r.Type != Brt.EndSct)
            {
                if (_r.Type != Brt.Slc) continue;
                int row = _r.I32(), column = _r.I32();
                _r.Skip(8);
                var format = _r.U16();
                cells.Add($"<inputCells r=\"{XlsXml.Cell(row & XlsXml.NewLastRow, column & XlsXml.NewLastColumn)}\" val=\"{XlsXml.Attr(_r.Text())}\"{(format > 0 ? $" numFmtId=\"{format}\"" : "")}/>");
            }
            if (cells.Count > 0)
                list.Append($"<scenario name=\"{XlsXml.Attr(name)}\"{(locked ? " locked=\"1\"" : "")}{(hidden ? " hidden=\"1\"" : "")} count=\"{cells.Count}\"{(user is { Length: > 0 } ? $" user=\"{XlsXml.Attr(user)}\"" : "")}{(comment is { Length: > 0 } ? $" comment=\"{XlsXml.Attr(comment)}\"" : "")}>{string.Concat(cells)}</scenario>");
        }
        if (list.Length > 0) At(Slot.Scenarios).Append($"<scenarios{(current >= 0 ? $" current=\"{current}\"" : "")}{(shown >= 0 ? $" show=\"{shown}\"" : "")}>{list}</scenarios>");
    }

    // ───────────── links and objects ─────────────

    private void Link()
    {
        var area = BrtArea.Read(_r);
        var id = _r.TextOrNull();
        string? location = _r.TextOrNull(), tip = _r.TextOrNull(), display = _r.TextOrNull();
        var link = id is { Length: > 0 } && _hasLink(id) ? $" r:id=\"{XlsXml.Attr(id)}\"" : "";
        if (link.Length == 0 && location is not { Length: > 0 }) return;
        _links.Add($"<hyperlink ref=\"{area}\"{link}{(location is { Length: > 0 } ? $" location=\"{XlsXml.Attr(location)}\"" : "")}{(tip is { Length: > 0 } ? $" tooltip=\"{XlsXml.Attr(tip)}\"" : "")}{(display is { Length: > 0 } ? $" display=\"{XlsXml.Attr(display)}\"" : "")}/>");
    }

    private void Object()
    {
        int aspect = _r.I32(), update = _r.I32(), shape = _r.I32(), flags = _r.U16();
        var program = _r.TextOrNull();
        // a linked one shows its picture, but has nothing to open
        if ((flags & 1) != 0 || _r.TextOrNull() is not { Length: > 0 } id || !_hasLink(id)) return;
        _objects.Add($"<oleObject{(program is { Length: > 0 } ? $" progId=\"{XlsXml.Attr(program)}\"" : "")}{(aspect == 4 ? " dvAspect=\"DVASPECT_ICON\"" : "")}{(update == 3 ? " oleUpdate=\"OLEUPDATE_ONCALL\"" : "")}{((flags & 2) != 0 ? " autoLoad=\"1\"" : "")} shapeId=\"{shape}\" r:id=\"{XlsXml.Attr(id)}\"/>");
    }

    // ───────────── page ─────────────

    public static string Margins(BrtReader r)
    {
        string Next(string name, double usual) => $" {name}=\"{XlsXml.Double(r.F64() is >= 0 and < 50 and var inches ? inches : usual)}\"";
        return $"<pageMargins{Next("left", 0.7)}{Next("right", 0.7)}{Next("top", 0.75)}{Next("bottom", 0.75)}{Next("header", 0.3)}{Next("footer", 0.3)}/>";
    }

    private string Setup()
    {
        int paper = _r.I32(), scale = _r.I32(), dpi = _r.I32(), dpiY = _r.I32(), copies = _r.I32(), first = _r.I32(), wide = _r.I32(), tall = _r.I32(), flags = _r.U16();
        var id = _r.TextOrNull();
        var sb = new StringBuilder("<pageSetup");
        if (paper > 1) sb.Append($" paperSize=\"{paper}\"");
        if (scale is >= 10 and <= 400 and not 100) sb.Append($" scale=\"{scale}\"");
        if (first is > 1 or < 0) sb.Append(System.Globalization.CultureInfo.InvariantCulture, $" firstPageNumber=\"{(first < 0 ? unchecked((uint)first) : first)}\"");
        if (wide is >= 0 and <= 32767 and not 1) sb.Append($" fitToWidth=\"{wide}\"");
        if (tall is >= 0 and <= 32767 and not 1) sb.Append($" fitToHeight=\"{tall}\"");
        if ((flags & 1) != 0) sb.Append(" pageOrder=\"overThenDown\"");
        if ((flags & 0x40) == 0) sb.Append((flags & 2) != 0 ? " orientation=\"landscape\"" : " orientation=\"portrait\"");
        if ((flags & 8) != 0) sb.Append(" blackAndWhite=\"1\"");
        if ((flags & 0x10) != 0) sb.Append(" draft=\"1\"");
        if ((flags & 0x20) != 0) sb.Append((flags & 0x100) != 0 ? " cellComments=\"atEnd\"" : " cellComments=\"asDisplayed\"");
        if ((flags & 0x80) != 0) sb.Append(" useFirstPageNumber=\"1\"");
        if ((flags >> 9 & 3) is > 0 and var errors) sb.Append($" errors=\"{(errors == 1 ? "blank" : errors == 2 ? "dash" : "NA")}\"");
        if (dpi is > 0 and not 600) sb.Append($" horizontalDpi=\"{dpi}\"");
        if (dpiY is > 0 and not 600) sb.Append($" verticalDpi=\"{dpiY}\"");
        if (copies > 1) sb.Append($" copies=\"{copies}\"");
        if (id is { Length: > 0 } && _hasLink(id)) sb.Append($" r:id=\"{XlsXml.Attr(id)}\"");
        return sb.Append("/>").ToString();
    }

    public static string HeaderFooter(BrtReader r)
    {
        var flags = r.U16();
        var texts = new StringBuilder();
        foreach (var name in (ReadOnlySpan<string>)["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"])
            if (r.TextOrNull() is { Length: > 0 } text) texts.Append($"<{name}{XlsXml.Space(text)}>{XlsXml.Text(text)}</{name}>");
        if (texts.Length == 0 && (flags & 3) == 0) return "";
        return $"<headerFooter{Flag(flags, 0, "differentOddEven")}{Flag(flags, 1, "differentFirst")}{((flags & 4) == 0 ? " scaleWithDoc=\"0\"" : "")}{((flags & 8) == 0 ? " alignWithMargins=\"0\"" : "")}>{texts}</headerFooter>";
    }

    private void Breaks(Slot slot, string name, int end)
    {
        var list = new StringBuilder();
        var (count, byHand) = (0, 0);
        while (_r.Next() && _r.Type != end)
        {
            if (_r.Type != Brt.Brk) continue;
            int at = _r.I32(), from = _r.I32(), to = _r.I32();
            bool manual = _r.I32() != 0, pivot = _r.I32() != 0;
            list.Append($"<brk id=\"{at}\"{(from > 0 ? $" min=\"{from}\"" : "")}{(to > 0 ? $" max=\"{to}\"" : "")}{(manual ? " man=\"1\"" : "")}{(pivot ? " pt=\"1\"" : "")}/>");
            (count, byHand) = (count + 1, byHand + (manual ? 1 : 0));
        }
        if (count > 0) At(slot).Clear().Append($"<{name} count=\"{count}\" manualBreakCount=\"{byHand}\">{list}</{name}>");
    }

    // ───────────── chart sheets ─────────────

    /// <summary>A sheet that is one chart: its drawing, how it is looked at and printed.</summary>
    public static string ChartSheetXml(byte[] data, Func<string, bool> hasLink)
    {
        var r = new BrtReader(data);
        string properties = "<sheetPr/>", view = "<sheetView workbookViewId=\"0\"/>", protection = "", margins = "", setup = "", header = "", drawing = "";
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.CsProp:
                    r.Skip(2);
                    var color = XlsbStyles.Color(r);
                    var code = r.TextOrNull();
                    properties = $"<sheetPr{(code is { Length: > 0 } ? $" codeName=\"{XlsXml.Attr(code)}\"" : "")}>{(color is null or "auto=\"1\"" ? "" : $"<tabColor {color}/>")}</sheetPr>";
                    break;
                case Brt.BeginCsView:
                    int flags = r.U16(), zoom = r.I32(), window = r.I32();
                    view = $"<sheetView{((flags & 1) != 0 ? " tabSelected=\"1\"" : "")}{(zoom is >= 10 and <= 400 and not 100 ? $" zoomScale=\"{zoom}\"" : "")} workbookViewId=\"{Math.Max(0, window)}\"{((flags & 2) != 0 ? " zoomToFit=\"1\"" : "")}/>";
                    break;
                case Brt.CsProtection when protection.Length == 0:
                    int password = r.U16(), content = r.I32(), objects = r.I32();
                    if (content != 0 || objects != 0) protection = $"<sheetProtection{XlsbBook.Password("password", password)}{(content != 0 ? " content=\"1\"" : "")}{(objects != 0 ? " objects=\"1\"" : "")}/>";
                    break;
                case Brt.CsProtectionIso:
                    var spins = r.I32();
                    (content, objects) = (r.I32(), r.I32());
                    protection = $"<sheetProtection{XlsbBook.Hash(r, "", spins)}{(content != 0 ? " content=\"1\"" : "")}{(objects != 0 ? " objects=\"1\"" : "")}/>";
                    break;
                case Brt.Margins: margins = Margins(r); break;
                case Brt.CsPageSetup:
                    int paper = r.I32(), dpi = r.I32(), dpiY = r.I32(), copies = r.I32(), first = r.U16(), print = r.U16();
                    setup = $"<pageSetup{(paper > 1 ? $" paperSize=\"{paper}\"" : "")}{(first > 1 ? $" firstPageNumber=\"{first}\"" : "")}{((print & 8) != 0 ? "" : (print & 1) != 0 ? " orientation=\"landscape\"" : " orientation=\"portrait\"")}{((print & 2) != 0 ? " blackAndWhite=\"1\"" : "")}{((print & 4) != 0 ? " draft=\"1\"" : "")}{((print & 16) != 0 ? " useFirstPageNumber=\"1\"" : "")}{(dpi is > 0 and not 600 ? $" horizontalDpi=\"{dpi}\"" : "")}{(dpiY is > 0 and not 600 ? $" verticalDpi=\"{dpiY}\"" : "")}{(copies > 1 ? $" copies=\"{copies}\"" : "")}/>";
                    break;
                case Brt.BeginHeaderFooter: header = HeaderFooter(r); break;
                case Brt.Drawing when r.Text() is var id && hasLink(id): drawing = $"<drawing r:id=\"{XlsXml.Attr(id)}\"/>"; break;
            }
        }
        return $"{Utf8Xml.Head}<chartsheet {Ns}>{properties}<sheetViews>{view}</sheetViews>{protection}{margins}{setup}{header}{drawing}</chartsheet>";
    }
}
