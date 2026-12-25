using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Package;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>Writes an .xls (Excel 97 to 2003) as an .xlsx: cells, formulas, styles, rules, page setup, pictures, comments, charts.</summary>
internal sealed class XlsConverter
{
    private const string Main = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    private const string DrawingType = "application/vnd.openxmlformats-officedocument.drawing+xml", ChartType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
    private const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    private readonly XlsBook _book;
    private readonly OfficePackage _package = OfficePackage.CreateEmpty();
    private readonly List<EscherPicture?> _pictures;
    private readonly Dictionary<int, string> _pictureParts = [];
    private int _drawings, _charts, _tables;

    private XlsConverter(byte[] workbook)
    {
        _book = new XlsBook(workbook);
        var group = new MemoryStream();
        foreach (var r in _book.Drawings)
        {
            group.Write(_book.Data.AsSpan(r.At..r.End));
            for (var i = _book.Records.IndexOf(r) + 1; i < _book.Records.Count && _book.Records[i].Type == Biff.Continue; i++) group.Write(_book.Data.AsSpan(_book.Records[i].At.._book.Records[i].End));
        }
        _pictures = EscherPicture.Store(EscherRecord.Read(group.ToArray()).Find(r => r.Type == EscherRecord.GroupStore));
    }

    public static byte[] Convert(byte[] workbook, Action<OfficePackage> finish) => new XlsConverter(workbook).Run(finish);

    private byte[] Run(Action<OfficePackage> finish)
    {
        const string part = "xl/workbook.xml";
        _package.AddRel("", "officeDocument", part);
        var number = 0;
        foreach (var link in _book.Links.Where(l => l.Path is not null && l.Path.Length > 0)) WriteLink(part, link, ++number);
        var sheets = new StringBuilder();
        var numbers = new Dictionary<int, int>();
        for (var i = 0; i < _book.Sheets.Count; i++)
        {
            var info = _book.Sheets[i];
            if (XlsBook.IsDropped(info)) continue;
            var name = info.IsChart ? $"xl/chartsheets/sheet{i + 1}.xml" : $"xl/worksheets/sheet{i + 1}.xml";
            var id = _package.AddRel(part, info.IsChart ? "chartsheet" : "worksheet", name);
            if (info.IsChart) WriteChartSheet(name, info);
            else WriteSheet(name, info, i);
            numbers[i] = numbers.Count;
            var state = info.Visibility switch { 1 => " state=\"hidden\"", 2 => " state=\"veryHidden\"", _ => "" };
            sheets.Append($"<sheet name=\"{XlsXml.Attr(info.Name)}\" sheetId=\"{i + 1}\"{state} r:id=\"{id}\"/>");
        }
        if (numbers.Count == 0) throw new InvalidDataException("The workbook has no sheets.");
        _package.SetText(part, WorkbookXml(sheets.ToString(), numbers), Main + "sheet.main+xml");
        _package.SetText("xl/styles.xml", _book.Styles.ToXml(), Main + "styles+xml");
        _package.AddRel(part, "styles", "xl/styles.xml");
        if (_book.Texts.Count > 0)
        {
            _package.SetPart("xl/sharedStrings.xml", TextsXml(), Main + "sharedStrings+xml");
            _package.AddRel(part, "sharedStrings", "xl/sharedStrings.xml");
        }
        if (_book.ThemeXml is { } theme)
        {
            _package.SetText("xl/theme/theme1.xml", theme, "application/vnd.openxmlformats-officedocument.theme+xml");
            _package.AddRel(part, "theme", "xl/theme/theme1.xml");
        }
        finish(_package);
        return _package.ToBytes();
    }

    private string WorkbookXml(string sheets, Dictionary<int, int> numbers)
    {
        var sb = new StringBuilder(Head + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
        if (_book.ReadOnlyRecommended || _book.WritePassword != 0)
            sb.Append("<fileSharing").Append(_book.ReadOnlyRecommended ? " readOnlyRecommended=\"1\"" : "").Append(_book.WritePassword != 0 ? $" reservationPassword=\"{_book.WritePassword:X4}\"" : "").Append("/>");
        sb.Append(_book.Date1904 ? "<workbookPr date1904=\"1\"/>" : "<workbookPr/>");
        if (_book.StructureLocked || _book.WindowsLocked)
            sb.Append("<workbookProtection").Append(_book.Password != 0 ? $" workbookPassword=\"{_book.Password:X4}\"" : "").Append(_book.StructureLocked ? " lockStructure=\"1\"" : "").Append(_book.WindowsLocked ? " lockWindows=\"1\"" : "").Append("/>");
        if (_book.Window is { } window)
        {
            var r = _book.Reader(window);
            int x = r.I16(), y = r.I16(), width = r.U16(), height = r.U16(), flags = r.U16(), active = r.U16(), first = r.U16();
            r.Skip(2);
            var ratio = r.U16();
            sb.Append($"<bookViews><workbookView xWindow=\"{x}\" yWindow=\"{y}\" windowWidth=\"{width}\" windowHeight=\"{height}\"");
            if ((flags & 0x08) == 0) sb.Append(" showHorizontalScroll=\"0\"");
            if ((flags & 0x10) == 0) sb.Append(" showVerticalScroll=\"0\"");
            if ((flags & 0x20) == 0) sb.Append(" showSheetTabs=\"0\"");
            if (ratio is > 0 and <= 1000 and not 600) sb.Append($" tabRatio=\"{ratio}\"");
            if (numbers.GetValueOrDefault(first) is > 0 and var f) sb.Append($" firstSheet=\"{f}\"");
            if (numbers.GetValueOrDefault(active) is > 0 and var a) sb.Append($" activeTab=\"{a}\"");
            sb.Append("/></bookViews>");
        }
        sb.Append($"<sheets>{sheets}</sheets>");
        var links = _book.Links.Where(l => l.Number > 0).ToList();
        if (links.Count > 0) sb.Append("<externalReferences>").AppendJoin("", links.Select(l => $"<externalReference r:id=\"{_package.RelsOf("xl/workbook.xml").First(r => r.Target == LinkPart(l.Number)).Id}\"/>")).Append("</externalReferences>");
        var names = new SortedDictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var n in _book.Names)
        {
            if (n.Macro || n.Text.Length == 0 || n.Text.StartsWith("_xl", StringComparison.Ordinal)) continue;
            if (n.Sheet > 0 && !numbers.ContainsKey(n.Sheet - 1)) continue;
            if (XlsFormula.ToText(_book, n.Tokens, n.TokenLength) is not { Length: > 0 } text) continue;
            var name = n.BuiltIn ? "_xlnm." + n.Text : n.Text;
            names.TryAdd(name + "\0" + n.Sheet, $"<definedName name=\"{XlsXml.Attr(name)}\"{(n.Sheet > 0 ? $" localSheetId=\"{numbers[n.Sheet - 1]}\"" : "")}{(n.Hidden || n.Text == "_FilterDatabase" ? " hidden=\"1\"" : "")}>{XlsXml.Text(text)}</definedName>");
        }
        if (names.Count > 0) sb.Append("<definedNames>").AppendJoin("", names.Values).Append("</definedNames>");
        return sb.Append(CalculationXml()).Append("</workbook>").ToString();
    }

    /// <summary>How the workbook is calculated; old files say it once in every sheet.</summary>
    private string CalculationXml()
    {
        var sb = new StringBuilder("<calcPr calcId=\"0\"");
        var first = _book.Sheets.FirstOrDefault(s => s.IsWorksheet);
        foreach (var record in _book.Records.SkipWhile(r => r.At <= (first?.Position ?? int.MaxValue)).TakeWhile(r => r.Type != Biff.Eof))
        {
            var r = _book.Reader(record);
            switch (record.Type)
            {
                case Biff.CalcMode when r.I16() is var mode && mode != 1: sb.Append(mode == 0 ? " calcMode=\"manual\"" : " calcMode=\"autoNoTable\""); break;
                case Biff.CalcCount when r.U16() is var count && count != 100: sb.Append($" iterateCount=\"{count}\""); break;
                case Biff.Iteration when r.U16() != 0: sb.Append(" iterate=\"1\""); break;
                case Biff.CalcDelta when r.F64() is var delta && Math.Abs(delta - 0.001) > 1e-12: sb.Append($" iterateDelta=\"{XlsXml.Number(delta)}\""); break;
                case Biff.Precision when r.U16() == 0: sb.Append(" fullPrecision=\"0\""); break;
            }
        }
        return sb.Append("/>").ToString();
    }

    private byte[] TextsXml()
    {
        var bytes = new MemoryStream();
        using (var w = new StreamWriter(bytes, new UTF8Encoding(false), 1 << 16))
        {
            w.Write(Head + $"<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" uniqueCount=\"{_book.Texts.Count}\">");
            foreach (var (text, runs) in _book.Texts)
            {
                w.Write("<si>");
                if (runs.Length == 0) w.Write($"<t{XlsXml.Space(text)}>{XlsXml.Text(text)}</t>");
                else
                {
                    var from = 0;
                    for (var i = -1; i < runs.Length; i++)
                    {
                        var to = i + 1 < runs.Length ? Math.Clamp(runs[i + 1].Start, from, text.Length) : text.Length;
                        if (to > from) w.Write($"<r>{(i < 0 ? "" : $"<rPr>{_book.Styles.RunFont(runs[i].Font)}</rPr>")}<t{XlsXml.Space(text[from..to])}>{XlsXml.Text(text[from..to])}</t></r>");
                        from = to;
                    }
                }
                w.Write("</si>");
            }
            w.Write("</sst>");
        }
        return bytes.ToArray();
    }

    // ───────────── sheets ─────────────

    private void WriteSheet(string part, XlsSheetInfo info, int index)
    {
        var sheet = new XlsSheet(_book, info.Position);
        var drawingPart = $"xl/drawings/drawing{_drawings + 1}.xml";
        var tail = "";
        var drawing = new XlsDrawing(_book, sheet, n => PictureRel(drawingPart, n), c => ChartRel(drawingPart, c));
        if (drawing.Xml is { } xml)
        {
            _drawings++;
            _package.SetText(drawingPart, xml, DrawingType);
            tail += $"<drawing r:id=\"{_package.AddRel(part, "drawing", drawingPart)}\"/>";
        }
        if (drawing.HasNotes)
        {
            var comments = $"xl/comments{index + 1}.xml";
            _package.SetText(comments, drawing.CommentsXml(), Main + "comments+xml");
            _package.AddRel(part, "comments", comments);
            var boxes = $"xl/drawings/vmlDrawing{index + 1}.vml";
            _package.SetText(boxes, drawing.BoxesXml(), "application/vnd.openxmlformats-officedocument.vmlDrawing");
            tail += $"<legacyDrawing r:id=\"{_package.AddRel(part, "vmlDrawing", boxes)}\"/>";
        }
        if (sheet.Tables.Count > 0)
        {
            tail += $"<tableParts count=\"{sheet.Tables.Count}\">";
            foreach (var table in sheet.Tables)
            {
                var name = $"xl/tables/table{++_tables}.xml";
                _package.SetText(name, table.ToXml(_tables), Main + "table+xml");
                tail += $"<tablePart r:id=\"{_package.AddRel(part, "table", name)}\"/>";
            }
            tail += "</tableParts>";
        }
        for (var i = 0; i < sheet.Outside.Count; i++) sheet.Outside[i] = (_package.AddRel(part, "hyperlink", sheet.Outside[i].Target, external: true), sheet.Outside[i].Target);
        _package.SetPart(part, sheet.ToXml(tail, index), Main + "worksheet+xml");
    }

    private string? PictureRel(string part, int number)
    {
        if (number < 1 || number > _pictures.Count || _pictures[number - 1] is not { } picture) return null;
        if (!_pictureParts.TryGetValue(number, out var name))
        {
            _pictureParts[number] = name = $"xl/media/image{_pictureParts.Count + 1}{picture.Extension}";
            _package.SetPart(name, picture.Data, picture.ContentType);
        }
        return _package.AddRel(part, "image", name);
    }

    private string? ChartRel(string part, (int First, int Last) records)
    {
        if (XlsChart.ToXml(_book, records.First, records.Last) is not { } xml) return null;
        var name = $"xl/charts/chart{++_charts}.xml";
        _package.SetText(name, xml, ChartType);
        return _package.AddRel(part, "chart", name);
    }

    /// <summary>A chart that takes a whole sheet: in the new format a drawing with nothing but the chart.</summary>
    private void WriteChartSheet(string part, XlsSheetInfo info)
    {
        var first = _book.Records.FindIndex(r => r.At == info.Position + 4 && r.Type == Biff.Bof);
        var last = first < 0 ? -1 : _book.Records.FindIndex(first, r => r.Type == Biff.Eof);
        var drawing = $"xl/drawings/drawing{_drawings + 1}.xml";
        var link = "";
        if (last > first && ChartRel(drawing, (first, last)) is { } chart)
        {
            _drawings++;
            _package.SetText(drawing, Head + "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"9300000\" cy=\"6070000\"/>"
                + XlsDrawing.ChartFrame("<xdr:cNvPr id=\"2\" name=\"Chart 1\"/>", chart) + "<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>", DrawingType);
            link = $"<drawing r:id=\"{_package.AddRel(part, "drawing", drawing)}\"/>";
        }
        _package.SetText(part, Head + $"<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheetPr/><sheetViews><sheetView zoomToFit=\"1\" workbookViewId=\"0\"/></sheetViews>{link}</chartsheet>", Main + "chartsheet+xml");
    }

    // ───────────── other files ─────────────

    private static string LinkPart(int number) => $"xl/externalLinks/externalLink{number.ToString(CultureInfo.InvariantCulture)}.xml";

    private void WriteLink(string workbook, XlsLink link, int number)
    {
        link.Number = number;
        var part = LinkPart(number);
        var id = _package.AddRel(part, "externalLinkPath", XlsSheet.Address(link.Path!), external: true);
        var sb = new StringBuilder(Head + $"<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><externalBook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"{id}\">");
        if (link.Sheets.Length > 0) sb.Append("<sheetNames>").AppendJoin("", link.Sheets.Select(s => $"<sheetName val=\"{XlsXml.Attr(s)}\"/>")).Append("</sheetNames>");
        if (link.Names.Count > 0) sb.Append("<definedNames>").AppendJoin("", link.Names.Where(n => n.Name.Length > 0).Select(n => $"<definedName name=\"{XlsXml.Attr(n.Name)}\"/>")).Append("</definedNames>");
        if (link.Values.Count > 0)
        {
            sb.Append("<sheetDataSet>");
            foreach (var sheet in link.Values.GroupBy(v => v.Sheet).OrderBy(g => g.Key))
            {
                sb.Append($"<sheetData sheetId=\"{sheet.Key}\">");
                foreach (var row in sheet.GroupBy(v => v.Row).OrderBy(g => g.Key))
                {
                    sb.Append($"<row r=\"{row.Key + 1}\">");
                    foreach (var v in row.DistinctBy(v => v.Column).OrderBy(v => v.Column)) sb.Append($"<cell r=\"{XlsXml.Cell(v.Row, v.Column)}\"{(v.Type == "n" ? "" : $" t=\"{v.Type}\"")}><v>{XlsXml.Text(v.Value)}</v></cell>");
                    sb.Append("</row>");
                }
                sb.Append("</sheetData>");
            }
            sb.Append("</sheetDataSet>");
        }
        _package.SetText(part, sb.Append("</externalBook></externalLink>").ToString(), Main + "externalLink+xml");
        _package.AddRel(workbook, "externalLink", part);
    }
}
