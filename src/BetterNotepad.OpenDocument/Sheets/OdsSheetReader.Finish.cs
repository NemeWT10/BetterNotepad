using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <content>What stands around the cells: the part of the sheet as a whole.</content>
internal sealed partial class OdsSheetReader
{
    private OdfStyle? _style;

    public bool IsHidden => _odf.Get(TableStyle, "style:table-properties", "table:display") == "false";

    private OdfStyle? TableStyle => _style ??= _odf.Find("table", _table["table:style-name"]);

    public IReadOnlyList<(int Row1, int Column1, int Row2, int Column2)> Merges => _merges;

    /// <summary>autoFilter of the sheet, and the parts of its tables: found by the workbook.</summary>
    public string Filter { get; set; } = "";
    public List<string> TableParts { get; } = [];

    /// <summary>The cells as a link to another file remembers them.</summary>
    public string Kept(int from, int to)
    {
        Walk(from, to);
        // texts stand in the cell there, and there are no looks
        var sb = new StringBuilder();
        var tree = XmlParser.Parse($"<x:rows xmlns:x=\"{Namespaces.X}\" xmlns=\"{Namespaces.X}\">{Encoding.UTF8.GetString(_cells.Written.Span)}</x:rows>");
        foreach (var row in tree.Children)
        {
            var cells = new StringBuilder();
            foreach (var c in row.Children)
                if (c.Child("x:v") is { } v)
                    cells.Append(c["t"] == "s" ? $"<cell r=\"{c["r"]}\" t=\"str\"><v>{Utf8Xml.CellText(_book.Strings[int.Parse(v.Text, CultureInfo.InvariantCulture)])}</v></cell>" : $"<cell r=\"{c["r"]}\"{(c["t"] is { } t ? $" t=\"{t}\"" : "")}><v>{XmlText.Content(v.Text)}</v></cell>");
            if (cells.Length > 0) sb.Append($"<row r=\"{row["r"]}\">{cells}</row>");
        }
        return sb.ToString();
    }

    public IReadOnlyList<ReadOnlyMemory<byte>> Finish(string part, OdsViews views)
    {
        // the style numbers of what conditions change are given first: the parts below only name them
        Conditions();
        if (_table["table:print"] == "false") _book.Losses.Add(LossKind.PrintSettings);
        if (_table.Child("table:scenario") is not null) _book.Losses.Add(LossKind.Scenarios);
        if (_table.Child("office:forms") is { } forms && forms.Descendants().Any(static f => f.Prefix == "form" && f["form:id"] is not null)) _book.Losses.Add(LossKind.FormControls);
        Titles();
        var page = new OdsPage(_book, TableStyle);
        var tab = OdfUnits.Hex(_odf.Get(TableStyle, "style:table-properties", "table:tab-color") ?? _odf.Get(TableStyle, "style:table-properties", "tableooo:tab-color"));
        var xml = new Utf8Xml();
        xml.Raw(Utf8Xml.Head).Raw($"<worksheet xmlns=\"{Namespaces.X}\" xmlns:r=\"{Namespaces.R}\">");
        var inside = (tab is null ? "" : $"<tabColor rgb=\"FF{tab}\"/>") + (page.FitsPages ? "<pageSetUpPr fitToPage=\"1\"/>" : "");
        if (inside.Length > 0) xml.Raw($"<sheetPr>{inside}</sheetPr>");
        xml.Raw($"<dimension ref=\"{OdsReference.Area(0, 0, Math.Max(0, _lastRow), Math.Max(0, _lastColumn))}\"/>");
        xml.Raw($"<sheetViews>{views.Of(_table["table:name"] ?? "", (views.Active ?? "") == (_table["table:name"] ?? "") || (views.Active is null && Index == 0), _odf.Get(TableStyle, "style:table-properties", "style:writing-mode") is "rl-tb" or "rl")}</sheetViews>");
        xml.Raw($"<sheetFormatPr defaultColWidth=\"{Grid.Characters(Grid.ColumnWidth)}\" defaultRowHeight=\"{Math.Round(_usualHeight, 2).ToString(CultureInfo.InvariantCulture)}\"{(_usualFixed ? " customHeight=\"1\"" : "")}{(_usualHidden ? " zeroHeight=\"1\"" : "")}"
            + $"{(_maxOutline > 0 ? $" outlineLevelRow=\"{_maxOutline}\"" : "")}{(_maxColumnOutline > 0 ? $" outlineLevelCol=\"{_maxColumnOutline}\"" : "")}/>");
        var columns = new StringBuilder();
        foreach (var c in _columns)
        {
            var width = c.Width ?? Grid.ColumnWidth;
            if (width == Grid.ColumnWidth && c is { Style: 0, Hidden: false, Outline: 0, Collapsed: false }) continue;
            columns.Append($"<col min=\"{c.First + 1}\" max=\"{c.Last + 1}\" width=\"{Grid.Characters(width)}\"{(c.Style > 0 ? $" style=\"{c.Style}\"" : "")}{(c.Hidden ? " hidden=\"1\"" : "")} customWidth=\"1\"{(c.Outline > 0 ? $" outlineLevel=\"{c.Outline}\"" : "")}{(c.Collapsed ? " collapsed=\"1\"" : "")}/>");
        }
        if (columns.Length > 0) xml.Raw($"<cols>{columns}</cols>");
        var head = xml.Raw("<sheetData>"u8).Written;
        xml = new Utf8Xml();
        xml.Raw("</sheetData>"u8);
        xml.Raw(Protection()).Raw(Filter);
        var merges = CleanMerges();
        if (merges.Count > 0) xml.Raw($"<mergeCells count=\"{merges.Count}\">{string.Concat(merges.Select(static m => $"<mergeCell ref=\"{OdsReference.Area(m.Row1, m.Column1, m.Row2, m.Column2)}\"/>"))}</mergeCells>");
        xml.Raw(_rules.ToString()).Raw(Validations()).Raw(Links(part)).Raw(page.ToXml());
        xml.Raw(Breaks("rowBreaks", _rowBreaks, Columns - 1)).Raw(Breaks("colBreaks", _columnBreaks, Rows - 1));
        xml.Raw(Drawing(part)).Raw(Notes(part));
        if (page.HeaderPicture) _book.Losses.Add(LossKind.PrintSettings);
        if (TableParts.Count > 0) xml.Raw($"<tableParts count=\"{TableParts.Count}\">{string.Concat(TableParts.Select(t => $"<tablePart r:id=\"{_book.Package.AddRel(part, "table", t)}\"/>"))}</tableParts>");
        var more = (_extendedRules.Length > 0 ? $"<ext xmlns:x14=\"{X14}\" uri=\"{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}\"><x14:conditionalFormattings>{_extendedRules}</x14:conditionalFormattings></ext>" : "")
            + (Sparklines() is { Length: > 0 } lines ? $"<ext xmlns:x14=\"{X14}\" uri=\"{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}\">{lines}</ext>" : "");
        if (more.Length > 0) xml.Raw($"<extLst>{more}</extLst>");
        return [head, .. _cells.TakePieces(), xml.Raw("</worksheet>"u8).Written];
    }

    private void Titles()
    {
        if (Index < 0 || (_firstTitleRow < 0 && _firstTitleColumn < 0)) return;
        var prefix = _book.Prefix(Index);
        var parts = new List<string>();
        if (_firstTitleColumn >= 0 && _lastTitleColumn >= _firstTitleColumn) parts.Add(prefix + OdsReader.Fixed((0, _firstTitleColumn, Rows - 1, _lastTitleColumn)));
        if (_firstTitleRow >= 0) parts.Add(prefix + OdsReader.Fixed((_firstTitleRow, 0, _lastTitleRow, Columns - 1)));
        if (parts.Count > 0) _book.AddName("_xlnm.Print_Titles", Index, string.Join(',', parts));
    }

    /// <summary>Merged areas may not overlap: Excel would call the file broken.</summary>
    private List<(int Row1, int Column1, int Row2, int Column2)> CleanMerges()
    {
        var good = new List<(int Row1, int Column1, int Row2, int Column2)>(_merges.Count);
        // they come sorted by their first row; those still open further down are few
        var open = new List<(int Row1, int Column1, int Row2, int Column2)>();
        foreach (var m in _merges)
        {
            open.RemoveAll(o => o.Row2 < m.Row1);
            if (open.Exists(o => o.Column1 <= m.Column2 && o.Column2 >= m.Column1 && o.Row1 <= m.Row2)) continue;
            open.Add(m);
            good.Add(m);
        }
        return good;
    }

    private string Protection()
    {
        if (_table["table:protected"] != "true") return "";
        var options = _table.Child("table:table-protection") ?? _table.Child("loext:table-protection");
        bool Is(string name) => (options?["table:" + name] ?? options?["loext:" + name]) == "true";
        var sb = new StringBuilder("<sheetProtection").Append(OdsPassword.Attributes(_table, "sheet")).Append(" sheet=\"1\" objects=\"1\" scenarios=\"1\"");
        if (options is null) return sb.Append("/>").ToString();
        if (!Is("select-protected-cells")) sb.Append(" selectLockedCells=\"1\"");
        if (!Is("select-unprotected-cells")) sb.Append(" selectUnlockedCells=\"1\"");
        foreach (var (name, attribute) in new[] { ("insert-columns", "insertColumns"), ("insert-rows", "insertRows"), ("delete-columns", "deleteColumns"), ("delete-rows", "deleteRows"), ("use-autofilter", "autoFilter"), ("use-pivot", "pivotTables") })
            if (Is(name)) sb.Append($" {attribute}=\"0\"");
        return sb.Append("/>").ToString();
    }

    private string Links(string part)
    {
        if (_links.Count == 0) return "";
        var sb = new StringBuilder();
        var known = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (row, column, address) in _links)
        {
            var cell = OdsReference.Area(row, column, row, column);
            if (address.StartsWith('#'))
            {
                sb.Append($"<hyperlink ref=\"{cell}\" location=\"{XmlText.Attr(Location(address[1..]))}\"/>");
                continue;
            }
            // the place inside of another file stands apart in Excel
            var hash = address.IndexOf('#');
            var target = hash > 0 ? address[..hash] : address;
            if (target.Length is 0 or > 2079) continue;
            if (!known.TryGetValue(target, out var id)) known[target] = id = _book.Package.AddRel(part, "hyperlink", target, external: true);
            sb.Append($"<hyperlink ref=\"{cell}\" r:id=\"{id}\"{(hash > 0 ? $" location=\"{XmlText.Attr(address[(hash + 1)..])}\"" : "")}/>");
        }
        return sb.Length == 0 ? "" : $"<hyperlinks>{sb}</hyperlinks>";
    }

    /// <summary>"Sheet 1.A5", "'Sheet 1'.A5" or a name.</summary>
    private string Location(string place)
    {
        place = Uri.UnescapeDataString(place);
        if (OdsReference.Parse(place) is { Sheet: not null } r) return (r with { Sheet = _book.Renamed(r.Sheet) }).ToExcel();
        // LibreOffice leaves out the apostrophes
        if (place.LastIndexOf('.') is > 0 and var point && OdsReference.Parse(place[(point + 1)..]) is { } cell) return (cell with { Sheet = _book.Renamed(place[..point].TrimStart('$').Trim('\'').Replace("''", "'")) }).ToExcel();
        return place;
    }

    private static string Breaks(string name, List<int> at, int most) => at.Count == 0 ? "" : $"<{name} count=\"{at.Count}\" manualBreakCount=\"{at.Count}\">{string.Concat(at.Select(i => $"<brk id=\"{i}\" max=\"{most}\" man=\"1\"/>"))}</{name}>";
}
