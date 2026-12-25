using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>A pivot cache: where its data comes from, its fields with their values, and its records.</summary>
internal sealed class XlsbPivotCache
{
    private const string Ns = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    private static readonly string[] Intervals = ["range", "seconds", "minutes", "hours", "days", "months", "quarters", "years"];

    /// <summary>How the records keep the values of a field.</summary>
    private enum Kept { Shared, Number, Date, Text }

    private readonly BrtReader _r;
    private readonly XlsbBook _book;
    private readonly XlsbFormula _formula;
    private readonly List<string> _names = [];
    private readonly List<List<string>> _items = [];

    /// <summary>For each field the records have.</summary>
    private readonly List<Kept> _kept = [];

    public string Xml { get; }

    public XlsbPivotCache(byte[] data, XlsbBook book, Func<string, bool> hasLink)
    {
        (_book, _formula) = (book, new XlsbFormula(book));
        // formulas of fields may point to fields behind them
        var ahead = new BrtReader(data);
        while (ahead.Next())
            if (ahead.Type == Brt.BeginPcdField)
            {
                ahead.Skip(20);
                _names.Add(ahead.Text());
            }
        _r = new BrtReader(data);
        string head = "", source = "", more = "";
        var fields = new List<string>();
        var items = new List<string>();
        while (_r.Next())
        {
            switch (_r.Type)
            {
                case Brt.BeginPivotCacheDef: head = Head(hasLink); break;
                case Brt.BeginPcdSource: source = Source(hasLink); break;
                case Brt.BeginPcdField: fields.Add(Field()); break;
                case Brt.BeginPcdCalcItem: items.Add(CalculatedItem()); break;
                case Brt.BeginPcd14:
                    _r.Skip(4);
                    var flags = _r.U8();
                    more = $"<ext uri=\"{{725AE2AE-9491-48be-B2B4-4EB974FC3084}}\" xmlns:x14=\"{XlsbSheet.Ns14}\"><x14:pivotCacheDefinition{((flags & 1) != 0 ? " slicerData=\"1\"" : "")}{(_r.U32() is > 0 and var id ? $" pivotCacheId=\"{id}\"" : "")}/></ext>";
                    break;
            }
        }
        var sb = new StringBuilder($"{Utf8Xml.Head}<pivotCacheDefinition {Ns}{head}>").Append(source).Append($"<cacheFields count=\"{fields.Count}\">").AppendJoin("", fields).Append("</cacheFields>");
        if (items.Count > 0 && !items.Contains("")) sb.Append($"<calculatedItems count=\"{items.Count}\">").AppendJoin("", items).Append("</calculatedItems>");
        if (more.Length > 0) sb.Append("<extLst>").Append(more).Append("</extLst>");
        Xml = sb.Append("</pivotCacheDefinition>").ToString();
    }

    /// <summary>Data that lives in a cube is described by things no part made here has.</summary>
    public static bool IsCube(byte[] data)
    {
        var r = new BrtReader(data);
        while (r.Next())
            if (r.Type == Brt.BeginPcdHierarchies) return true;
        return false;
    }

    /// <summary>Data that comes over a connection.</summary>
    public static bool IsExternal(byte[] data)
    {
        var r = new BrtReader(data);
        while (r.Next())
            if (r.Type == Brt.BeginPcdSource) return r.I32() == 1;
        return false;
    }

    private string Head(Func<string, bool> hasLink)
    {
        int refreshed = _r.U8(), least = _r.U8(), created = _r.U8(), flags = _r.U8(), unused = _r.I32();
        var date = _r.F64();
        var strings = _r.U8();
        var count = _r.I32();
        var who = (strings & 1) != 0 ? _r.TextOrNull() : null;
        var records = (strings & 2) != 0 ? _r.TextOrNull() : null;
        return (records is { Length: > 0 } && hasLink(records) ? $" r:id=\"{XlsXml.Attr(records)}\"" : "") + ((flags & 2) != 0 ? " invalid=\"1\"" : "") + ((flags & 1) == 0 ? " saveData=\"0\"" : "")
            + ((flags & 4) != 0 ? " refreshOnLoad=\"1\"" : "") + ((flags & 8) != 0 ? " optimizeMemory=\"1\"" : "") + ((flags & 16) == 0 ? " enableRefresh=\"0\"" : "")
            + (who is { Length: > 0 } ? $" refreshedBy=\"{XlsXml.Attr(who)}\"" : "") + (date > 0 && double.IsFinite(date) ? $" refreshedDate=\"{XlsXml.Number(date)}\"" : "") + ((flags & 32) != 0 ? " backgroundQuery=\"1\"" : "")
            + (unused >= 0 ? $" missingItemsLimit=\"{unused}\"" : "") + $" createdVersion=\"{created}\" refreshedVersion=\"{refreshed}\" minRefreshableVersion=\"{least}\"" + ((flags & 1) != 0 ? $" recordCount=\"{Math.Max(0, count)}\"" : "")
            + ((flags & 64) != 0 ? " upgradeOnRefresh=\"1\"" : "");
    }

    // ───────────── source ─────────────

    private string Source(Func<string, bool> hasLink)
    {
        int kind = _r.I32(), connection = _r.I32();
        var sb = new StringBuilder($"<cacheSource type=\"{(kind switch { 1 => "external", 2 => "consolidation", 3 => "scenario", _ => "worksheet" })}\"{(connection > 0 ? $" connectionId=\"{connection}\"" : "")}>");
        var pages = new List<string>();
        var page = new List<string>();
        var sets = new List<string>();
        while (_r.Next() && _r.Type != Brt.EndPcdSource)
        {
            switch (_r.Type)
            {
                case Brt.BeginPcdsRange:
                    var isName = (_r.U8() & 1) != 0;
                    sb.Append($"<worksheetSource{Place(isName, hasLink, sheetFirst: true)}/>");
                    break;
                case Brt.BeginPcdsConsol: sb.Append((_r.Left >= 4 ? _r.I32() : _r.Left > 0 ? _r.U8() : 1) != 0 ? "<consolidation>" : "<consolidation autoPage=\"0\">"); break;
                case Brt.BeginPcdscPage: page.Clear(); break;
                case Brt.BeginPcdscpItem: page.Add($"<pageItem name=\"{XlsXml.Attr(_r.Text())}\"/>"); break;
                case Brt.EndPcdscPage: pages.Add($"<page count=\"{page.Count}\">{string.Concat(page)}</page>"); break;
                case Brt.BeginPcdscSet:
                    var numbers = new StringBuilder();
                    for (var i = 1; i <= 4; i++)
                        if (_r.I32() is >= 0 and var item) numbers.Append($" i{i}=\"{item}\"");
                    isName = _r.U8() != 0;
                    sets.Add($"<rangeSet{numbers}{Place(isName, hasLink, sheetFirst: true)}/>");
                    break;
                case Brt.EndPcdsConsol:
                    if (pages.Count > 0) sb.Append($"<pages count=\"{pages.Count}\">").AppendJoin("", pages).Append("</pages>");
                    sb.Append($"<rangeSets count=\"{sets.Count}\">").AppendJoin("", sets).Append("</rangeSets></consolidation>");
                    break;
            }
        }
        return sb.Append("</cacheSource>").ToString();
    }

    /// <summary>An area or a name, maybe of a sheet, maybe in another file.</summary>
    private string Place(bool isName, Func<string, bool> hasLink, bool sheetFirst)
    {
        _r.Skip(1);
        var flags = _r.U8();
        var sheet = (flags & 2) != 0 && sheetFirst ? _r.TextOrNull() : null;
        var id = (flags & 1) != 0 ? _r.TextOrNull() : null;
        var place = isName ? $" name=\"{XlsXml.Attr(_r.Text())}\"" : $" ref=\"{BrtArea.Read(_r)}\"";
        return place + (sheet is { Length: > 0 } ? $" sheet=\"{XlsXml.Attr(sheet)}\"" : "") + (id is { Length: > 0 } && hasLink(id) ? $" r:id=\"{XlsXml.Attr(id)}\"" : "");
    }

    // ───────────── fields ─────────────

    private string Field()
    {
        int flags = _r.U16(), format = _r.I32(), sql = _r.I16();
        _r.Skip(8);
        var maps = _r.I32();
        var name = _r.Text();
        var caption = (flags & 8) != 0 ? _r.TextOrNull() : null;
        XlsbFormula.Place place = (flags & 0x100) != 0 ? XlsbFormula.Place.Read(_r) : default;
        var data = _r.Data;
        var isSource = (flags & 4) != 0;
        string shared = "", group = "";
        var kept = Kept.Text;
        var values = new List<string>();
        _items.Add(values);
        var pointers = new List<string?>();
        while (_r.Next() && _r.Type != Brt.EndPcdField)
        {
            switch (_r.Type)
            {
                case Brt.BeginPcdfAtbl: (shared, kept) = SharedItems(values); break;
                case Brt.BeginPcdfGroup: group = Group(values); break;
                case Brt.BeginPName: pointers.Add(Pointer()); break;
            }
        }
        if (isSource) _kept.Add(kept);
        _formula.PivotName = i => pointers.ElementAtOrDefault(i);
        var formula = place.IsEmpty ? null : _formula.ToText(data, place) ?? "0";
        return $"<cacheField name=\"{XlsXml.Attr(name)}\"{(caption is { Length: > 0 } ? $" caption=\"{XlsXml.Attr(caption)}\"" : "")}{((flags & 1) != 0 ? " serverField=\"1\"" : "")}{((flags & 2) != 0 ? " uniqueList=\"0\"" : "")} numFmtId=\"{Math.Max(0, format)}\""
            + (formula is null ? "" : $" formula=\"{XlsXml.Attr(formula)}\"") + (sql != 0 ? $" sqlType=\"{sql}\"" : "") + (isSource ? "" : " databaseField=\"0\"") + (maps > 0 ? $" mappingCount=\"{maps}\"" : "")
            + (shared.Length + group.Length == 0 ? "/>" : $">{shared}{group}</cacheField>");
    }

    private (string Xml, Kept Kept) SharedItems(List<string> values)
    {
        int flags = _r.U16(), count = _r.I32();
        double least = 0, most = 0;
        var hasLimits = (flags & 0x100) != 0;
        if (hasLimits) (least, most) = (_r.F64(), _r.F64());
        var list = Items(Brt.EndPcdfAtbl, values, out var number);
        bool Has(int bit) => (flags >> bit & 1) != 0;
        var dates = Has(2);
        var sb = new StringBuilder("<sharedItems");
        if (!Has(0)) sb.Append(" containsSemiMixedTypes=\"0\"");
        if (!Has(1)) sb.Append(" containsNonDate=\"0\"");
        if (dates) sb.Append(" containsDate=\"1\"");
        if (!Has(3)) sb.Append(" containsString=\"0\"");
        if (Has(4)) sb.Append(" containsBlank=\"1\"");
        if (Has(5)) sb.Append(" containsMixedTypes=\"1\"");
        if (Has(6)) sb.Append(" containsNumber=\"1\"");
        if (Has(7)) sb.Append(" containsInteger=\"1\"");
        if (hasLimits) sb.Append(dates ? $" minDate=\"{Date(least)}\" maxDate=\"{Date(most)}\"" : $" minValue=\"{XlsXml.Number(least)}\" maxValue=\"{XlsXml.Number(most)}\"");
        if (number > 0) sb.Append($" count=\"{number}\"");
        if (Has(9)) sb.Append(" longText=\"1\"");
        var xml = number > 0 ? sb.Append('>').Append(list).Append("</sharedItems>").ToString() : sb.Append("/>").ToString();
        // a record with a value of another kind is written in the longer form
        return (xml, count > 0 ? Kept.Shared : Has(6) ? Kept.Number : dates ? Kept.Date : Kept.Text);
    }

    private string Group(List<string> values)
    {
        int parent = _r.I32(), of = _r.I32();
        string range = "", discrete = "", items = "";
        while (_r.Next() && _r.Type != Brt.EndPcdfGroup)
        {
            switch (_r.Type)
            {
                case Brt.BeginPcdfgRange:
                    int by = _r.U8(), flags = _r.U8();
                    double from = _r.F64(), to = _r.F64(), step = _r.F64();
                    var sb = new StringBuilder("<rangePr");
                    if ((flags & 1) == 0) sb.Append(" autoStart=\"0\"");
                    if ((flags & 2) == 0) sb.Append(" autoEnd=\"0\"");
                    if (by is > 0 and < 8) sb.Append($" groupBy=\"{Intervals[by]}\"");
                    sb.Append((flags & 4) != 0 ? $" startDate=\"{Date(from)}\" endDate=\"{Date(to)}\"" : $" startNum=\"{XlsXml.Number(from)}\" endNum=\"{XlsXml.Number(to)}\"");
                    if (step != 1) sb.Append($" groupInterval=\"{XlsXml.Number(step)}\"");
                    range = sb.Append("/>").ToString();
                    break;
                case Brt.BeginPcdfgDiscrete:
                    var list = Items(Brt.EndPcdfgDiscrete, [], out var count);
                    discrete = $"<discretePr count=\"{count}\">{list}</discretePr>";
                    break;
                case Brt.BeginPcdfgItems:
                    list = Items(Brt.EndPcdfgItems, values, out count);
                    items = $"<groupItems count=\"{count}\">{list}</groupItems>";
                    break;
            }
        }
        var body = range + discrete + items;
        return $"<fieldGroup{(parent >= 0 ? $" par=\"{parent}\"" : "")}{(of >= 0 ? $" base=\"{of}\"" : "")}{(body.Length == 0 ? "/>" : $">{body}</fieldGroup>")}";
    }

    // ───────────── values ─────────────

    private string Date(double serial)
    {
        // the first two months of 1900 have a day too many in the way Excel counts
        if (_book.Date1904) serial += 1462;
        return serial is > -600000 and < 2958466 ? DateTime.FromOADate(serial).ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture) : "1900-01-01T00:00:00";
    }

    private static string DateParts(BrtReader r)
    {
        int year = r.U16(), month = r.U16(), day = r.U8(), hour = r.U8(), minute = r.U8(), second = r.U8();
        return $"{year:0000}-{month:00}-{day:00}T{hour:00}:{minute:00}:{second:00}";
    }

    /// <summary>All values up to the closing record: one by one, or many of a kind in one record.</summary>
    private string Items(int end, List<string> values, out int count)
    {
        var sb = new StringBuilder();
        count = 0;
        while (_r.Next() && _r.Type != end)
        {
            if (_r.Type == Brt.BeginPcdiRun)
            {
                int kind = _r.U16(), number = _r.I32();
                for (var i = 0; i < number; i++)
                {
                    var (tag, value) = kind switch
                    {
                        1 => ("n", XlsXml.Number(_r.F64())), 2 => ("s", _r.Text()), 0x10 => ("e", XlsbFormula.Error(_r.U8())), 0x20 => ("d", DateParts(_r)), _ => throw new InvalidDataException("Unknown values in a pivot cache."),
                    };
                    values.Add(value);
                    sb.Append($"<{tag} v=\"{XlsXml.Attr(value)}\"/>");
                    count++;
                }
                continue;
            }
            if (Item(_r) is not { } one) continue;
            values.Add(one.Value);
            sb.Append(one.Xml);
            count++;
        }
        return sb.ToString();
    }

    /// <summary>One value in a record of its own; the kinds from 27 on say in addition whether it is still in the source or calculated.</summary>
    private static (string Xml, string Value)? Item(BrtReader r)
    {
        var type = r.Type;
        if (type is < Brt.PcdiMissing or > Brt.PcdiaDatetime) return null;
        var more = type >= Brt.PcdiaMissing;
        var (tag, value) = (more ? type - Brt.PcdiaMissing + Brt.PcdiMissing : type) switch
        {
            Brt.PcdiMissing => ("m", ""),
            Brt.PcdiNumber => ("n", XlsXml.Number(r.F64())),
            Brt.PcdiBoolean => ("b", r.U8() != 0 ? "1" : "0"),
            Brt.PcdiError => ("e", XlsbFormula.Error(r.U8())),
            Brt.PcdiString => ("s", r.Text()),
            Brt.PcdiDatetime => ("d", DateParts(r)),
            _ => ("x", r.I32().ToString(CultureInfo.InvariantCulture)),
        };
        var extra = "";
        if (more)
        {
            var flags = r.U16();
            var caption = (flags & 4) != 0 ? r.TextOrNull() : null;
            extra = ((flags & 1) != 0 ? " u=\"1\"" : "") + ((flags & 2) != 0 ? " f=\"1\"" : "") + (caption is { Length: > 0 } ? $" c=\"{XlsXml.Attr(caption)}\"" : "");
        }
        return ($"<{tag}{(tag == "m" ? "" : $" v=\"{XlsXml.Attr(value)}\"")}{extra}/>", value);
    }

    // ───────────── formulas of the user ─────────────

    /// <summary>What a formula of a calculated field or item points to: a field, or values of a field.</summary>
    private string? Pointer()
    {
        var field = _r.I32();
        var text = field >= 0 && field < _names.Count ? Quoted(_names[field]) : null;
        while (_r.Next() && _r.Type != Brt.EndPName)
        {
            if (_r.Type != Brt.BeginPnPair) continue;
            var flags = _r.U8();
            int of = _r.I32(), item = _r.I32();
            if (of < 0 || of >= _names.Count) return null;
            if ((flags & 1) == 0)
            {
                if (of >= _items.Count || item < 0 || item >= _items[of].Count) return null;
                text = _names.Count(n => n.Length > 0) > 0 ? $"{Quoted(_names[of])}[{Quoted(_items[of][item])}]" : null;
            }
            else text = $"{Quoted(_names[of])}[{((flags & 2) != 0 ? item.ToString("+0;-0;+0", CultureInfo.InvariantCulture) : (item + 1).ToString(CultureInfo.InvariantCulture))}]";
        }
        return text;
    }

    private static string Quoted(string name)
    {
        var plain = name.Length > 0 && (char.IsLetter(name[0]) || name[0] == '_') && name.All(static c => char.IsLetterOrDigit(c) || c is '_' or '.');
        return plain ? name : "'" + name.Replace("'", "''") + "'";
    }

    private string CalculatedItem()
    {
        _r.Skip(4);
        var place = XlsbFormula.Place.Read(_r);
        var pointers = new List<string?>();
        var area = "";
        while (_r.Next() && _r.Type != Brt.EndPcdCalcItem)
        {
            if (_r.Type == Brt.BeginPRule) area = XlsbPivotTable.Area(_r);
            else if (_r.Type == Brt.BeginPName) pointers.Add(Pointer());
        }
        _formula.PivotName = i => pointers.ElementAtOrDefault(i);
        return _formula.ToText(_r.Data, place) is { } formula ? $"<calculatedItem formula=\"{XlsXml.Attr(formula)}\">{area}</calculatedItem>" : "";
    }

    // ───────────── records ─────────────

    public ReadOnlyMemory<byte> RecordsXml(byte[] data)
    {
        var r = new BrtReader(data);
        var to = new Utf8Xml();
        var count = 0;
        var body = new Utf8Xml();
        var open = false;
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.PcrRecord:
                    Close();
                    body.Raw("<r>"u8);
                    foreach (var kept in _kept)
                    {
                        switch (kept)
                        {
                            case Kept.Shared: body.Raw("<x v=\""u8).Int(r.I32()).Raw("\"/>"u8); break;
                            case Kept.Number: body.Raw("<n v=\""u8).Number(r.F64()).Raw("\"/>"u8); break;
                            case Kept.Date: body.Raw("<d v=\""u8).Raw(DateParts(r)).Raw("\"/>"u8); break;
                            default: body.Raw("<s v=\""u8).Raw(XlsXml.Attr(r.Text())).Raw("\"/>"u8); break;
                        }
                    }
                    body.Raw("</r>"u8);
                    count++;
                    break;
                // values of every kind, one record each
                case Brt.PcrRecordDt:
                    Close();
                    body.Raw("<r>"u8);
                    open = true;
                    count++;
                    break;
                case >= Brt.PcdiMissing and <= Brt.PcdiaDatetime when open: body.Raw(Item(r)!.Value.Xml); break;
            }
        }
        Close();
        return to.Raw($"{Utf8Xml.Head}<pivotCacheRecords {Ns} count=\"").Int(count).Raw("\">"u8).Raw(body.Written.Span).Raw("</pivotCacheRecords>"u8).Written;

        void Close()
        {
            if (open) body.Raw("</r>"u8);
            open = false;
        }
    }
}
