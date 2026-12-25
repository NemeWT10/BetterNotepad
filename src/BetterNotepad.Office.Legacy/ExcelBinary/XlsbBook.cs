using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>A sheet as the workbook lists it; <paramref name="Part"/> is null for one that is not carried over (macros).</summary>
internal sealed record XlsbSheetInfo(string Name, string Rel, int Id, int State, string? Part);

/// <summary>What a formula can point to outside its own sheet: this workbook, another file, or functions of an add-in.</summary>
internal sealed class XlsbLink
{
    public bool Self;

    /// <summary>The number formulas give another file, counted from 1; 0 for anything else.</summary>
    public int Number;

    public string? Part;
    public readonly List<string> Sheets = [], Names = [];
}

/// <summary>A defined name. The placeholders of functions that came after 2007 are among them.</summary>
internal sealed record XlsbName(string Text, int Flags, int Sheet, XlsbFormula.Place Formula, string? Comment)
{
    public bool Hidden => (Flags & 1) != 0;

    /// <summary>A function, a command or something in Visual Basic.</summary>
    public bool IsFunction => (Flags & 0x0E) != 0;
}

/// <summary>The part of an .xlsb that belongs to all sheets: their list, names, links to other files, and what formulas need to know of the tables.</summary>
internal sealed class XlsbBook
{
    private readonly byte[] _data;
    private readonly string _part;
    private readonly OfficePackage _from;
    private readonly Dictionary<int, (string Name, string[] Columns)> _tables = [];
    private readonly List<(int Link, int First, int Last)> _refs = [];
    private readonly List<XlsbLink> _links = [];
    private readonly List<string> _addInNames = [];

    public readonly List<XlsbSheetInfo> Sheets = [];
    public readonly List<XlsbName> Names = [];

    /// <summary>Pivot caches: their number and link.</summary>
    public readonly List<(int Id, string Rel)> PivotCaches = [];

    /// <summary>Links to the caches of slicers of pivot tables, of slicers of tables, and of timelines.</summary>
    public readonly List<string> SlicerCaches = [], TableSlicerCaches = [], TimelineCaches = [];

    public bool Date1904 { get; private set; }

    /// <param name="kept">Whether a part goes into the new file.</param>
    public XlsbBook(OfficePackage from, string part, Func<Relationship, bool> kept)
    {
        (_from, _part, _data) = (from, part, from.ReadBytes(part));
        var r = new BrtReader(_data);
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.WbProp: Date1904 = (r.I32() & 1) != 0; break;
                case Brt.BundleSh:
                    int state = r.I32(), id = r.I32();
                    string rel = r.Text(), name = r.Text();
                    Sheets.Add(new XlsbSheetInfo(name, rel, id, state, from.RelById(part, rel) is { External: false } l && kept(l) ? l.Target : null));
                    break;
                case Brt.SupSelf or Brt.SupSame: _links.Add(new XlsbLink { Self = true }); break;
                case Brt.SupBookSrc:
                    _links.Add(new XlsbLink { Number = _links.Count(static l => l.Number > 0) + 1, Part = from.RelById(part, r.Text())?.Target });
                    break;
                case Brt.SupAddin: _links.Add(new XlsbLink()); break;
                case Brt.PlaceholderName when _links.Count > 0: _links[^1].Names.Add(r.Text()); break;
                case Brt.ExternSheet:
                    for (var n = r.I32(); n > 0; n--) _refs.Add((r.I32(), r.I32(), r.I32()));
                    break;
                case Brt.Name: ReadName(r); break;
                case Brt.BeginPivotCacheId: PivotCaches.Add((r.I32(), r.Text())); break;
                case Brt.BeginSlicerCacheId: SlicerCaches.Add(r.NewLink()); break;
                case Brt.TableSlicerCacheId: TableSlicerCaches.Add(r.NewLink()); break;
                case Brt.BeginTimelineCacheId: TimelineCaches.Add(r.NewLink()); break;
            }
        }
        foreach (var link in _links)
            if (link.Part is not null && from.Exists(link.Part)) XlsbExternal.ReadNames(from.ReadBytes(link.Part), link);
        foreach (var sheet in Sheets)
            foreach (var table in from.RelsOf(sheet.Part ?? ""))
                if (sheet.Part is not null && table is { External: false, Kind: "table" } && from.Exists(table.Target)) ReadTable(from.ReadBytes(table.Target));
    }

    private void ReadName(BrtReader r)
    {
        var flags = r.I32();
        r.Skip(1);
        var sheet = r.I32();
        var text = r.Text();
        var place = XlsbFormula.Place.Read(r);
        Names.Add(new XlsbName((flags & 0x20) != 0 && !text.StartsWith("_xlnm.", StringComparison.Ordinal) ? "_xlnm." + text : text, flags, sheet, place, r.Left >= 4 ? r.TextOrNull() : null));
    }

    private void ReadTable(byte[] data)
    {
        var r = new BrtReader(data);
        var (id, name) = (0, "");
        var columns = new List<string>();
        while (r.Next())
        {
            if (r.Type == Brt.BeginList)
            {
                r.Skip(20);
                id = r.I32();
                r.Skip(12 + 7 * 4);
                var own = r.TextOrNull();
                name = r.TextOrNull() ?? own ?? "";
            }
            else if (r.Type == Brt.BeginListCol)
            {
                r.Skip(24);
                var own = r.TextOrNull();
                columns.Add(r.TextOrNull() ?? own ?? "");
            }
        }
        _tables[id] = (name, [.. columns]);
    }

    // ───────────── what formulas ask ─────────────

    /// <summary>The sheets a reference goes to, ready to stand in front of it ("'My sheet'!"); null when they are gone or out of reach.</summary>
    public string? SheetPrefix(int index)
    {
        if (index >= _refs.Count) return null;
        var (linkIndex, first, last) = _refs[index];
        if ((uint)linkIndex >= (uint)_links.Count || first < 0 || last < 0) return null;
        var link = _links[linkIndex];
        string? Name(int i) => link.Self ? i < Sheets.Count && Sheets[i].Part is not null ? Sheets[i].Name : null : i < link.Sheets.Count ? link.Sheets[i] : null;
        if (Name(first) is not { } a || Name(last) is not { } b || (!link.Self && link.Number == 0)) return null;
        return Prefix(link.Self ? "" : $"[{link.Number.ToString(CultureInfo.InvariantCulture)}]", a, b);
    }

    private static string Prefix(string file, string first, string last)
    {
        var text = file + (first == last ? first : first + ":" + last);
        return XlsBook.NeedsQuotes(first) || XlsBook.NeedsQuotes(last) ? "'" + text.Replace("'", "''") + "'!" : text + "!";
    }

    /// <summary>Whether a reference leaves this workbook.</summary>
    public bool IsOutside(int index) => index < _refs.Count && (uint)_refs[index].Link < (uint)_links.Count && !_links[_refs[index].Link].Self;

    /// <summary>A name in a formula, counted from 1.</summary>
    public string? NameOf(int number) => number < 1 || number > Names.Count ? null
        : Names[number - 1].Text switch
        {
            // Excel 2010 added these without the mark new functions have
            "_xlfn.ISO.CEILING" or "_xlfn.NETWORKDAYS.INTL" or "_xlfn.WORKDAY.INTL" => Names[number - 1].Text[6..],
            var name => name,
        };

    /// <summary>A name from an add-in, another workbook, or a sheet of this one.</summary>
    public string? LinkedNameOf(int index, int number)
    {
        if (index >= _refs.Count || (uint)_refs[index].Link >= (uint)_links.Count) return null;
        var link = _links[_refs[index].Link];
        if (link.Self)
        {
            if (NameOf(number) is not { } own) return null;
            var sheet = Names[number - 1].Sheet;
            return (SheetPrefix(index) ?? (sheet >= 0 && sheet < Sheets.Count ? Prefix("", Sheets[sheet].Name, Sheets[sheet].Name) : "")) + own;
        }
        if (number < 1 || number > link.Names.Count) return null;
        var name = link.Names[number - 1];
        return link.Number == 0 ? name : (SheetPrefix(index) ?? $"[{link.Number.ToString(CultureInfo.InvariantCulture)}]!") + name;
    }

    private static readonly (int Bit, string Name)[] TableParts = [(1, "#All"), (2, "#Headers"), (4, "#Data"), (8, "#Totals"), (16, "#This Row")];

    /// <summary>A part of a table: "Table1[[#Headers],[Name]]".</summary>
    public string? TableReference(int flags, int table, int first, int last)
    {
        // a table of another workbook has its name behind the formula, and nothing to calculate with
        if ((flags & 0x3000) != 0 || !_tables.TryGetValue(table, out var t)) return null;
        int columns = flags & 3, rows = flags >> 2 & 31;
        if (columns > 0 && (first >= t.Columns.Length || last >= t.Columns.Length)) return null;
        var parts = new List<string>();
        foreach (var (bit, name) in TableParts)
            if ((rows & bit) != 0) parts.Add(name);
        if (parts.Count == 0 && columns < 2) return columns == 0 ? t.Name + "[]" : $"{t.Name}[{Escape(t.Columns[first])}]";
        if (parts.Count == 1 && columns == 0) return $"{t.Name}[{parts[0]}]";
        var comma = (flags & 0x100) != 0 ? ", " : ",";
        var space = (flags & 0x80) != 0 ? " " : "";
        var sb = new StringBuilder(t.Name).Append('[').Append(space).AppendJoin(comma, parts.Select(static p => "[" + p + "]"));
        if (columns > 0 && parts.Count > 0) sb.Append(comma);
        if (columns > 0) sb.Append('[').Append(Escape(t.Columns[first])).Append(']');
        if (columns > 1) sb.Append(":[").Append(Escape(t.Columns[last])).Append(']');
        return sb.Append(space).Append(']').ToString();
    }

    private static string Escape(string column)
    {
        if (column.AsSpan().IndexOfAny("[]#'") < 0) return column;
        var sb = new StringBuilder();
        foreach (var c in column)
        {
            if (c is '[' or ']' or '#' or '\'') sb.Append('\'');
            sb.Append(c);
        }
        return sb.ToString();
    }

    // ───────────── the new part ─────────────

    private const string Ns = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    /// <param name="hasLink">Whether the new part has the link with this id.</param>
    public string ToXml(Func<string, bool> hasLink)
    {
        // sheets that stay behind move the numbers of the others
        var numbers = new int[Sheets.Count];
        var count = 0;
        for (var i = 0; i < numbers.Length; i++) numbers[i] = Sheets[i].Part is null ? -1 : count++;
        if (count == 0) throw new InvalidDataException("The workbook has no sheets.");
        string sharing = "", properties = "<workbookPr/>", protection = "", calculation = "";
        var views = new StringBuilder();
        var r = new BrtReader(_data);
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.FileSharing or Brt.FileSharingIso: sharing = Sharing(r) ?? sharing; break;
                case Brt.WbProp: properties = Properties(r); break;
                case Brt.BookProtection when protection.Length == 0:
                    int password = r.U16(), revisions = r.U16(), locks = r.U16();
                    if (locks != 0) protection = $"<workbookProtection{Password("workbookPassword", password)}{Password("revisionsPassword", revisions)}{Locks(locks)}/>";
                    break;
                case Brt.BookProtectionIso:
                    int spins = r.I32(), revisionSpins = r.I32(), what = r.U16();
                    var own = Hash(r, "workbook", spins);
                    var ofRevisions = r.Left > 0 ? Hash(r, "revisions", revisionSpins) : "";
                    if (what != 0) protection = $"<workbookProtection{own}{ofRevisions}{Locks(what)}/>";
                    break;
                case Brt.BookView: views.Append(View(r, numbers)); break;
                case Brt.CalcProp: calculation = Calculation(r); break;
            }
        }
        var sb = new StringBuilder(Utf8Xml.Head + $"<workbook {Ns}>").Append(sharing).Append(properties).Append(protection);
        if (views.Length > 0) sb.Append("<bookViews>").Append(views).Append("</bookViews>");
        sb.Append("<sheets>");
        foreach (var s in Sheets)
            if (s.Part is not null) sb.Append($"<sheet name=\"{XlsXml.Attr(s.Name)}\" sheetId=\"{s.Id}\"{(s.State switch { 1 => " state=\"hidden\"", 2 => " state=\"veryHidden\"", _ => "" })} r:id=\"{XlsXml.Attr(s.Rel)}\"/>");
        sb.Append("</sheets>");
        var links = _links.Where(l => l.Number > 0 && l.Part is not null).ToList();
        if (links.Count > 0) sb.Append("<externalReferences>").AppendJoin("", links.Select(l => $"<externalReference r:id=\"{XlsXml.Attr(_from.RelsOf(_part).First(x => x.Target == l.Part).Id)}\"/>")).Append("</externalReferences>");
        WriteNames(sb, numbers);
        sb.Append(calculation);
        if (PivotCaches.Where(p => hasLink(p.Rel)).ToList() is { Count: > 0 } caches) sb.Append("<pivotCaches>").AppendJoin("", caches.Select(p => $"<pivotCache cacheId=\"{p.Id}\" r:id=\"{XlsXml.Attr(p.Rel)}\"/>")).Append("</pivotCaches>");
        var more = Caches("{BBE1A952-AA13-448e-AADC-164F8A28A991}", "x14:slicerCaches", "x14:slicerCache", SlicerCaches.FindAll(l => hasLink(l)))
            + Caches("{46BE6895-7355-4a93-B00E-2C351335B9C9}", "x15:slicerCaches", "x14:slicerCache", TableSlicerCaches.FindAll(l => hasLink(l)))
            + Caches("{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}", "x15:timelineCacheRefs", "x15:timelineCacheRef", TimelineCaches.FindAll(l => hasLink(l)));
        if (more.Length > 0) sb.Append("<extLst>").Append(more).Append("</extLst>");
        return sb.Append("</workbook>").ToString();
    }

    private static string Caches(string uri, string list, string item, List<string> rels) => rels.Count == 0 ? ""
        : $"<ext uri=\"{uri}\" xmlns:x14=\"{XlsbSheet.Ns14}\" xmlns:x15=\"{XlsbSheet.Ns15}\"><{list}>{string.Concat(rels.Select(id => $"<{item} r:id=\"{XlsXml.Attr(id)}\"/>"))}</{list}></ext>";

    private void WriteNames(StringBuilder sb, int[] numbers)
    {
        var formula = new XlsbFormula(this);
        var known = new SortedDictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var n in Names)
        {
            // what stands for a function without being defined here, and macros
            if (n.IsFunction || n.Text.Length == 0 || n.Text.StartsWith("_xlfn.", StringComparison.Ordinal) || n.Text.StartsWith("_xlpm.", StringComparison.Ordinal) || n.Text.StartsWith("_xlnm.Auto_", StringComparison.OrdinalIgnoreCase)) continue;
            if (n.Sheet >= 0 && (n.Sheet >= numbers.Length || numbers[n.Sheet] < 0)) continue;
            if (formula.ToText(_data, n.Formula) is not { Length: > 0 } text) continue;
            var hidden = n.Hidden ? " hidden=\"1\"" : "";
            var comment = n.Comment is { Length: > 0 } c ? $" comment=\"{XlsXml.Attr(c)}\"" : "";
            known.TryAdd(n.Text + "\0" + n.Sheet, $"<definedName name=\"{XlsXml.Attr(n.Text)}\"{comment}{(n.Sheet >= 0 ? $" localSheetId=\"{numbers[n.Sheet]}\"" : "")}{hidden}>{XlsXml.Text(text)}</definedName>");
        }
        if (known.Count > 0) sb.Append("<definedNames>").AppendJoin("", known.Values).Append("</definedNames>");
    }

    /// <summary>"Recommend read-only" and the password for writing.</summary>
    private static string? Sharing(BrtReader r)
    {
        var spins = r.Type == Brt.FileSharingIso ? r.I32() : 0;
        var readOnly = r.U16() != 0;
        var hash = r.Type == Brt.FileSharingIso ? Hash(r, "", spins) : Password("reservationPassword", r.U16());
        var user = r.TextOrNull();
        if (!readOnly && hash.Length == 0) return null;
        return $"<fileSharing{(readOnly ? " readOnlyRecommended=\"1\"" : "")}{(user is { Length: > 0 } ? $" userName=\"{XlsXml.Attr(user)}\"" : "")}{hash}/>";
    }

    public static string Password(string name, int hash) => hash == 0 ? "" : $" {name}=\"{hash:X4}\"";

    /// <summary>The hash of a password as Excel 2013 and later keep it.</summary>
    public static string Hash(BrtReader r, string prefix, int spins)
    {
        var hash = r.Bytes(r.I32()).ToArray();
        var salt = r.Bytes(r.I32()).ToArray();
        var algorithm = r.TextOrNull();
        if (hash.Length == 0 || string.IsNullOrEmpty(algorithm)) return "";
        string Name(string s) => prefix.Length == 0 ? char.ToLowerInvariant(s[0]) + s[1..] : prefix + s;
        return $" {Name("AlgorithmName")}=\"{XlsXml.Attr(algorithm)}\" {Name("HashValue")}=\"{Convert.ToBase64String(hash)}\" {Name("SaltValue")}=\"{Convert.ToBase64String(salt)}\" {Name("SpinCount")}=\"{spins}\"";
    }

    private static string Locks(int flags) => ((flags & 1) != 0 ? " lockStructure=\"1\"" : "") + ((flags & 2) != 0 ? " lockWindows=\"1\"" : "") + ((flags & 4) != 0 ? " lockRevision=\"1\"" : "");

    private static string Properties(BrtReader r)
    {
        int flags = r.I32(), theme = r.I32();
        var code = r.TextOrNull();
        var sb = new StringBuilder("<workbookPr");
        if ((flags & 1) != 0) sb.Append(" date1904=\"1\"");
        if ((flags >> 13 & 3) is > 0 and var objects) sb.Append(objects == 1 ? " showObjects=\"placeholders\"" : " showObjects=\"none\"");
        if ((flags & 4) != 0) sb.Append(" showBorderUnselectedTables=\"0\"");
        if ((flags & 8) != 0) sb.Append(" filterPrivacy=\"1\"");
        if ((flags & 0x20) == 0) sb.Append(" showInkAnnotation=\"0\"");
        if ((flags & 0x40) != 0) sb.Append(" backupFile=\"1\"");
        if ((flags & 0x80) != 0) sb.Append(" saveExternalLinkValues=\"0\"");
        if ((flags >> 8 & 3) is > 0 and var links) sb.Append(links == 1 ? " updateLinks=\"never\"" : " updateLinks=\"always\"");
        if (code is { Length: > 0 }) sb.Append($" codeName=\"{XlsXml.Attr(code)}\"");
        if ((flags & 0x400) != 0) sb.Append(" hidePivotFieldList=\"1\"");
        if ((flags & 0x10000) == 0) sb.Append(" autoCompressPictures=\"0\"");
        if (theme > 0) sb.Append($" defaultThemeVersion=\"{theme}\"");
        return sb.Append("/>").ToString();
    }

    private static string View(BrtReader r, int[] numbers)
    {
        int x = r.I32(), y = r.I32(), width = r.I32(), height = r.I32(), ratio = r.I32(), first = r.I32(), active = r.I32(), flags = r.U8();
        var sb = new StringBuilder("<workbookView");
        if ((flags & 2) != 0) sb.Append(" visibility=\"veryHidden\"");
        else if ((flags & 1) != 0) sb.Append(" visibility=\"hidden\"");
        if ((flags & 4) != 0) sb.Append(" minimized=\"1\"");
        if ((flags & 8) == 0) sb.Append(" showHorizontalScroll=\"0\"");
        if ((flags & 0x10) == 0) sb.Append(" showVerticalScroll=\"0\"");
        if ((flags & 0x20) == 0) sb.Append(" showSheetTabs=\"0\"");
        sb.Append($" xWindow=\"{x}\" yWindow=\"{y}\" windowWidth=\"{Math.Max(0, width)}\" windowHeight=\"{Math.Max(0, height)}\"");
        if (ratio is >= 0 and <= 1000 and not 600) sb.Append($" tabRatio=\"{ratio}\"");
        int Number(int sheet) => (uint)sheet < (uint)numbers.Length ? Math.Max(0, numbers[sheet]) : 0;
        if (Number(first) is > 0 and var f) sb.Append($" firstSheet=\"{f}\"");
        if (Number(active) is > 0 and var a) sb.Append($" activeTab=\"{a}\"");
        if ((flags & 0x40) == 0) sb.Append(" autoFilterDateGrouping=\"0\"");
        return sb.Append("/>").ToString();
    }

    private static string Calculation(BrtReader r)
    {
        int id = r.I32(), mode = r.I32(), count = r.I32();
        var delta = r.F64();
        int threads = r.I32(), flags = r.U16();
        var sb = new StringBuilder($"<calcPr calcId=\"{Math.Max(0, id)}\"");
        if (mode is 0 or 2) sb.Append(mode == 0 ? " calcMode=\"manual\"" : " calcMode=\"autoNoTable\"");
        if ((flags & 1) != 0) sb.Append(" fullCalcOnLoad=\"1\"");
        if ((flags & 2) == 0) sb.Append(" refMode=\"R1C1\"");
        if ((flags & 4) != 0) sb.Append(" iterate=\"1\"");
        if (count is >= 0 and <= 32767 and not 100) sb.Append($" iterateCount=\"{count}\"");
        if (delta >= 0 && Math.Abs(delta - 0.001) > 1e-12 && double.IsFinite(delta)) sb.Append($" iterateDelta=\"{XlsXml.Number(delta)}\"");
        if ((flags & 8) == 0) sb.Append(" fullPrecision=\"0\"");
        if ((flags & 0x10) != 0) sb.Append(" calcCompleted=\"0\"");
        if ((flags & 0x20) == 0) sb.Append(" calcOnSave=\"0\"");
        if ((flags & 0x40) == 0) sb.Append(" concurrentCalc=\"0\"");
        if ((flags & 0x80) != 0 && threads > 0) sb.Append($" concurrentManualCount=\"{threads}\"");
        return sb.Append("/>").ToString();
    }
}
