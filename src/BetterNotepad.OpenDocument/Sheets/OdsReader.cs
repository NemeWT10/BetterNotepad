using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>Turns a spreadsheet (.ods, .ots, .fods) into an .xlsx package.</summary>
internal sealed partial class OdsReader
{
    internal const string Main = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    /// <summary>Rows and cells written because of a repetition: more than this is no workbook but a trap.</summary>
    private const long MaxRepeated = 40_000_000;

    private readonly OdfDocument _document;
    private readonly ForeignOptions _options;
    private readonly List<(XElem Table, string Name, int Rows)> _sheets = [];
    private readonly Dictionary<string, string> _renamed = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<(string File, List<(string Name, XElem Table, int Rows)> Sheets)> _files = [];
    private readonly List<(string Name, int Sheet, string Formula, bool Hidden)> _names = [];
    private readonly Dictionary<string, IReadOnlyList<XElem>> _maps = new(StringComparer.Ordinal);
    private long _spent;
    private DateTime _epoch = new(1899, 12, 30);

    private OdsReader(OdfPackage package, ForeignOptions options, OdfLosses losses)
    {
        (_document, _options, Losses) = (package.Document, options, losses);
        Rows = (_document.Body?.Name == "office:spreadsheet" ? package.Rows : null) ?? throw new ForeignException(ForeignProblem.Damaged, "The spreadsheet has no sheets.");
        Styles = new OdfStyles(_document);
        CellStyles = new OdsStyleReader(Styles);
        Digit = OdsDigits.Of(CellStyles.NormalFont.Name, CellStyles.NormalFont.Size);
        Formulas = new OdsFormulaReader(BookOf, n => _renamed.GetValueOrDefault(n, n), n => SheetIndex(n) >= 0);
        Pictures = new OdfPictures(Package, "xl/media/");
        Shapes = new OdfShapes(_document, Styles, Pictures, losses);
    }

    public OfficePackage Package { get; } = OfficePackage.CreateEmpty();
    public OdsRows Rows { get; }
    public OdfStyles Styles { get; }
    public OdsStyleReader CellStyles { get; }
    public OdsStrings Strings { get; } = new();
    public OdsFormulaReader Formulas { get; }
    public OdfPictures Pictures { get; }
    public OdfShapes Shapes { get; }
    public OdfLosses Losses { get; }

    /// <summary>How wide a digit of the normal font is, in pixels.</summary>
    public int Digit { get; }

    public bool Date1904 { get; private set; }

    /// <summary>Days every length of time in the file has too many.</summary>
    public int TimeOffset { get; private set; }

    public XElem Body => _document.Body!;

    public static byte[] Read(OdfPackage package, ForeignOptions options, OdfLosses losses) => new OdsReader(package, options, losses).Run();

    /// <summary>What a repeated row costs is counted, so that a small file cannot ask for terabytes.</summary>
    public void Spend(long count)
    {
        _spent += count;
        if (_spent > MaxRepeated) throw new InvalidDataException("The document is damaged: it asks for more cells than any program can hold.");
    }

    /// <summary>A piece of the rows as a tree of its own.</summary>
    public OdfXml Fragment(int from, int to) => OdfXml.Parse($"<piece{OdfXml.AllNamespaces}>{Encoding.UTF8.GetString(Rows.Data, from, to - from)}</piece>");

    // ───────────── the workbook ─────────────

    private byte[] Run()
    {
        Settings();
        FindSheets();
        FindMaps();
        if (_sheets.Count == 0) throw new ForeignException(ForeignProblem.Damaged, "The spreadsheet has no sheets.");
        const string part = "xl/workbook.xml";
        Package.AddRel("", "officeDocument", part);
        var views = new OdsViews(_document);
        var readers = _sheets.Select((s, i) => new OdsSheetReader(this, s.Table, s.Name, i)).ToList();
        Watch(readers);
        var list = new StringBuilder();
        for (var i = 0; i < readers.Count; i++)
        {
            var (from, to) = Rows.Tables[_sheets[i].Rows];
            readers[i].Walk(from, to);
        }
        Names();
        DatabaseRanges(readers);
        var visible = -1;
        for (var i = 0; i < readers.Count; i++)
        {
            var sheet = $"xl/worksheets/sheet{i + 1}.xml";
            var id = Package.AddRel(part, "worksheet", sheet);
            Package.SetPieces(sheet, readers[i].Finish(sheet, views), Main + "worksheet+xml");
            if (!readers[i].IsHidden && visible < 0) visible = i;
            list.Append($"<sheet name=\"{XmlText.Attr(readers[i].Name)}\" sheetId=\"{i + 1}\"{(readers[i].IsHidden ? " state=\"hidden\"" : "")} r:id=\"{id}\"/>");
        }
        var active = readers.FindIndex(r => r.Name == _renamed.GetValueOrDefault(views.Active ?? "", views.Active ?? ""));
        if (active < 0 || readers[active].IsHidden) active = Math.Max(0, visible);
        // a workbook has one sheet to show at least
        if (visible < 0) list.Replace(" state=\"hidden\"", "", 0, list.ToString().IndexOf("/>", StringComparison.Ordinal));

        var externals = Externals(part);
        var names = new StringBuilder();
        foreach (var (name, sheet, formula, hidden) in _names.OrderBy(static n => n.Name, StringComparer.OrdinalIgnoreCase).ThenBy(static n => n.Sheet))
            names.Append($"<definedName name=\"{XmlText.Attr(name)}\"{(sheet >= 0 ? $" localSheetId=\"{sheet}\"" : "")}{(hidden ? " hidden=\"1\"" : "")}>{XmlText.Content(formula)}</definedName>");
        var protect = Body["table:structure-protected"] == "true" ? $"<workbookProtection{OdsPassword.Attributes(Body, "workbook")} lockStructure=\"1\"/>" : "";
        Package.SetText(part, $"{Utf8Xml.Head}<workbook xmlns=\"{Namespaces.X}\" xmlns:r=\"{Namespaces.R}\"><workbookPr{(Date1904 ? " date1904=\"1\"" : "")}/>{protect}"
            + $"<bookViews><workbookView xWindow=\"0\" yWindow=\"0\" windowWidth=\"28800\" windowHeight=\"15000\"{(active > 0 ? $" activeTab=\"{active}\"" : "")}{(views.HasTabs ? "" : " showSheetTabs=\"0\"")}/></bookViews><sheets>{list}</sheets>"
            + $"{externals}{(names.Length > 0 ? $"<definedNames>{names}</definedNames>" : "")}<calcPr calcId=\"191029\"{_calculation}/></workbook>", Main + "sheet.main+xml");
        Package.SetPart("xl/sharedStrings.xml", Strings.ToXml(), Main + "sharedStrings+xml");
        Package.AddRel(part, "sharedStrings", "xl/sharedStrings.xml");
        Package.SetText("xl/styles.xml", CellStyles.ToXml(), Main + "styles+xml");
        Package.AddRel(part, "styles", "xl/styles.xml");
        OdfMeta.Read(_document, Package);
        OdfKept.Read(_document.Package, Package);
        if (OdfKept.HasMacros(_document.Package)) Losses.Add(LossKind.Macros);
        return WithPivots(Package.ToBytes());
    }

    private string _calculation = "";

    private void Settings()
    {
        if (Body.Child("table:tracked-changes") is not null) Losses.Add(LossKind.TrackedChanges);
        if (Body.Child("table:dde-links") is { } dde) Losses.Add(LossKind.Connections, dde.Children.Count);
        if (Body.Child("table:calculation-settings") is not { } settings) return;
        if (settings.Child("table:null-date")?["table:date-value"] is { } date && OdfUnits.Date(date) is { } epoch)
        {
            _epoch = epoch.Date;
            Date1904 = _epoch == new DateTime(1904, 1, 1);
            // Excel counts lengths of time from 1900 even here
            if (Date1904 && _document.MetaRoot.Child("office:meta")?.Child("meta:generator")?.Text.Contains("Microsoft", StringComparison.Ordinal) == true) TimeOffset = 1462;
        }
        if (settings.Child("table:iteration") is { } i && i["table:status"] == "enable")
            _calculation += $" iterate=\"1\" iterateCount=\"{Math.Clamp(i.Int("table:steps") ?? 100, 1, 32767)}\" iterateDelta=\"{(OdfUnits.Number(i["table:maximum-difference"]) ?? 0.001).ToString("R", CultureInfo.InvariantCulture)}\"";
        if (settings["table:precision-as-shown"] == "true") _calculation += " fullPrecision=\"0\"";
    }

    /// <summary>A date as a number of the new workbook; null for what is no date, or one before Excel's first.</summary>
    public double? Serial(string text)
    {
        if (OdfUnits.Date(text) is not { } date) return text.StartsWith("1900-02-29", StringComparison.Ordinal) && !Date1904 ? 60 : null;
        if (Date1904) return Math.Round((date - _epoch).TotalDays, 10) is >= 0 and var late ? late : null;
        var days = Math.Round((date - new DateTime(1899, 12, 30)).TotalDays, 10);
        // Excel has a 29 February in 1900
        return days >= 61 ? days : days >= 2 ? days - 1 : days is >= 0 and < 1 ? days : null;
    }

    // ───────────── sheets ─────────────

    private void FindSheets()
    {
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var number = 0;
        foreach (var table in Body.ChildrenNamed("table:table"))
        {
            var rows = number++;
            if (rows >= Rows.Tables.Count) break;
            var name = table["table:name"] ?? "";
            if (table.Child("table:table-source") is { } source && (name.StartsWith("'file:", StringComparison.OrdinalIgnoreCase) || source["table:mode"] == "copy-results-only" && name.Contains("'#$")))
            {
                // what LibreOffice remembers of another file
                var hash = name.LastIndexOf("'#$", StringComparison.Ordinal);
                var file = hash > 0 ? name[1..hash] : "";
                if (hash < 0 || file.Length == 0) continue;
                var at = BookOf(file);
                _files[at - 1].Sheets.Add((source["table:table-name"] ?? name[(hash + 3)..].Trim('\''), table, rows));
                continue;
            }
            var own = Clean(name, taken, _sheets.Count + 1);
            if (own != name) _renamed.TryAdd(name, own);
            _sheets.Add((table, own, rows));
        }
    }

    /// <summary>A name Excel takes for a sheet: at most 31 characters, none of []:*?/\, and no name twice.</summary>
    private string Clean(string name, HashSet<string> taken, int number)
    {
        var sb = new StringBuilder(name);
        for (var i = 0; i < sb.Length; i++)
            if (sb[i] is '[' or ']' or ':' or '*' or '?' or '/' or '\\' || sb[i] < ' ') sb[i] = '_';
        var clean = sb.ToString().Trim('\'');
        if (clean.Length == 0) clean = (_options.Polish ? "Arkusz" : "Sheet") + number.ToString(CultureInfo.InvariantCulture);
        if (clean.Length > 31) clean = clean[..31];
        for (var i = 2; !taken.Add(clean); i++)
        {
            var tail = $" ({i})";
            clean = clean[..Math.Min(clean.Length, 31 - tail.Length)] + tail;
        }
        return clean;
    }

    private int SheetIndex(string? name) => name is null ? -1 : _sheets.FindIndex(s => string.Equals(s.Name, _renamed.GetValueOrDefault(name, name), StringComparison.OrdinalIgnoreCase));

    // ───────────── other files ─────────────

    /// <summary>The number formulas call another file by; 0 for one Excel cannot link to.</summary>
    private int BookOf(string file)
    {
        var at = _files.FindIndex(f => f.File == file);
        if (at < 0)
        {
            if (_files.Count >= 1000) return 0;
            _files.Add((file, []));
            at = _files.Count - 1;
        }
        return at + 1;
    }

    private string Externals(string workbook)
    {
        if (_files.Count == 0) return "";
        var sb = new StringBuilder("<externalReferences>");
        for (var i = 0; i < _files.Count; i++)
        {
            var part = $"xl/externalLinks/externalLink{i + 1}.xml";
            var (file, sheets) = _files[i];
            // names a formula used, and those of which something was kept
            foreach (var name in Formulas.SheetsOf(i + 1))
                if (!sheets.Exists(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase))) sheets.Add((name, null!, -1));
            var values = new StringBuilder();
            for (var k = 0; k < sheets.Count; k++)
            {
                values.Append($"<sheetData sheetId=\"{k}\">");
                if (sheets[k].Rows >= 0 && Rows.Tables[sheets[k].Rows] is var (from, to) && to > from) values.Append(new OdsSheetReader(this, sheets[k].Table, sheets[k].Name, -1).Kept(from, to));
                values.Append("</sheetData>");
            }
            Package.SetText(part, $"{Utf8Xml.Head}<externalLink xmlns=\"{Namespaces.X}\"><externalBook xmlns:r=\"{Namespaces.R}\" r:id=\"rId1\"><sheetNames>{string.Concat(sheets.Select(static s => $"<sheetName val=\"{XmlText.Attr(s.Name)}\"/>"))}</sheetNames>"
                + $"<sheetDataSet>{values}</sheetDataSet></externalBook></externalLink>", Main + "externalLink+xml");
            Package.AddRel(part, "externalLinkPath", file, external: true, id: "rId1");
            sb.Append($"<externalReference r:id=\"{Package.AddRel(workbook, "externalLink", part)}\"/>");
        }
        return sb.Append("</externalReferences>").ToString();
    }

    // ───────────── names ─────────────

    private void Names()
    {
        Read(Body.Child("table:named-expressions"), -1);
        for (var i = 0; i < _sheets.Count; i++)
        {
            Read(_sheets[i].Table.Child("table:named-expressions"), i);
            var prefix = Prefix(i);
            var areas = OdsReference.List(_sheets[i].Table["table:print-ranges"]);
            if (areas.Count > 0) _names.Add(("_xlnm.Print_Area", i, string.Join(',', areas.Select(a => prefix + Fixed(a.Bounds))), false));
        }

        void Read(XElem? list, int sheet)
        {
            if (list is null) return;
            foreach (var e in list.Children)
            {
                if (e["table:name"] is not { Length: > 0 } name || !IsName(name)) continue;
                var at = OdsReference.Parse(e["table:base-cell-address"]);
                // relative parts of a name count from the first cell there
                int rows = at is null ? 0 : -Math.Max(0, at.A.Row), columns = at is null ? 0 : -Math.Max(0, at.A.Column);
                var formula = e.Name == "table:named-range" ? Join(OdsReference.List(e["table:cell-range-address"]), rows, columns) : Formulas.Read(e["table:expression"], rows, columns, at?.Sheet);
                if (formula is null) Losses.Add(LossKind.Formulas);
                else if (!_names.Exists(n => n.Sheet == sheet && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase))) _names.Add((name, sheet, formula, e["table:hidden"] == "true"));
            }
        }

        string? Join(List<OdsReference> areas, int rows, int columns) => areas.Count == 0 ? null
            : string.Join(',', areas.Select(a => (a with { Sheet = a.Sheet is { } s ? _renamed.GetValueOrDefault(s, s) : null }).ToExcel("", rows, columns)));
    }

    private static bool IsName(string name) => name.Length <= 255 && (char.IsLetter(name[0]) || name[0] is '_' or '\\') && name.All(static c => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '?') && !name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase);

    public void AddName(string name, int sheet, string formula, bool hidden = false) => _names.Add((name, sheet, formula, hidden));

    public string Prefix(int sheet) => _sheets[sheet].Name is var n && OdsReference.NeedsQuotes(n) ? "'" + n.Replace("'", "''") + "'!" : n + "!";

    public static string Fixed((int Row1, int Column1, int Row2, int Column2) a)
    {
        static string C(int column) => "$" + OdsReference.ColumnName(column);
        static string R(int row) => "$" + (row + 1).ToString(CultureInfo.InvariantCulture);
        if (a.Row1 == 0 && a.Row2 == OdsReference.Rows - 1) return C(a.Column1) + ":" + C(a.Column2);
        if (a.Column1 == 0 && a.Column2 == OdsReference.Columns - 1) return R(a.Row1) + ":" + R(a.Row2);
        return a.Row1 == a.Row2 && a.Column1 == a.Column2 ? C(a.Column1) + R(a.Row1) : C(a.Column1) + R(a.Row1) + ":" + C(a.Column2) + R(a.Row2);
    }

    // ───────────── conditions in styles ─────────────

    /// <summary>
    /// Until LibreOffice 4 conditions stood in the cell styles, and it still writes them there for others. Its own form says more, so they count
    /// only where that is missing.
    /// </summary>
    private void FindMaps()
    {
        if (_sheets.Exists(static s => s.Table.Child("calcext:conditional-formats") is not null)) return;
        foreach (var holder in new[] { _document.ContentRoot.Child("office:automatic-styles"), _document.StylesRoot.Child("office:styles") })
            foreach (var style in holder?.ChildrenNamed("style:style") ?? [])
                if (style["style:family"] == "table-cell" && style.Child("style:map") is not null && style["style:name"] is { } name) _maps.TryAdd(name, [.. style.ChildrenNamed("style:map")]);
    }

    public bool HasMaps => _maps.Count > 0;

    public bool IsMapped(string style) => _maps.ContainsKey(style);

    public IReadOnlyList<XElem> MapsOf(string style) => _maps[style];

    public OdfDocument Document => _document;

    public string Renamed(string sheet) => _renamed.GetValueOrDefault(sheet, sheet);
}
