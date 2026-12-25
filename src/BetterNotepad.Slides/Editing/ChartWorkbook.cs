using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

/// <summary>
/// The small workbook stored with a chart, from which Office offers its data for editing. A new one is written whole; in one that is there
/// only the cells of the chart's table change, other sheets, formats and cells stay.
/// </summary>
internal static class ChartWorkbook
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", Type = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    /// <summary>A sheet with some of its cells; a number may have a format ("0.0%", "yyyy-mm-dd").</summary>
    private sealed record Sheet(string Name, SortedDictionary<(int Row, int Column), (object? Value, string? Format)> Cells);

    public static byte[] Create(string sheet, object?[,] cells)
    {
        var made = new Sheet(sheet, []);
        for (var r = 0; r < cells.GetLength(0); r++)
            for (var c = 0; c < cells.GetLength(1); c++)
                if (cells[r, c] is not null) made.Cells[(r, c)] = (cells[r, c], null);
        return Create([made]);
    }

    private static byte[] Create(IReadOnlyList<Sheet> sheets)
    {
        using var p = OfficePackage.CreateEmpty();
        p.AddRel("", "officeDocument", "xl/workbook.xml");
        // formats of numbers in the order they come; style 0 has none
        var formats = sheets.SelectMany(static s => s.Cells.Values).Select(static c => c.Format).OfType<string>().Distinct().ToList();
        var list = new StringBuilder();
        for (var i = 0; i < sheets.Count; i++)
        {
            var part = string.Create(CultureInfo.InvariantCulture, $"xl/worksheets/sheet{i + 1}.xml");
            list.Append(CultureInfo.InvariantCulture, $"<sheet name=\"{XmlText.Attr(sheets[i].Name)}\" sheetId=\"{i + 1}\" r:id=\"{p.AddRel("xl/workbook.xml", "worksheet", part)}\"/>");
            var sb = new StringBuilder($"{PresentationWriter.Declaration}<worksheet xmlns=\"{Main}\">");
            // wide enough for names and dates, or Excel shows "####"
            var wide = sheets[i].Cells.GroupBy(static c => c.Key.Column, static c => (c.Value.Value is string s ? s.Length : c.Value.Format?.Length ?? 0) + 2).Where(static c => c.Max() > 9).OrderBy(static c => c.Key).ToList();
            if (wide.Count > 0) sb.Append("<cols>").Append(string.Concat(wide.Select(static c => string.Create(CultureInfo.InvariantCulture, $"<col min=\"{c.Key + 1}\" max=\"{c.Key + 1}\" width=\"{Math.Min(c.Max(), 40)}\" customWidth=\"1\"/>")))).Append("</cols>");
            sb.Append("<sheetData>");
            foreach (var row in sheets[i].Cells.GroupBy(static c => c.Key.Row))
            {
                sb.Append(CultureInfo.InvariantCulture, $"<row r=\"{row.Key + 1}\">");
                foreach (var (at, (value, format)) in row) sb.Append(Cell(at.Row, at.Column, value, format is null ? null : (formats.IndexOf(format) + 1).ToString(CultureInfo.InvariantCulture)));
                sb.Append("</row>");
            }
            p.SetText(part, sb.Append("</sheetData></worksheet>").ToString(), Type + "worksheet+xml");
        }
        p.AddRel("xl/workbook.xml", "styles", "xl/styles.xml");
        p.SetText("xl/workbook.xml", $"{PresentationWriter.Declaration}<workbook xmlns=\"{Main}\" xmlns:r=\"{Namespaces.R}\"><sheets>{list}</sheets></workbook>", Type + "sheet.main+xml");
        const string plain = "numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"";
        var numbers = formats.Count == 0 ? "" : $"<numFmts count=\"{formats.Count}\">{string.Concat(formats.Select(static (f, i) => $"<numFmt numFmtId=\"{164 + i}\" formatCode=\"{XmlText.Attr(f)}\"/>"))}</numFmts>";
        p.SetText("xl/styles.xml", $"{PresentationWriter.Declaration}<styleSheet xmlns=\"{Main}\">{numbers}<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>"
            + $"<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf {plain}/></cellStyleXfs><cellXfs count=\"{formats.Count + 1}\"><xf {plain} xfId=\"0\"/>"
            + string.Concat(formats.Select(static (_, i) => $"<xf numFmtId=\"{164 + i}\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>")) + "</cellXfs></styleSheet>", Type + "styles+xml");
        return p.ToBytes();
    }

    private static readonly Regex Formulas = new("(?<=<(c:f|c15:f|c15:sqref)>)[^<]*(?=</)", RegexOptions.CultureInvariant),
        Book = new("'(?:[^'\\[]|'')*\\[(?:[^'\\]]|'')*\\]((?:[^']|'')+)'!|\\[[^\\]]*\\]([^!',()]+)!", RegexOptions.CultureInvariant);

    /// <summary>Formulas without the name and folder of the workbook they came from: "'C:\folder\[Book.xlsx]Year'!$A$1" → "'Year'!$A$1".</summary>
    public static string WithoutBooks(string chart) => Formulas.Replace(chart, static m => XmlText.Content(Book.Replace(XmlText.Decode(m.Value), static b => b.Groups[1].Success ? $"'{b.Groups[1].Value}'!" : b.Groups[2].Value + "!")));

    /// <summary>
    /// A workbook with just the cells a chart shows, taken from what the chart remembers of them, at the places its formulas name: the chart
    /// itself needs no change. Null when a formula is no plain place (a name, a function).
    /// </summary>
    public static byte[]? FromCaches(XElem chart)
    {
        var sheets = new List<Sheet>();
        foreach (var x in chart.Descendants())
        {
            if (x.Name is not ("c:numRef" or "c:strRef" or "c:multiLvlStrRef") || x.Child("c:f")?.Text is not { } formula) continue;
            var areas = Areas(formula);
            if (areas is null) return null;
            if (x.Name == "c:multiLvlStrRef")
            {
                if (areas is not [var a] || x.Child("c:multiLvlStrCache")?.ChildrenNamed("c:lvl").ToList() is not { Count: > 0 } levels) continue;
                // the first level is the one next to the numbers
                var across = a.Row2 - a.Row1 + 1 == levels.Count && a.Column2 - a.Column1 + 1 != levels.Count;
                for (var l = 0; l < levels.Count; l++)
                    foreach (var pt in levels[l].ChildrenNamed("c:pt"))
                        if (pt.Int("idx") is { } i and >= 0) Put(a.Sheet, across ? (a.Row2 - l, a.Column1 + i) : (a.Row1 + i, a.Column2 - l), pt.Child("c:v")?.Text, null);
                continue;
            }
            var cache = x.Child("c:numCache") ?? x.Child("c:strCache");
            var places = areas.SelectMany(static a => Enumerable.Range(a.Row1, a.Row2 - a.Row1 + 1).SelectMany(r => Enumerable.Range(a.Column1, a.Column2 - a.Column1 + 1).Select(c => (a.Sheet, At: (r, c))))).Take(100000).ToList();
            var format = cache?.Child("c:formatCode")?.Text is { Length: > 0 } f && f != "General" ? f : null;
            foreach (var pt in cache?.ChildrenNamed("c:pt") ?? [])
                if (pt.Int("idx") is { } i && i >= 0 && i < places.Count && pt.Child("c:v")?.Text is { } text)
                    if (cache!.Name == "c:strCache") Put(places[i].Sheet, places[i].At, text, null);
                    else if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)) Put(places[i].Sheet, places[i].At, number, pt["formatCode"] ?? format);
        }
        return sheets.Count == 0 ? null : Create(sheets);

        void Put(string sheet, (int, int) at, object? value, string? format)
        {
            var s = sheets.Find(s => string.Equals(s.Name, sheet, StringComparison.OrdinalIgnoreCase));
            if (s is null) sheets.Add(s = new Sheet(sheet, []));
            s.Cells[at] = (value, format);
        }
    }

    /// <summary>"Sheet1!$A$1:$A$3" or "(Sheet1!$A$1,Sheet1!$A$3)".</summary>
    private static List<(string Sheet, int Row1, int Column1, int Row2, int Column2)>? Areas(string formula)
    {
        var list = new List<(string, int, int, int, int)>();
        formula = formula.Trim();
        if (formula is ['(', .., ')']) formula = formula[1..^1];
        var quoted = false;
        var from = 0;
        for (var i = 0; i <= formula.Length; i++)
        {
            if (i < formula.Length && formula[i] == '\'') quoted = !quoted;
            if (i < formula.Length && (quoted || formula[i] != ',')) continue;
            if (Parse(formula[from..i]) is not { } area) return null;
            list.Add(area);
            from = i + 1;
        }
        return list;
    }

    /// <summary>Null when the workbook is built in a way this does not change safely.</summary>
    /// <param name="old">Rows and columns the chart's table had: what it no longer covers is emptied.</param>
    public static byte[]? Change(byte[] workbook, string sheet, int row, int column, object?[,] cells, (int Rows, int Columns) old)
    {
        try
        {
            using var p = OfficePackage.Open(workbook);
            var main = p.MainPart;
            var entry = p.ReadXml(main)?.Child("x:sheets")?.Children.FirstOrDefault(s => string.Equals(s["name"], sheet, StringComparison.OrdinalIgnoreCase));
            if (p.RelById(main, entry?["r:id"]) is not { External: false } link) return null;
            var part = link.Target;
            var text = p.ReadText(part);
            // new cells are written without a prefix, as Excel does
            if (new PartText(text).Declared.GetValueOrDefault("") is not { } uri || Namespaces.PrefixOf(uri, "") != "x") return null;
            var root = XmlParser.Parse(text);
            if (root.Child("x:sheetData") is not { } data) return null;
            var edit = new XmlEdit(new Fragment(text, root));
            int rows = Math.Max(cells.GetLength(0), old.Rows), columns = Math.Max(cells.GetLength(1), old.Columns);
            var there = data.Children.Where(static r => r.Int("r") is > 0).GroupBy(static r => r.Int("r")!.Value - 1).ToDictionary(static g => g.Key, static g => g.First());
            var last = new StringBuilder();
            for (var r = row; r < row + rows; r++)
            {
                if (!there.TryGetValue(r, out var line))
                {
                    var xml = string.Create(CultureInfo.InvariantCulture, $"<row r=\"{r + 1}\">") + string.Concat(Enumerable.Range(column, columns).Select(c => Cell(r, c, At(r, c), null))) + "</row>";
                    // it stands before the next row there is
                    if (there.Keys.Where(k => k > r).DefaultIfEmpty(-1).Min() is >= 0 and var next) edit.InsertBefore(there[next], xml);
                    else last.Append(xml);
                    continue;
                }
                var present = line.Children.Where(static c => c.Name == "x:c").GroupBy(static c => ColumnOf(c["r"])).ToDictionary(static g => g.Key, static g => g.First());
                var all = new SortedDictionary<int, string>(present.ToDictionary(static c => c.Key, c => text[c.Value.Start..c.Value.End]));
                for (var c = column; c < column + columns; c++) all[c] = Cell(r, c, At(r, c), present.GetValueOrDefault(c)?["s"]);
                var tag = Regex.Replace(text[line.Start..line.ContentStart], " spans=\"[^\"]*\"", "");
                edit.Replace(line, (tag.EndsWith("/>", StringComparison.Ordinal) ? tag[..^2] + ">" : tag) + string.Concat(all.Values) + "</row>");
            }
            if (last.Length > 0) edit.Append(data, last.ToString());
            if (root.Child("x:dimension") is { } size) edit.Remove(size);
            // a table over the cells would have to match its new names and size, or Excel repairs the file
            if (root.Child("x:tableParts") is { } tables)
            {
                edit.Remove(tables);
                Drop(part, "table");
            }
            Drop(main, "calcChain");
            p.SetText(part, edit.Apply(0, text.Length));
            return p.ToBytes();

            void Drop(string from, string kind)
            {
                foreach (var r in p.RelsOf(from).Where(r => r.Kind == kind && !r.External).ToList())
                {
                    p.RemoveRel(from, r.Id);
                    p.RemovePart(r.Target);
                }
            }

            object? At(int r, int c) => r - row < cells.GetLength(0) && c - column < cells.GetLength(1) ? cells[r - row, c - column] : null;
        }
        catch (Exception e) when (e is InvalidDataException or IOException or ArgumentException)
        {
            return null;
        }
    }

    private static string Cell(int row, int column, object? value, string? style)
    {
        var at = Letters(column) + (row + 1).ToString(CultureInfo.InvariantCulture);
        var s = style is null ? "" : $" s=\"{XmlText.Attr(style)}\"";
        return value switch
        {
            null or "" => style is null ? "" : $"<c r=\"{at}\"{s}/>",
            string t => $"<c r=\"{at}\"{s} t=\"inlineStr\"><is><t xml:space=\"preserve\">{XmlText.Content(t)}</t></is></c>",
            _ => $"<c r=\"{at}\"{s}><v>{Convert.ToDouble(value, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture)}</v></c>",
        };
    }

    private static string Letters(int c)
    {
        var s = "";
        for (c++; c > 0; c = (c - 1) / 26) s = (char)('A' + (c - 1) % 26) + s;
        return s;
    }

    private static int ColumnOf(string? reference) => (reference ?? "A").TakeWhile(char.IsAsciiLetter).Aggregate(0, static (n, c) => n * 26 + (char.ToUpperInvariant(c) - 'A' + 1)) - 1;

    /// <summary>"Sheet1!$B$2:$D$5" → the sheet and the rectangle, zero-based; null for anything more complicated.</summary>
    public static (string Sheet, int Row1, int Column1, int Row2, int Column2)? Parse(string? formula)
    {
        if (formula is null || formula.LastIndexOf('!') is not (> 0 and var bang)) return null;
        var sheet = formula[..bang];
        if (sheet.StartsWith('\'')) sheet = sheet.Trim('\'').Replace("''", "'", StringComparison.Ordinal);
        var ends = formula[(bang + 1)..].Replace("$", "", StringComparison.Ordinal).Split(':');
        if (ends.Length > 2 || Place(ends[0]) is not { } a || Place(ends[^1]) is not { } b) return null;
        return (sheet, Math.Min(a.Row, b.Row), Math.Min(a.Column, b.Column), Math.Max(a.Row, b.Row), Math.Max(a.Column, b.Column));

        static (int Row, int Column)? Place(string s)
        {
            var letters = s.TakeWhile(char.IsAsciiLetter).Count();
            return letters is > 0 and < 4 && int.TryParse(s[letters..], NumberStyles.None, CultureInfo.InvariantCulture, out var row) && row > 0 ? (row - 1, ColumnOf(s)) : null;
        }
    }
}
