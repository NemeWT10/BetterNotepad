using System.Globalization;
using System.IO.Compression;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>
/// A workbook as people have them, written down in a text file, with changes made to it one after another. The program and the real
/// Excel make the same changes; "*.answers.txt.br" holds every cell as Excel shows it after each of them.
/// </summary>
/// <remarks>
/// First the contents: "[Sheet]", then "A1 ¦ value ¦ value…" for a row of cells ("=…" a formula, "'…" a text), "fill B2:B9 =A2*2" for a
/// formula copied over a range, "series A2:A9 1 0.5", "array D1:D3 =…", "name Rate =0.23" ("name Sheet!Rate …" for one of a sheet),
/// "table Name A1:D9 [column function]". Then after each "---" a step of commands, which are those of the script that asks Excel.
/// </remarks>
internal sealed class BookScript
{
    public string Name { get; }
    /// <summary>"near Sheet!A1": Excel stops an iteration early there, so only the first digits are its own.</summary>
    public HashSet<string> Near { get; } = [];
    private readonly List<string> _contents = [];
    /// <summary>"setting date1904", "setting precision": what only files bring along.</summary>
    private readonly List<string> _settings = [];
    /// <summary>"link Rates A1=Currency B2=4.5": a sheet of another workbook with what the file remembers of it.</summary>
    private readonly List<string> _links = [];

    /// <summary>The file, with its settings and links.</summary>
    public byte[] Bytes()
    {
        using var made = Make();
        var bytes = made.ToBytes();
        if (_settings.Count + _links.Count == 0) return bytes;
        using var stream = new MemoryStream();
        stream.Write(bytes);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            Change("xl/workbook.xml", x =>
            {
                if (_settings.Contains("date1904")) x = x.Replace("<workbookPr/>", "<workbookPr date1904=\"1\"/>");
                if (_settings.Contains("precision")) x = x.Replace("<calcPr ", "<calcPr fullPrecision=\"0\" ");
                return _links.Count == 0 ? x : x.Replace("</sheets>", "</sheets><externalReferences><externalReference r:id=\"rIdLink\"/></externalReferences>");
            });
            if (_links.Count > 0)
            {
                Change("[Content_Types].xml", x => x.Replace("</Types>", "<Override PartName=\"/xl/externalLinks/externalLink1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml\"/></Types>"));
                Change("xl/_rels/workbook.xml.rels", x => x.Replace("</Relationships>", "<Relationship Id=\"rIdLink\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink\" Target=\"externalLinks/externalLink1.xml\"/></Relationships>"));
                Add("xl/externalLinks/_rels/externalLink1.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" Target=\"not-there.xlsx\" TargetMode=\"External\"/></Relationships>");
                var sheets = _links.Select(l => l.Split(' ')).ToList();
                Add("xl/externalLinks/externalLink1.xml", "<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><externalBook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\"><sheetNames>"
                    + string.Concat(sheets.Select(s => $"<sheetName val=\"{s[0]}\"/>")) + "</sheetNames><sheetDataSet>" + string.Concat(sheets.Select((s, i) => $"<sheetData sheetId=\"{i}\">" + string.Concat(s.Skip(1).Select(c => c.Split('=')).GroupBy(c => CellRef.Parse(c[0])!.Value.Row)
                        .Select(row => $"<row r=\"{row.Key + 1}\">" + string.Concat(row.Select(c => $"<cell r=\"{c[0]}\"{(double.TryParse(c[1], CultureInfo.InvariantCulture, out _) ? "" : c[1][0] == '#' ? " t=\"e\"" : " t=\"str\"")}><v>{c[1]}</v></cell>")) + "</row>")) + "</sheetData>")) + "</sheetDataSet></externalBook></externalLink>");
            }

            void Change(string part, Func<string, string> change)
            {
                string text;
                using (var reader = new StreamReader(zip.GetEntry(part)!.Open())) text = reader.ReadToEnd();
                zip.GetEntry(part)!.Delete();
                Add(part, change(text));
            }

            void Add(string part, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(part).Open());
                writer.Write(text);
            }
        }
        return stream.ToArray();
    }
    public List<(string Title, List<string> Commands)> Steps { get; } = [];

    public BookScript(string path)
    {
        Name = Path.GetFileNameWithoutExtension(path);
        var steps = false;
        foreach (var line in File.ReadLines(path))
        {
            if (line.Length == 0 || line[0] == '#') continue;
            if (line.StartsWith("---"))
            {
                steps = true;
                Steps.Add((line[3..].Trim(), []));
            }
            else if (steps) Steps[^1].Commands.Add(line);
            else if (line.StartsWith("near ")) Near.Add(line[5..]);
            else if (line.StartsWith("setting ")) _settings.Add(line[8..]);
            else if (line.StartsWith("link ")) _links.Add(line[5..]);
            else _contents.Add(line);
        }
    }

    public static string Folder([System.Runtime.CompilerServices.CallerFilePath] string here = "") => Path.GetDirectoryName(here)!;

    public static IEnumerable<BookScript> All() => Directory.GetFiles(Folder(), "*.book").Order(StringComparer.Ordinal).Select(f => new BookScript(f));

    /// <summary>The workbook before the first change, made with the program's own editor.</summary>
    public Workbook Make()
    {
        var w = Workbook.New(SheetCulture.English);
        Worksheet? s = null;
        using (w.Editor.Group("Test"))
            foreach (var line in _contents)
            {
                if (line[0] == '[')
                {
                    var name = line[1..^1];
                    if (s is null) w.Editor.RenameSheet(s = w.Active, name);
                    else s = w.Editor.AddSheet(w.Sheets.Count, name);
                    continue;
                }
                var parts = line.Split(" ¦ ");
                if (parts[0] == "name")
                {
                    Do(w, s, line);
                    continue;
                }
                if (parts.Length > 1)
                {
                    var at = CellRef.Parse(parts[0])!.Value;
                    for (var i = 1; i < parts.Length; i++) Put(w, s!, at.Row, at.Column + i - 1, parts[i].Trim());
                    continue;
                }
                var words = line.Split(' ', 3);
                switch (words[0])
                {
                    case "fill":
                    {
                        var range = CellRange.Parse(words[1])!.Value;
                        var formula = InFile(w, s!, words[2][1..]);
                        for (var r = range.Top; r <= range.Bottom; r++)
                            for (var c = range.Left; c <= range.Right; c++) w.Editor.SetFormula(s!, r, c, References.Offset(formula, r - range.Top, c - range.Left));
                        break;
                    }
                    case "whatif":
                    {
                        // "whatif C5:F9 dt2D="1" dtr="1" r1="B1" r2="B2"": a data table, which only files bring along
                        var range = CellRange.Parse(words[1])!.Value;
                        w.Editor.SetArrayFormula(s!, range, "0");
                        s!.Store.TryGet(range.Top, range.Left, out var cell);
                        cell.Extra = s.Extras.Add(new CellExtra { Info = new ArrayFormula { Rows = range.Rows, Columns = range.Columns, DataTable = $"t=\"dataTable\" ref=\"{range}\" {words[2]}" } });
                        s.Store.Set(range.Top, cell);
                        w.Recalculator.Reset();
                        break;
                    }
                    case "format": w.Editor.SetNumberFormat(s!, Seq<CellRange>.Of([CellRange.Parse(words[1])!.Value]), words[2]); break;
                    case "series":
                    {
                        var range = CellRange.Parse(words[1])!.Value;
                        var by = words[2].Split(' ').Select(x => double.Parse(x, CultureInfo.InvariantCulture)).ToArray();
                        for (var i = 0; i < range.Rows * range.Columns; i++) w.Editor.SetValue(s!, range.Top + i / range.Columns, range.Left + i % range.Columns, CellValue.Of(by[0] + by[1] * i));
                        break;
                    }
                    default: Do(w, s!, line.Replace(' ', '\t').Split('\t')[0] switch { "array" => $"array\t{s!.Name}\t{words[1]}\t{words[2][1..]}", "name" => $"name\t{words[1]}\t{words[2]}", "table" => $"table\t{s!.Name}\t{words[1]}\t{words[2]}", _ => throw new InvalidDataException(line) }); break;
                }
            }
        return w;
    }

    private static string InFile(Workbook w, Worksheet s, string formula, int row = 0, int column = 0) =>
        FormulaText.ToFile(formula, FormulaLocale.English, s.TableAt(row, column)?.Name, n => w.Table(n, out _) is not null);

    private static void Put(Workbook w, Worksheet s, int row, int column, string text)
    {
        if (text.Length == 0) return;
        if (text[0] == '=') w.Editor.SetFormula(s, row, column, InFile(w, s, text[1..], row, column));
        else if (text[0] == '\'') w.Editor.SetValue(s, row, column, CellValue.Of(text[1..]));
        else if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d)) w.Editor.SetValue(s, row, column, CellValue.Of(d));
        else w.Editor.SetValue(s, row, column, text is "TRUE" or "FALSE" ? CellValue.Of(text == "TRUE") : CellValue.Of(text));
    }

    /// <summary>One command, as the script that asks Excel understands it; its fields are separated by tabs or by " ¦ ".</summary>
    public static void Do(Workbook w, Worksheet? here, string command)
    {
        var f = Fields(command);
        var s = f.Length > 1 ? w.Sheet(f[1]) : null;
        CellRange Range(int i) => CellRange.Parse(f[i]) ?? throw new InvalidDataException(command);
        int Whole(int i) => int.Parse(f[i], CultureInfo.InvariantCulture);
        switch (f[0])
        {
            case "set": w.Editor.SetValue(s!, Range(2).Top, Range(2).Left, f[3] switch { "n" => CellValue.Of(double.Parse(f[4], CultureInfo.InvariantCulture)), "b" => CellValue.Of(f[4] == "TRUE"), _ => CellValue.Of(f[4]) }); break;
            case "formula": w.Editor.SetFormula(s!, Range(2).Top, Range(2).Left, InFile(w, s!, f[3], Range(2).Top, Range(2).Left)); break;
            case "array": w.Editor.SetArrayFormula(s!, Range(2), InFile(w, s!, f[3])); break;
            case "clear": w.Editor.Clear(s!, new[] { Range(2) }); break;
            case "insrows": w.Editor.InsertRows(s!, Whole(2) - 1, Whole(3)); break;
            case "delrows": w.Editor.DeleteRows(s!, Whole(2) - 1, Whole(3)); break;
            case "inscols": w.Editor.InsertColumns(s!, Whole(2) - 1, Whole(3)); break;
            case "delcols": w.Editor.DeleteColumns(s!, Whole(2) - 1, Whole(3)); break;
            case "hiderows": w.Editor.SetRowsHidden(s!, Whole(2) - 1, Whole(3) - 1, f[4] == "1"); break;
            case "filter":
                if (s!.Filter is null && s.TableAt(Range(2).Top, Range(2).Left) is null) w.Editor.ToggleFilter(s, Range(2));
                var op = f[4].StartsWith(">=") ? CompareOp.GreaterOrEqual : f[4].StartsWith("<=") ? CompareOp.LessOrEqual : f[4].StartsWith("<>") ? CompareOp.NotEqual : f[4][0] switch { '>' => CompareOp.Greater, '<' => CompareOp.Less, _ => CompareOp.Equal };
                w.Editor.SetFilterCriteria(s, s.TableAt(Range(2).Top, Range(2).Left), Whole(3) - 1, new CustomFilter(op, f[4].TrimStart('<', '>', '=')));
                break;
            case "unfilter": w.Editor.ToggleFilter(s!, s!.Filter!.Range); break;
            case "sort": w.Editor.Sort(s!, Range(2), [new BetterNotepad.Sheet.SortKey(Range(3).Left, f[4] == "2")], true); break;
            case "rename": w.Editor.RenameSheet(s!, f[2]); break;
            case "addsheet": w.Editor.AddSheet(w.Sheets.Count, f[1]); break;
            case "delsheet": w.Editor.DeleteSheet(s!); break;
            case "name":
            {
                var bang = f[1].IndexOf('!');
                w.Editor.SetName(new DefinedName(bang < 0 ? f[1] : f[1][(bang + 1)..], InFile(w, here ?? w.Sheets[0], f[2][1..]), bang < 0 ? null : w.Sheet(f[1][..bang])));
                break;
            }
            case "delname": w.Editor.DeleteName(w.Name(f[1])!); break;
            case "table":
            {
                var table = w.Editor.CreateTable(s!, Range(3), true);
                w.Editor.RenameTable(s!, table, f[2]);
                break;
            }
            case "resize": w.Editor.ResizeTable(s!, w.Table(f[2], out _)!, Range(3)); break;
            case "iterate": w.IterationSetting = f[1] == "1" ? new Iteration(Whole(2), double.Parse(f[3], CultureInfo.InvariantCulture)) : null; w.Editor.RecalculateAll(); break;
            case "precision": w.PrecisionAsShown = f[1] == "1"; w.Editor.RecalculateAll(); break;
            case "manual": w.Editor.SetManualCalculation(f[1] == "1"); break;
            case "calc" or "calcfull": w.Editor.RecalculateAll(); break;
            default: throw new InvalidDataException(command);
        }
    }

    private static string[] Fields(string command) => command.Contains(" ¦ ") ? command.Split(" ¦ ") : command.Split('\t');

    /// <summary>The commands for Excel: every step ends with all cells written down.</summary>
    public IEnumerable<string> Job(string folder)
    {
        yield return $"open\t{Path.Combine(folder, Name + ".xlsx")}";
        yield return "calcfull";
        yield return $"dump\t{Path.Combine(folder, Name + ".0.txt")}";
        for (var i = 0; i < Steps.Count; i++)
        {
            foreach (var c in Steps[i].Commands) yield return string.Join('\t', Fields(c));
            yield return $"dump\t{Path.Combine(folder, $"{Name}.{i + 1}.txt")}";
        }
        yield return "close";
    }

    /// <summary>Opened as the program opens it, in the settings of the Excel that answered.</summary>
    public Workbook Open()
    {
        var w = Workbook.Open(OfficePackage.Open(Bytes()), SheetCulture.Polish with { GroupSeparator = " " });
        foreach (var s in w.Sheets) w.LoadAsync(s).GetAwaiter().GetResult();
        return w;
    }

    /// <summary>All cells, in the form of the dump of Excel.</summary>
    public static Dictionary<string, string> Cells(Workbook w)
    {
        var cells = new Dictionary<string, string>();
        foreach (var s in w.Sheets)
            ((ICellSource)w).ForEach(s.Index, new CellRange(0, 0, CellRef.MaxRows - 1, CellRef.MaxColumns - 1), (int r, int c, in CellValue v) => cells[$"{s.Name}!{new CellRef(r, c)}"] = Asked.Escape(CaseRunner.Show(v)));
        return cells;
    }

    public static Dictionary<string, string> Read(IEnumerable<string> lines)
    {
        var cells = new Dictionary<string, string>();
        var sheet = "";
        foreach (var l in lines)
            if (l.StartsWith('[') && l.EndsWith(']') && !l.Contains('\t')) sheet = l[1..^1];
            else if (l.Length > 0 && l.Split('\t') is var f && f[1].Length > 0) cells[sheet + "!" + f[0]] = f[1];
        return cells;
    }
}
