using System.Globalization;
using System.IO.Compression;
using System.Security;
using System.Text;
using System.Text.Json;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>Writes the truth formulas as a workbook for the real Excel and reads back what it computed.</summary>
internal static class TruthWorkbook
{
    /// <summary>Number formats of Third!B1:B20, then alignments and an unlocked cell, for CELL.</summary>
    public static readonly string[] Formats =
    [
        "0", "0.00", "#,##0", "#,##0.00", "0%", "#,##0;[Red]-#,##0", "0.00;[Red]-0.00", "0_);\\(0\\)", "0.00E+00", "yyyy\\-mm\\-dd",
        "d\\-mmm\\-yy", "d\\-mmm", "mmm\\-yy", "h:mm", "h:mm:ss", "h:mm\\ AM/PM", "@", "#\\ ?/?", "\"$\"#,##0.00", "dd/mm/yyyy\\ hh:mm",
    ];

    /// <summary>No cached values and a full calculation on load, so that every number is Excel's own.</summary>
    public static void Write(string path, IReadOnlyList<TruthCase> cases, bool dynamic)
    {
        var refused = cases.Where(c => !TruthCases.Readable(c.Formula)).Select(c => c.Formula).ToList();
        if (refused.Count > 0) throw new InvalidDataException(string.Join('\n', refused));
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.Delete(path);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
        const string content = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        Put("[Content_Types].xml", head + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + $"<Override PartName=\"/xl/workbook.xml\" ContentType=\"{content}sheet.main+xml\"/>" + string.Concat(Enumerable.Range(1, 3).Select(i => $"<Override PartName=\"/xl/worksheets/sheet{i}.xml\" ContentType=\"{content}worksheet+xml\"/>"))
            + $"<Override PartName=\"/xl/styles.xml\" ContentType=\"{content}styles+xml\"/><Override PartName=\"/xl/metadata.xml\" ContentType=\"{content}sheetMetadata+xml\"/><Override PartName=\"/xl/tables/table1.xml\" ContentType=\"{content}table+xml\"/></Types>");
        Put("_rels/.rels", head + $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{rel}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
        Put("xl/_rels/workbook.xml.rels", head + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + string.Concat(Enumerable.Range(1, 3).Select(i => $"<Relationship Id=\"rId{i}\" Type=\"{rel}/worksheet\" Target=\"worksheets/sheet{i}.xml\"/>"))
            + $"<Relationship Id=\"rId4\" Type=\"{rel}/styles\" Target=\"styles.xml\"/><Relationship Id=\"rId5\" Type=\"{rel}/sheetMetadata\" Target=\"metadata.xml\"/></Relationships>");
        Put("xl/workbook.xml", head + $"<workbook xmlns=\"{main}\" xmlns:r=\"{rel}\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"Data\" sheetId=\"2\" r:id=\"rId2\"/><sheet name=\"Third\" sheetId=\"3\" r:id=\"rId3\"/></sheets>"
            + "<definedNames><definedName name=\"Prices\">Sheet1!$A$1:$A$5</definedName><definedName name=\"Rate\">0.05</definedName><definedName name=\"Twice\">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName></definedNames><calcPr calcId=\"0\" fullCalcOnLoad=\"1\"/></workbook>");
        Put("xl/metadata.xml", head + $"<metadata xmlns=\"{main}\" xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\"><metadataTypes count=\"1\"><metadataType name=\"XLDAPR\" minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\" cellMeta=\"1\"/></metadataTypes>"
            + "<futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst><ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\"><xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/></ext></extLst></bk></futureMetadata><cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata></metadata>");
        var align = (string[])["left", "right", "center"];
        Put("xl/styles.xml", head + $"<styleSheet xmlns=\"{main}\"><numFmts count=\"{Formats.Length}\">" + string.Concat(Formats.Select((f, i) => $"<numFmt numFmtId=\"{200 + i}\" formatCode=\"{SecurityElement.Escape(f)}\"/>"))
            + "</numFmts><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders>"
            + $"<cellStyleXfs count=\"1\"><xf/></cellStyleXfs><cellXfs count=\"{Formats.Length + 5}\"><xf xfId=\"0\"/>" + string.Concat(Formats.Select((_, i) => $"<xf numFmtId=\"{200 + i}\" xfId=\"0\" applyNumberFormat=\"1\"/>"))
            + string.Concat(align.Select(a => $"<xf xfId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"{a}\"/></xf>")) + "<xf xfId=\"0\" applyProtection=\"1\"><protection locked=\"0\"/></xf></cellXfs></styleSheet>");
        Put("xl/tables/table1.xml", head + $"<table xmlns=\"{main}\" id=\"1\" name=\"Orchard\" displayName=\"Orchard\" ref=\"A1:E7\"><autoFilter ref=\"A1:E7\"/><tableColumns count=\"5\">"
            + string.Concat(((string[])["Tree", "Height", "Age", "Yield", "Profit"]).Select((c, i) => $"<tableColumn id=\"{i + 1}\" name=\"{c}\"/>")) + "</tableColumns></table>");
        Put("xl/worksheets/_rels/sheet2.xml.rels", head + $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{rel}/table\" Target=\"../tables/table1.xml\"/></Relationships>");

        var sample = CaseRunner.Workbook();
        for (var s = 0; s < 3; s++)
        {
            var cells = new SortedDictionary<(int Row, int Column), string>();
            foreach (var (key, cell) in sample.Sheets[s].Cells) cells[key] = Cell(new CellRef(key.Row, key.Column), cell);
            if (s == 0)
                foreach (var c in cases)
                {
                    var text = SecurityElement.Escape(FormulaText.ToFile(c.Formula, FormulaLocale.English, null, n => n == "Orchard"));
                    cells[(c.At.Row, c.At.Column)] = dynamic ? $"<c r=\"{c.At}\" cm=\"1\"><f t=\"array\" ref=\"{c.At}\">{text}</f></c>" : $"<c r=\"{c.At}\"><f>{text}</f></c>";
                }
            if (s == 2)
                for (var i = 0; i < Formats.Length + 4; i++)
                    cells[(i, 1)] = $"<c r=\"B{i + 1}\" s=\"{i + 1}\"" + (i < Formats.Length ? "><v>1</v></c>" : " t=\"inlineStr\"><is><t>x</t></is></c>");
            var sb = new StringBuilder(head).Append($"<worksheet xmlns=\"{main}\" xmlns:r=\"{rel}\">");
            if (s == 2) sb.Append("<cols><col min=\"2\" max=\"2\" width=\"20.7109375\" customWidth=\"1\"/></cols>");
            sb.Append("<sheetData>");
            foreach (var row in cells.GroupBy(c => c.Key.Row)) sb.Append($"<row r=\"{row.Key + 1}\">").AppendJoin("", row.Select(c => c.Value)).Append("</row>");
            sb.Append("</sheetData>").Append(s == 1 ? "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>" : "").Append("</worksheet>");
            Put($"xl/worksheets/sheet{s + 1}.xml", sb.ToString());
        }

        void Put(string name, string text)
        {
            using var w = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            w.Write(text);
        }

        static string Cell(CellRef at, FakeWorkbook.Cell c)
        {
            if (c.Formula is { } f) return $"<c r=\"{at}\"><f>{SecurityElement.Escape(f)}</f></c>";
            var v = c.Value;
            return v.Kind switch
            {
                ValueKind.Text => $"<c r=\"{at}\" t=\"inlineStr\"><is><t>{SecurityElement.Escape(v.Text)}</t></is></c>",
                ValueKind.Bool => $"<c r=\"{at}\" t=\"b\"><v>{(v.Bool ? 1 : 0)}</v></c>",
                ValueKind.Error => $"<c r=\"{at}\" t=\"e\"><v>{v}</v></c>",
                _ => $"<c r=\"{at}\"><v>{v.Number.ToString("R", CultureInfo.InvariantCulture)}</v></c>",
            };
        }
    }

    /// <summary>Turns Excel's export ("cells.json") into lines "cell, formula, result, Polish formula".</summary>
    public static List<string> Read(string json, IReadOnlyList<TruthCase> cases)
    {
        using var doc = JsonDocument.Parse(File.ReadAllBytes(json));
        var sheet = doc.RootElement.GetProperty("sheets").EnumerateArray().First(s => s.GetProperty("name").GetString() == "Sheet1");
        var cells = new Dictionary<(int, int), JsonElement>();
        foreach (var c in sheet.GetProperty("cells").EnumerateArray()) cells[(c.GetProperty("r").GetInt32() - 1, c.GetProperty("c").GetInt32() - 1)] = c;
        var lines = new List<string>();
        foreach (var c in cases)
        {
            if (!cells.TryGetValue((c.At.Row, c.At.Column), out var anchor)) continue;
            int rows = 1, columns = 1;
            while (rows < TruthCases.BlockRows && cells.ContainsKey((c.At.Row + rows, c.At.Column))) rows++;
            while (columns < TruthCases.BlockColumns && cells.ContainsKey((c.At.Row, c.At.Column + columns))) columns++;
            var values = new CellValue[rows, columns];
            for (var i = 0; i < rows; i++)
                for (var j = 0; j < columns; j++) values[i, j] = cells.TryGetValue((c.At.Row + i, c.At.Column + j), out var e) ? Value(e) : CellValue.Empty;
            var result = CaseRunner.Show(rows * columns == 1 ? values[0, 0] : CellValue.Of(values));
            var polish = anchor.TryGetProperty("formulaLocal", out var l) ? l.GetString() : "";
            lines.Add(string.Join('\t', c.At, (c.Compared ? "" : "~") + c.Formula, c.Compared ? Escape(result) : "", polish));
        }
        return lines;

    }

    public static CellValue Value(JsonElement e)
    {
            var v = e.GetProperty("value");
            return e.GetProperty("type").GetString() switch
            {
                "number" => CellValue.Of(v.GetDouble()), "string" => CellValue.Of(v.GetString()!), "boolean" => CellValue.Of(v.GetBoolean()),
                "error" => CellValue.ParseError(v.GetString()!) is { } x ? CellValue.Of(x) : CellValue.Of(v.GetString()!), _ => CellValue.Empty,
            };
    }

    /// <summary>Line breaks and tabs of results, so that a result stays on its line.</summary>
    public static string Escape(string s)
    {
        s = s.Replace("\\", "\\\\").Replace("\n", "\\n").Replace("\r", "\\r").Replace("\t", "\\t");
        // Half an emoji cannot be written to a file.
        for (var i = 0; i < s.Length; i++)
            if (char.IsHighSurrogate(s[i]) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) i++;
            else if (char.IsSurrogate(s[i])) s = s[..i] + $"\\u{(int)s[i]:X4}" + s[(i + 1)..];
        return s;
    }
}
