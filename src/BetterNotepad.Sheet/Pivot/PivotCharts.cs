using System.Globalization;
using System.Text;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet.Pivots
{
    /// <summary>Charts whose data is a report: one series for each column of values, one point for each row, without totals and headings.</summary>
    internal static class PivotCharts
    {
        /// <summary>More are not drawn, as in Excel.</summary>
        private const int MaxSeries = 255;

        /// <summary>A series: its name, the cells of name and values, the values.</summary>
        internal sealed record Line(string Name, string NameCells, string ValueCells, IReadOnlyList<double?> Values, string? Format);

        /// <summary>What a report gives a chart. <see cref="Levels"/>: the texts of the points from the innermost field out; null = the same as the point before, or none.</summary>
        internal sealed record Data(IReadOnlyList<Line> Series, IReadOnlyList<string?[]> Levels, string? Categories);

        // ───────────── the table a chart belongs to ─────────────

        private static XElem? NameOf(XElem root) => root.Child("c:pivotSource")?.Child("c:name");

        /// <summary>"[Book.xlsx]Sheet1!PivotTable1" taken apart; null for an ordinary chart.</summary>
        public static (string Sheet, string Table)? SourceOf(string xml)
        {
            if (!xml.Contains("pivotSource>", StringComparison.Ordinal) || NameOf(XmlParser.Parse(xml))?.Text is not { } name) return null;
            var text = name[(name.LastIndexOf(']') + 1)..];
            // a table may have "!" in its name, a sheet too: the sheet's name ends at the first one outside of quotes
            var at = name.StartsWith('\'') ? text.IndexOf("'!", StringComparison.Ordinal) + 1 : text.IndexOf('!');
            return at <= 0 ? null : (text[..at].Trim('\'').Replace("''", "'"), text[(at + 1)..]);
        }

        public static string WithSource(string xml, string sheet, string table)
        {
            if (NameOf(XmlParser.Parse(xml)) is not { } e) return xml;
            var old = e.Text;
            var book = old.TrimStart('\'') is var plain && plain.StartsWith('[') && plain.IndexOf(']') is > 0 and var end ? plain[..(end + 1)] : "[Book1]";
            return string.Concat(xml.AsSpan(0, e.ContentStart), XmlText.Content($"{book}{sheet}!{table}"), xml.AsSpan(e.ContentEnd));
        }

        // ───────────── data ─────────────

        public static Data Read(Worksheet s, PivotArea area, PivotTable t, PivotLines lines)
        {
            int top = area.Range.Top + area.PageRows, left = area.Range.Left;
            int body = top + lines.HeaderRows, right = left + lines.LabelColumns;
            if (t.ValueFields.Count == 0) return new Data([], [], null);
            var points = Enumerable.Range(0, lines.Rows.Count).Where(i => lines.Rows[i].Kind == PivotLineKind.Item).ToArray();
            // without row fields the totals are the only point, without column fields the only series
            if (t.RowFields.Count == 0) points = [.. Enumerable.Range(0, lines.Rows.Count).Take(1)];
            var columns = Enumerable.Range(0, lines.Columns.Count).Where(i => t.ColumnFields.Count == 0 || lines.Columns[i].Kind == PivotLineKind.Item).Take(MaxSeries).ToArray();
            if (t.ColumnFields.Count == 0) columns = [.. columns.Take(1)];
            if (points.Length == 0 || columns.Length == 0) return new Data([], [], null);

            var paths = points.Select(i => t.RowFields.Count == 0 ? [] : lines.Rows[i].Path(t.RowFields)).ToArray();
            var depth = paths.Max(p => p.Count);
            var levels = new List<string?[]>();
            for (var level = depth - 1; level >= 0; level--)
            {
                var texts = new string?[points.Length];
                for (var i = 0; i < points.Length; i++)
                {
                    if (level >= paths[i].Count) continue;
                    var same = level < depth - 1 && i > 0 && paths[i - 1].Count > level && paths[i - 1].Take(level + 1).SequenceEqual(paths[i].Take(level + 1));
                    if (!same) texts[i] = Text(t, paths[i][level]);
                }
                levels.Add(texts);
            }
            if (depth == 0) levels.Add([t.Cache.Words.Total]);

            int first = body, last = Math.Max(body, body + lines.Rows.Count - 1);
            var series = new List<Line>();
            foreach (var c in columns)
            {
                var path = t.ColumnFields.Count == 0 ? [] : lines.Columns[c].Path(t.ColumnFields);
                var values = new double?[points.Length];
                string? format = null;
                var mixed = false;
                for (var i = 0; i < points.Length; i++)
                {
                    var v = s.Value(body + points[i], right + c);
                    if (v.Kind == ValueKind.Number) values[i] = v.Number;
                    var own = s.Style(body + points[i], right + c).NumberFormat;
                    mixed |= own != (format ??= own);
                }
                series.Add(new Line(path.Count == 0 ? t.Cache.Words.Total : string.Join(" - ", path.Select(x => Text(t, x))), ChartBuilder.Ref(s.Name, top, right + c, body - 1, right + c), ChartBuilder.Ref(s.Name, first, right + c, last, right + c), values, mixed ? null : format));
            }
            return new Data(series, levels, ChartBuilder.Ref(s.Name, first, left, last, Math.Max(left, right - 1)));
        }

        private static string Text(PivotTable t, PivotCoordinate at) => at.Field == PivotTable.Values ? t.ValueFields[Math.Clamp(at.Item, 0, t.ValueFields.Count - 1)].Name : at.Item < 0 ? "" : t.ItemText(at.Field, at.Item);

        // ───────────── into the chart ─────────────

        /// <summary>The chart with the data of its table now. Series keep the look they were given by hand under their name; the others are colored by their place.</summary>
        public static string Update(string xml, string sheet, string table, Data data)
        {
            xml = WithSource(xml, sheet, table);
            var root = XmlParser.Parse(xml);
            var groups = root.Child("c:chart")?.Child("c:plotArea")?.Children.Where(e => e.Local.EndsWith("Chart", StringComparison.Ordinal)).ToArray() ?? [];
            if (groups.Length == 0) return xml;
            var old = groups.SelectMany((g, i) => g.ChildrenNamed("c:ser").Select(e => (Group: i, Xml: e, Name: e.Child("c:tx")?.Descendant("c:v")?.Text ?? "", Index: e.Child("c:idx")?.Int("val") ?? 0))).ToList();
            var into = new StringBuilder[groups.Length];
            for (var i = 0; i < into.Length; i++) into[i] = new StringBuilder();
            var known = new bool[old.Count];
            var match = data.Series.Select(s => old.FindIndex(o => o.Name == s.Name) is >= 0 and var at && !known[at] && (known[at] = true) ? at : -1).ToArray();
            // a value field that was alone had no name of its own: the only series before and now are the same
            if (data.Series.Count == 1 && old.Count == 1) match[0] = 0;
            for (var i = 0; i < match.Length; i++)
            {
                var from = match[i] >= 0 ? match[i] : old.FindIndex(o => IsPlain(xml, o.Xml, o.Index));
                var group = match[i] >= 0 ? old[match[i]].Group : 0;
                into[group].Append(from >= 0 && old[from].Group == group ? Series(xml, old[from].Xml, old[from].Index, i, data) : New(KindOf(groups[group]), i, data));
            }
            for (var g = groups.Length - 1; g >= 0; g--)
            {
                var all = groups[g].ChildrenNamed("c:ser").ToArray();
                var at = all.Length > 0 ? all[0].Start : groups[g].Children.LastOrDefault(e => e.Local is "barDir" or "ofPieType" or "wireframe" or "scatterStyle" or "radarStyle" or "grouping" or "varyColors")?.End ?? groups[g].ContentStart;
                for (var i = all.Length - 1; i >= 0; i--) xml = xml.Remove(all[i].Start, all[i].End - all[i].Start);
                xml = xml.Insert(at, into[g].ToString());
            }
            return xml;
        }

        /// <summary>Its color is the one its place gives.</summary>
        private static bool IsPlain(string xml, XElem ser, int index) => ser.Child("c:spPr") is not { } look || xml.AsSpan(look.Start, look.End - look.Start).Contains(ChartBuilder.AutoColor(index), StringComparison.Ordinal);

        private static ChartKind KindOf(XElem group) => group.Local.Replace("3D", "", StringComparison.Ordinal) switch
        {
            "lineChart" => ChartKind.Line, "areaChart" => ChartKind.Area, "pieChart" or "ofPieChart" => ChartKind.Pie, "doughnutChart" => ChartKind.Doughnut, "radarChart" => ChartKind.Radar, "surfaceChart" => ChartKind.Surface, _ => ChartKind.Column,
        };

        private static string Series(string xml, XElem ser, int was, int now, Data data)
        {
            var sb = new StringBuilder(xml, ser.Start, ser.ContentStart - ser.Start, 1024);
            var plain = IsPlain(xml, ser, was);
            var points = data.Series[now].Values.Count;
            var dots = ser.ChildrenNamed("c:dPt").ToArray();
            var pie = dots.Length > 0 && Array.TrueForAll(dots, d => d.Child("c:idx")?.Int("val") is { } n && xml.AsSpan(d.Start, d.End - d.Start).Contains(ChartBuilder.AutoColor(n), StringComparison.Ordinal));
            var put = false;
            foreach (var e in ser.Children)
                switch (e.Local)
                {
                    case "idx" or "order": sb.Append($"<c:{e.Local} val=\"{now}\"/>"); break;
                    case "tx" or "cat": break;
                    case "val": Points(); Content(); break;
                    case "dPt":
                        if ((e.Child("c:idx")?.Int("val") ?? 0) < points) sb.Append(xml, e.Start, e.End - e.Start);
                        break;
                    case "extLst": break; // the id of a series must stay the only one
                    default:
                    {
                        if (e.Local is "dLbls" or "trendline" or "errBars") Points();
                        var part = xml[e.Start..e.End];
                        if (e.Local is "spPr" or "marker" && plain) part = part.Replace(ChartBuilder.AutoColor(was), ChartBuilder.AutoColor(now), StringComparison.Ordinal);
                        sb.Append(part);
                        break;
                    }
                }
            return sb.Append("</c:ser>").ToString() is var text && ser.Child("c:order") is { } order ? Named(text) : text;

            // the name follows idx and order
            string Named(string text)
            {
                var at = text.IndexOf($"<c:order val=\"{now}\"/>", StringComparison.Ordinal) + $"<c:order val=\"{now}\"/>".Length;
                return text.Insert(at, Title(data.Series[now]));
            }

            void Content() => sb.Append(Body(data, now));

            // new slices of a pie get the next colors
            void Points()
            {
                if (put || !pie) return;
                put = true;
                var model = dots[^1];
                var number = model.Child("c:idx")!.Int("val") ?? 0;
                for (var p = number + 1; p < points; p++)
                    sb.Append(xml[model.Start..model.End].Replace($"<c:idx val=\"{number}\"/>", $"<c:idx val=\"{p}\"/>", StringComparison.Ordinal).Replace(ChartBuilder.AutoColor(number), ChartBuilder.AutoColor(p), StringComparison.Ordinal));
            }
        }

        private static string New(ChartKind kind, int i, Data data)
        {
            var sb = new StringBuilder($"<c:ser><c:idx val=\"{i}\"/><c:order val=\"{i}\"/>").Append(Title(data.Series[i]));
            if (kind is not (ChartKind.Pie or ChartKind.Doughnut)) sb.Append(ChartBuilder.SeriesShape(kind, ChartBuilder.AutoColor(i)));
            if (kind is ChartKind.Column or ChartKind.Bar) sb.Append("<c:invertIfNegative val=\"0\"/>");
            if (kind is ChartKind.Line or ChartKind.Radar) sb.Append(ChartBuilder.Marker(false, ChartBuilder.AutoColor(i)));
            if (kind is ChartKind.Pie or ChartKind.Doughnut)
                for (var p = 0; p < data.Series[i].Values.Count; p++) sb.Append($"<c:dPt><c:idx val=\"{p}\"/><c:bubble3D val=\"0\"/>{ChartBuilder.SeriesShape(kind, ChartBuilder.AutoColor(p))}</c:dPt>");
            sb.Append(Body(data, i));
            return sb.Append(kind == ChartKind.Line ? "<c:smooth val=\"0\"/></c:ser>" : "</c:ser>").ToString();
        }

        private static string Title(Line s) => $"<c:tx>{ChartBuilder.Texts(s.NameCells, [s.Name])}</c:tx>";

        private static string Body(Data data, int i)
        {
            string categories;
            if (data.Levels.Count == 1) categories = ChartBuilder.Texts(data.Categories, data.Levels[0]);
            else
            {
                var sb = new StringBuilder($"<c:multiLvlStrRef><c:f>{XmlText.Content(data.Categories!)}</c:f><c:multiLvlStrCache><c:ptCount val=\"{data.Levels[0].Length}\"/>");
                foreach (var level in data.Levels)
                {
                    sb.Append("<c:lvl>");
                    for (var p = 0; p < level.Length; p++)
                        if (level[p] is { } text) sb.Append(CultureInfo.InvariantCulture, $"<c:pt idx=\"{p}\"><c:v>{XmlText.Content(text)}</c:v></c:pt>");
                    sb.Append("</c:lvl>");
                }
                categories = sb.Append("</c:multiLvlStrCache></c:multiLvlStrRef>").ToString();
            }
            return $"<c:cat>{categories}</c:cat><c:val>{ChartBuilder.Numbers(data.Series[i].ValueCells, data.Series[i].Values, data.Series[i].Format)}</c:val>";
        }

        /// <summary>Without its table a chart keeps showing what it showed, as an ordinary one with fixed values.</summary>
        public static string Freeze(string xml)
        {
            var root = XmlParser.Parse(xml);
            foreach (var e in root.Descendants().Where(e => e.Name is "c:numRef" or "c:strRef" or "c:multiLvlStrRef" or "c:pivotSource").OrderByDescending(e => e.Start).ToArray())
            {
                string now;
                if (e.Name == "c:pivotSource") now = "";
                else if (e.Child("c:numCache") is { } numbers) now = $"<c:numLit>{xml[numbers.ContentStart..numbers.ContentEnd]}</c:numLit>";
                else if (e.Child("c:multiLvlStrCache") is { } levels)
                {
                    var count = Math.Clamp(levels.Child("c:ptCount")?.Int("val") ?? 0, 0, CellRef.MaxRows);
                    var texts = new string?[count];
                    foreach (var level in levels.ChildrenNamed("c:lvl"))
                    {
                        // outer names stand once and hold for the points after them
                        var points = level.ChildrenNamed("c:pt").ToDictionary(p => p.Int("idx") ?? -1, p => p.Child("c:v")?.Text ?? "");
                        string? last = null;
                        for (var i = 0; i < count; i++)
                        {
                            var own = points.GetValueOrDefault(i);
                            last = own ?? last;
                            var part = texts[i] is null && level == levels.ChildrenNamed("c:lvl").First() ? own : last;
                            texts[i] = part is null ? texts[i] : texts[i] is null ? part : part + " " + texts[i];
                        }
                    }
                    now = ChartBuilder.Texts(null, texts);
                }
                else if (e.Child("c:strCache") is { } strings) now = xml[..e.Start].EndsWith("<c:tx>", StringComparison.Ordinal) ? $"<c:v>{XmlText.Content(strings.Descendant("c:v")?.Text ?? "")}</c:v>" : $"<c:strLit>{xml[strings.ContentStart..strings.ContentEnd]}</c:strLit>";
                else continue;
                xml = string.Concat(xml.AsSpan(0, e.Start), now, xml.AsSpan(e.End));
            }
            return xml;
        }

        // ───────────── a new one ─────────────

        /// <param name="kind">"columnClustered", "barStacked", "linePercentStacked", "pie"…</param>
        public static string Build(string kind, string sheet, string table, Data data)
        {
            var type = Enum.GetValues<ChartKind>().Where(k => kind.StartsWith(k.ToString(), StringComparison.OrdinalIgnoreCase)).Cast<ChartKind?>().FirstOrDefault() ?? ChartKind.Column;
            if (type is ChartKind.Scatter or ChartKind.Bubble or ChartKind.Stock or ChartKind.Surface) throw new PivotException(PivotRefusal.NothingToDo, name: kind);
            var grouping = kind.EndsWith("PercentStacked", StringComparison.OrdinalIgnoreCase) ? ChartGrouping.PercentStacked : kind.EndsWith("Stacked", StringComparison.OrdinalIgnoreCase) ? ChartGrouping.Stacked : ChartGrouping.Clustered;
            var xml = ChartBuilder.Build(new ChartSpec { Kind = type, Grouping = grouping, HasTitle = data.Series.Count == 1, Legend = "r" });
            var root = XmlParser.Parse(xml);
            xml = xml.Insert(root.ContentEnd, "<c:extLst><c:ext uri=\"{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\"><c14:pivotOptions><c14:dropZoneFilter val=\"1\"/><c14:dropZoneCategories val=\"1\"/>"
                + "<c14:dropZoneData val=\"1\"/><c14:dropZoneSeries val=\"1\"/><c14:dropZonesVisible val=\"1\"/></c14:pivotOptions></c:ext></c:extLst>");
            xml = xml.Insert(root.Child("c:chart")!.Start, "<c:pivotSource><c:name>[Book1]x!x</c:name><c:fmtId val=\"0\"/></c:pivotSource>");
            return Update(xml, sheet, table, data);
        }
    }
}

namespace BetterNotepad.Sheet
{
    public sealed partial class WorkbookEditor
    {
        /// <summary>A chart whose data is the pivot table; it follows every change.</summary>
        /// <param name="kind">"columnClustered", "columnStacked", "barClustered", "line", "area", "pie", "doughnut", "radar"…</param>
        public SheetDrawing AddPivotChart(PivotTable table, Worksheet on, DrawingAnchor anchor, string kind = "columnClustered")
        {
            var (s, i, state) = Find(table);
            if (state.Table.ValueFields.Count == 0) throw new PivotException(PivotRefusal.NothingToDo, name: table.Name);
            var xml = PivotCharts.Build(kind, s.Name, state.Table.Name, PivotCharts.Read(s, s.Pivots[i], state.Table, state.Lines));
            SheetDrawing made = null!;
            var name = $"{(_book.Culture.PolishTerms ? "Wykres" : "Chart")} {NextDrawingId(on) - 1}";
            Edit("Edit.PivotChart", on, () => made = AddChart(on, xml, anchor, name));
            return made;
        }

        /// <summary>The charts of a pivot table get its data and its name as they are now. Part of an open step.</summary>
        private void UpdatePivotCharts(string oldSheet, string oldName, Worksheet s, PivotArea area, PivotState state)
        {
            PivotCharts.Data? data = null;
            EachPivotChart(oldSheet, oldName, xml => PivotCharts.Update(xml, s.Name, state.Table.Name, data ??= PivotCharts.Read(s, area, state.Table, state.Lines)));
        }

        private void EachPivotChart(string sheet, string table, Func<string, string> change)
        {
            foreach (var x in _book.Sheets)
                for (var i = 0; i < x.Drawings.Count; i++)
                {
                    var d = x.Drawings[i];
                    if (d.Kind != DrawingKind.Chart || d.Target is not { } part || !Workbook.IsChart(part) || !_book.HasPart(part)) continue;
                    try
                    {
                        if (PivotCharts.SourceOf(_book.ChartXml(part)) is not { } of || !Same(of.Sheet, sheet) || !Same(of.Table, table)) continue;
                        var next = _book.CopyChart(d, change) with { Description = d.Description };
                        SetDrawings(x, x.Drawings.SetAt(i, next));
                    }
                    catch (InvalidDataException) { } // a damaged chart stays as it is
                }
        }
    }
}
