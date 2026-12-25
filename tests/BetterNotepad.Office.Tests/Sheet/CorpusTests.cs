using System.Text;
using System.Text.Json;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>Compares what the library shows with what Excel showed: texts, column widths, row heights of the test workbooks.</summary>
public class CorpusTests
{
    [Fact]
    public void Cells_show_what_Excel_shows()
    {
        if (SheetCorpus.Root is null) return;
        var report = new StringBuilder();
        int all = 0, same = 0;
        var failed = new List<string>();
        Parallel.ForEach(SheetCorpus.Files, new ParallelOptions { MaxDegreeOfParallelism = 4 }, file =>
        {
            var name = Path.GetFileNameWithoutExtension(file);
            var truth = Path.Combine(SheetCorpus.Root, "ref", name, "cells.json");
            if (!File.Exists(truth)) return;
            var (a, s, log) = Compare(file, truth);
            lock (report)
            {
                all += a;
                same += s;
                report.Append($"{name}: {s} of {a}\n").Append(log);
                if (a > 0 && s < a) failed.Add($"{name} {s}/{a}");
            }
        });
        report.Insert(0, $"{same} of {all} shown texts, widths and heights are equal\n\n");
        File.WriteAllText(SheetCorpus.Output("corpus-cells.txt"), report.ToString());
        Assert.True(all == 0 || same >= all * 0.995, $"{same} of {all}: {string.Join(", ", failed)}");
    }

    private static (int All, int Same, string Log) Compare(string file, string truth)
    {
        using var w = SheetCorpus.Open(file);
        return Compare(w, truth);
    }

    /// <param name="widths">Another record to take the column widths from; "" = they are not compared. Excel's widths depend on the scaling of the screen it ran on.</param>
    internal static (int All, int Same, string Log) Compare(Workbook w, string truth, string? widths = null)
    {
        using var json = JsonDocument.Parse(File.ReadAllText(truth));
        using var other = widths is { Length: > 0 } ? JsonDocument.Parse(File.ReadAllText(widths)) : null;
        int all = 0, same = 0;
        var log = new StringBuilder();
        foreach (var js in json.RootElement.GetProperty("sheets").EnumerateArray())
        {
            var sheet = w.Sheet(js.GetProperty("name").GetString()!);
            if (sheet is null)
            {
                Check(false, $"sheet {js.GetProperty("name")} is missing");
                continue;
            }
            sheet.EnsureLoaded();
            JsonElement[] columns = widths is null ? [js] : other is null ? [] : [.. other.RootElement.GetProperty("sheets").EnumerateArray().Where(o => o.GetProperty("name").GetString() == sheet.Name)];
            foreach (var c in columns.SelectMany(static o => o.GetProperty("columns").EnumerateArray()))
            {
                var i = c.GetProperty("c").GetInt32() - 1;
                var px = c.GetProperty("hidden").GetBoolean() ? 0 : c.GetProperty("pixels").GetInt32();
                Check(sheet.ColumnPixels(i) == px, $"{sheet.Name} column {i + 1}: {sheet.ColumnPixels(i)} px, Excel {px}");
            }
            foreach (var r in js.GetProperty("rows").EnumerateArray())
            {
                var i = r.GetProperty("r").GetInt32() - 1;
                var hidden = r.GetProperty("hidden").GetBoolean();
                double mine = sheet.IsRowHidden(i) ? 0 : sheet.RowHeight(i), excel = hidden ? 0 : r.GetProperty("points").GetDouble();
                Check(Math.Abs(mine - excel) < 0.15, $"{sheet.Name} row {i + 1}: {mine} pt, Excel {excel}");
            }
            foreach (var c in js.GetProperty("cells").EnumerateArray())
            {
                int row = c.GetProperty("r").GetInt32() - 1, column = c.GetProperty("c").GetInt32() - 1;
                if (!c.TryGetProperty("text", out var shown)) continue; // long sheets give the texts of their first rows only
                var text = shown.GetString()!;
                var font = sheet.Style(row, column).Font;
                var width = sheet.ColumnPixels(column);
                if (sheet.MergeAt(row, column) is { } m)
                {
                    width = 0;
                    for (var k = m.Left; k <= m.Right; k++) width += sheet.ColumnPixels(k);
                }
                var t = sheet.TextInside(row, column, width - 3, s => SheetCorpus.Measure(s, font));
                Check(Same(t, text) || (widths is "" && t.Overflow), $"{sheet.Name} {new CellRef(row, column)}: '{t.Text}', Excel '{text}' ({width} px, {w.Styles.FormatOf(sheet.StyleId(row, column)).Code}, {sheet.Value(row, column)})");
            }
        }
        return (all, same, log.ToString());

        void Check(bool ok, string what)
        {
            all++;
            if (ok) same++;
            else log.Append("  ").Append(what).Append('\n');
        }
    }

    /// <summary>Excel repeats a fill character until the cell is full and fills cells with #: how often depends on its own font measuring.</summary>
    private static bool Same(FormattedText mine, string excel)
    {
        excel = excel.Replace('\u00A0', ' ');
        var text = mine.Text.Replace('\u00A0', ' '); // which space separates thousands is a setting of the machine
        if (mine.Overflow) return excel.Length > 0 && excel.Trim('#').Length == 0;
        if (mine.FillAt < 0) return text == excel;
        string before = text[..mine.FillAt], behind = text[mine.FillAt..];
        return excel.Length >= mine.Text.Length && excel.StartsWith(before, StringComparison.Ordinal) && excel.EndsWith(behind, StringComparison.Ordinal)
            && excel[before.Length..^behind.Length].Trim(mine.FillChar).Length == 0;
    }
}
