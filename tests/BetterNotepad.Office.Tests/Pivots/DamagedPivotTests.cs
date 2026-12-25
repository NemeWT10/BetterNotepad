using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>Parts of pivot tables with something missing or nonsense in them: the workbook opens, shows its cells, answers and saves; at worst the table is damaged and stays as it is.</summary>
public partial class DamagedPivotTests
{
    private static readonly int Rounds = int.TryParse(Environment.GetEnvironmentVariable("BN_FUZZ"), out var n) ? n : 40;

    /// <summary>A workbook with everything there is: two tables on one cache, calculated field, slicer, timeline, chart, and groups or a calculated item (never both).</summary>
    private static byte[] Whole(bool groups)
    {
        using var w = PivotFuzzTests.Made(4);
        var e = w.Editor;
        var report = w.Sheet("Report")!;
        var t = e.CreatePivot(e.PivotSourceFor(w.Sheets[0], new CellRange(new CellRef(3, 3))), report, new CellRef(2, 0), x => x.Place(1, PivotAxis.Row).Place(0, PivotAxis.Page).AddValue(5));
        PivotTable T() => w.Pivot(t.Key)!.Table;
        if (!groups) e.SetPivotCalculatedItem(T(), 2, "Both", "=Drzwi+Okna");
        var each = e.SetPivotCalculatedField(T(), "Each", "=Value/Pieces");
        e.SetPivot(T().AddValue(each).Place(2, PivotAxis.Column));
        e.SetPivot(T().AddFilter(new PivotFilter(1, PivotFilterKind.Count) { Value1 = "4", ValueField = 0 }).ShowAs(0, PivotShowAs.PercentOfColumn));
        var anchor = new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(20, 0, 2, 0), default, 1828800, 2381250);
        e.CopyPivot(T(), w.Sheet("Other")!, new CellRef(2, 0));
        if (groups)
        {
            e.GroupPivotItems(T(), 1, [0, 1]);
            e.GroupPivotNumbers(T(), 4, new PivotNumberGrouping(4, 0, 0, 5) { AutoStart = true, AutoEnd = true });
            e.GroupPivotDates(T(), 3, new PivotDateGrouping(3, PivotDateUnits.Months | PivotDateUnits.Years, 0, 0) { AutoStart = true, AutoEnd = true });
        }
        e.SelectInSlicer(e.AddSlicer(T(), 6, report, anchor), [0, 1]);
        e.SelectInTimeline(e.AddTimeline(T(), 3, report, anchor), new DateTime(2024, 3, 1), new DateTime(2025, 2, 28));
        e.AddPivotChart(T(), report, anchor);
        return w.ToBytes();
    }

    [GeneratedRegex("<[^<>]+>")]
    private static partial Regex Tags();

    [GeneratedRegex(" ([\\w:]+)=\"([^\"]*)\"")]
    private static partial Regex Attributes();

    private static string Damage(string xml, Random r)
    {
        var tags = Tags().Matches(xml);
        for (var tries = 0; tries < 20; tries++)
        {
            var tag = tags[r.Next(tags.Count)];
            var attributes = Attributes().Matches(tag.Value);
            switch (r.Next(6))
            {
                case 0 or 1 or 2 when attributes.Count > 0:
                {
                    var a = attributes[r.Next(attributes.Count)];
                    if (a.Groups[1].Value.StartsWith("xmlns", StringComparison.Ordinal)) continue;
                    string[] values = ["-1", "0", "7", "99999", "4294967295", "99999999999999999999", "", "x", "true", "1E300", "NaN", "2024-13-45T99:00:00", "A1:XFD1048576"];
                    var now = r.Next(4) == 0 ? "" : $" {a.Groups[1].Value}=\"{values[r.Next(values.Length)]}\"";
                    return xml.Remove(tag.Index + a.Index, a.Length).Insert(tag.Index + a.Index, now);
                }
                case 3 when tag.Value.EndsWith("/>", StringComparison.Ordinal): return xml.Remove(tag.Index, tag.Length);
                case 4 when tag.Value.EndsWith("/>", StringComparison.Ordinal): return xml.Insert(tag.Index, tag.Value);
                case 5 when r.Next(6) == 0: return xml[..tag.Index];
            }
        }
        return xml;
    }

    [Theory, InlineData("pivotTables/"), InlineData("pivotCacheDefinition"), InlineData("pivotCacheRecords"), InlineData("slicer"), InlineData("timeline"), InlineData("charts/chart")]
    public void Nothing_damaged_breaks_the_workbook(string kind)
    {
        byte[][] whole = [Whole(true), Whole(false)];
        for (var round = 0; round < Rounds; round++)
        {
            var r = new Random(round * 31 + kind.Length);
            var note = "";
            var bytes = Changed(whole[round % 2], name => name.StartsWith("xl/", StringComparison.Ordinal) && name.Contains(kind, StringComparison.OrdinalIgnoreCase) && !name.EndsWith(".rels", StringComparison.Ordinal), xml =>
            {
                var next = Damage(xml, r);
                var at = xml.Zip(next).TakeWhile(static x => x.First == x.Second).Count();
                note += $"{xml[Math.Max(0, at - 60)..Math.Min(xml.Length, at + 40)]}  =>  {next[Math.Max(0, at - 60)..Math.Min(next.Length, at + 40)]}\n";
                return next;
            });
            var step = "open";
            try
            {
                using var w = Workbook.Open(OfficePackage.Open(bytes), SheetCulture.Polish);
                foreach (var s in w.Sheets) s.EnsureLoaded();
                Assert.Equal(3, w.Sheets.Count);
                step = "ask";
                foreach (var s in w.Sheets)
                {
                    foreach (var p in (IEnumerable<PivotArea>)s.Pivots)
                    {
                        if (p.State?.Value is not { } state) continue;
                        for (var i = 0; i < state.Table.Fields.Count; i++) _ = state.Table.ItemsOf(i);
                        for (var row = 0; row < 40; row++)
                            for (var column = 0; column < 14; column++)
                            {
                                _ = s.PivotCellAt(row, column);
                                _ = w.PivotFormula(s, row, column, s);
                            }
                    }
                    foreach (var x in (IEnumerable<SheetSlicer>)s.Slicers) _ = w.SlicerButtons(x);
                }
                _ = w.SlicerFilters.Count + w.TimelineFilters.Count;
                step = "save";
                w.ToBytes();
                step = "change";
                foreach (var p in w.PivotTables.ToArray()) Try(() => w.Editor.SetPivot(p.Table.SetForm(PivotForm.Tabular).Place(1, PivotAxis.Row)));
                step = "refresh";
                w.Editor.PivotsMayCover = true;
                w.Editor.RefreshPivots();
                foreach (var s in w.Sheets)
                    foreach (var x in (IEnumerable<SheetSlicer>)s.Slicers) Try(() => w.Editor.SelectInSlicer(x, []));
                step = "save again";
                using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), SheetCulture.Polish);
                foreach (var s in again.Sheets) s.EnsureLoaded();
                step = "undo";
                while (w.Editor.CanUndo) w.Editor.Undo();
            }
            catch (Exception e) when (e is not Xunit.Sdk.XunitException)
            {
                Assert.Fail($"{kind} {round}, {step}: {e.GetType().Name} {e.Message}\n{note}{string.Join('\n', (e.StackTrace ?? "").Split('\n').Take(8))}");
            }
        }

        static void Try(Action action)
        {
            try
            {
                action();
            }
            catch (SheetEditException) { }
        }
    }

    private static byte[] Changed(byte[] file, Func<string, bool> which, Func<string, string> change)
    {
        var to = new MemoryStream();
        using (var from = new ZipArchive(new MemoryStream(file)))
        using (var zip = new ZipArchive(to, ZipArchiveMode.Create, true))
            foreach (var entry in from.Entries)
            {
                using var reader = new MemoryStream();
                using (var s = entry.Open()) s.CopyTo(reader);
                var data = reader.ToArray();
                if (which(entry.FullName)) data = Encoding.UTF8.GetBytes(change(Encoding.UTF8.GetString(data)));
                using var target = zip.CreateEntry(entry.FullName, CompressionLevel.Fastest).Open();
                target.Write(data);
            }
        return to.ToArray();
    }
}
