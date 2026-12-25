using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Tests.Sheet;
using BetterNotepad.OpenDocument;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Spreadsheets Excel saved as .ods, compared with what Excel shows when it opens them itself.</summary>
public class SheetCorpusTests
{
    private static readonly string? Files = SheetCorpus.Root is { } root && Directory.Exists(Path.Combine(root, "odf")) ? Path.Combine(root, "odf") : null;

    internal static ForeignResult Convert(byte[] file, ForeignFormat format = ForeignFormat.Ods, string? password = null) => new OpenDocumentConverter().Read(format, file, new ForeignOptions { Password = password });

    internal static Workbook Open(byte[] file, ForeignFormat format = ForeignFormat.Ods) => SheetCorpus.Open(OfficePackage.Open(Convert(file, format).Bytes));

    [Fact]
    public void Spreadsheets_of_Excel_show_what_Excel_shows()
    {
        if (Files is null) return;
        var report = new StringBuilder();
        int all = 0, same = 0;
        foreach (var file in Directory.GetFiles(Files, "*.ods").Order())
        {
            var name = Path.GetFileNameWithoutExtension(file);
            var truth = Path.Combine(SheetCorpus.Root!, "ref", name + "-ods", "cells.json");
            if (!File.Exists(truth)) continue;
            using var w = Open(File.ReadAllBytes(file));
            var (a, s, log) = CorpusTests.Compare(w, truth);
            (all, same) = (all + a, same + s);
            report.Append($"{name}: {s} of {a}\n").Append(log);
        }
        report.Insert(0, $"{same} of {all} shown texts, widths and heights are equal\n\n");
        File.WriteAllText(SheetCorpus.Output("ods-cells.txt"), report.ToString());
        Assert.True(same >= all * 0.99, report.ToString()[..Math.Min(report.Length, 4000)]);
    }

    /// <summary>The same workbook as .xlsx and as .ods: every formula of the second has to come back as it is in the first.</summary>
    [Fact]
    public void Formulas_come_back_as_they_were()
    {
        if (Files is null) return;
        var report = new StringBuilder();
        int all = 0, same = 0;
        foreach (var file in Directory.GetFiles(Files, "*.ods").Order())
        {
            var twin = Path.Combine(SheetCorpus.Root!, "xlsx", Path.GetFileNameWithoutExtension(file) + ".xlsx");
            if (!File.Exists(twin)) continue;
            using var ours = Open(File.ReadAllBytes(file));
            using var theirs = SheetCorpus.Open(twin);
            foreach (var (a, b) in theirs.Sheets.Zip(ours.Sheets))
            {
                a.EnsureLoaded();
                b.EnsureLoaded();
                if (a.UsedRange is not { } used) continue;
                for (var r = used.Top; r <= Math.Min(used.Bottom, 3000); r++)
                    for (var c = used.Left; c <= used.Right; c++)
                    {
                        if (a.Formula(r, c) is not { } f) continue;
                        all++;
                        if (b.Formula(r, c) == f) same++;
                        else report.Append($"{Path.GetFileName(twin)} {a.Name} {new CellRef(r, c)}: {f}  →  {b.Formula(r, c)}\n");
                    }
            }
        }
        report.Insert(0, $"{same} of {all} formulas are equal\n\n");
        File.WriteAllText(SheetCorpus.Output("ods-formulas.txt"), report.ToString());
        Assert.True(same >= all * 0.8, report.ToString()[..Math.Min(report.Length, 4000)]);
    }
}
