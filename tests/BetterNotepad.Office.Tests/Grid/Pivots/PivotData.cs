using System.Windows;
using BetterNotepad.Office.Tests.WordViews;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.UI.Themes;

namespace BetterNotepad.Office.Tests.Grid.Pivots;

/// <summary>Invented sales: date, region, city, product, seller, pieces, amount.</summary>
internal static class PivotSales
{
    public static readonly string[] Header = ["Data", "Region", "Miasto", "Produkt", "Sprzedawca", "Sztuki", "Kwota"];
    private static readonly string[] Regions = ["Północ", "Południe", "Wschód", "Zachód"], Products = ["Jabłka", "Gruszki", "Śliwki", "Wiśnie", "Orzechy"], Sellers = ["Anna", "Bartek", "Celina", "Darek", "Ewa", "Filip"];
    private static readonly string[][] Cities = [["Gdańsk", "Olsztyn"], ["Kraków", "Rzeszów"], ["Lublin", "Białystok"], ["Poznań", "Szczecin"]];

    public static object[] Row(int i)
    {
        var x = (uint)i * 2654435761u;
        int region = (int)(x >> 7) % 4 & 3, pieces = 1 + (int)((x >> 11) % 40);
        return [45292.0 + i * 7 % 700, Regions[region], Cities[region][(x >> 17) & 1], Products[(x >> 20) % 5], Sellers[(x >> 23) % 6], (double)pieces, Math.Round(pieces * (3.5 + (x >> 25) % 9), 2)];
    }

    /// <summary>The cache as a refresh would make it, without a workbook.</summary>
    public static PivotTable Table(int rows = 200, bool polish = true)
    {
        var data = Enumerable.Range(0, rows).Select(Row).ToArray();
        var columns = new PivotColumn[Header.Length];
        for (var c = 0; c < columns.Length; c++)
        {
            if (data[0][c] is double) columns[c] = new PivotColumn { Numbers = [.. data.Select(r => (double)r[c])], Dates = c == 0 };
            else
            {
                var items = data.Select(r => (string)r[c]).Distinct().ToList();
                columns[c] = new PivotColumn { Index = [.. data.Select(r => items.IndexOf((string)r[c]))], Items = [.. items.Select(PivotValue.Of)] };
            }
        }
        var records = new PivotRecords(rows, columns);
        var cache = new PivotCache
        {
            Id = 1, Source = new PivotRangeSource("Dane", new CellRange(0, 0, rows, Header.Length - 1)), RecordCount = rows, Region = new PivotCulture(polish ? SheetCulture.Polish : SheetCulture.English, false),
            Rows = new Lazy<PivotRecords?>(records), Fields = Seq<PivotCacheField>.Of(Header.Select((h, i) => new PivotCacheField(h) { Column = i, NumberFormat = i switch { 0 => "yyyy\\-mm\\-dd", 6 => "#,##0.00\\ \"zł\"", _ => "General" } })),
        };
        return new PivotTable("Tabela przestawna1") { Key = 1, Cache = cache, Fields = Seq<PivotField>.Of(Header.Select(_ => new PivotField())) };
    }

    public static ResourceDictionary Theme(string name) => TestTheme.Of(name switch { "Graphite" => Palettes.Graphite, "Aurora" => Palettes.Aurora, _ => Palettes.Daylight });

    public const int Date = 0, Region = 1, City = 2, Product = 3, Seller = 4, Pieces = 5, Amount = 6;
}
