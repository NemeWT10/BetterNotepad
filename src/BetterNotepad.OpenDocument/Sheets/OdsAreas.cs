namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>Cells that share something (a validation, a condition): added row by row, kept as few rectangles.</summary>
internal sealed class OdsAreas
{
    private readonly Dictionary<string, List<(int Row1, int Column1, int Row2, int Column2)>> _areas = new(StringComparer.Ordinal);

    public IEnumerable<string> Keys => _areas.Keys;

    public IReadOnlyList<(int Row1, int Column1, int Row2, int Column2)> this[string key] => _areas.TryGetValue(key, out var list) ? list : [];

    public void Add(string key, int row1, int column1, int row2, int column2)
    {
        if (!_areas.TryGetValue(key, out var list)) _areas[key] = list = [];
        // the run before it in the same row
        if (list.Count > 0 && list[^1] is var last && last.Row1 == row1 && last.Row2 == row2 && last.Column2 == column1 - 1)
        {
            list[^1] = last with { Column2 = column2 };
            Join(list);
            return;
        }
        list.Add((row1, column1, row2, column2));
        Join(list);
    }

    /// <summary>The last rectangle becomes part of one that ends right above it.</summary>
    private static void Join(List<(int Row1, int Column1, int Row2, int Column2)> list)
    {
        var last = list[^1];
        for (var i = list.Count - 2; i >= 0 && i >= list.Count - 40; i--)
        {
            var a = list[i];
            if (a.Row2 != last.Row1 - 1 || a.Column1 != last.Column1 || a.Column2 != last.Column2) continue;
            list[i] = a with { Row2 = last.Row2 };
            list.RemoveAt(list.Count - 1);
            return;
        }
    }

    public static string Text(IEnumerable<(int Row1, int Column1, int Row2, int Column2)> areas) => string.Join(' ', areas.Select(static a => OdsReference.Area(a.Row1, a.Column1, a.Row2, a.Column2)));
}
