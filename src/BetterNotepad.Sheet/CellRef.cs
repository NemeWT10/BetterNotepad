using System.Globalization;

namespace BetterNotepad.Sheet;

/// <summary>A cell by zero-based row and column (A1 = 0, 0).</summary>
public readonly record struct CellRef(int Row, int Column) : IComparable<CellRef>
{
    public const int MaxRows = 1048576, MaxColumns = 16384;

    public override string ToString() => ColumnName(Column) + (Row + 1).ToString(CultureInfo.InvariantCulture);

    public int CompareTo(CellRef o) => Row != o.Row ? Row.CompareTo(o.Row) : Column.CompareTo(o.Column);

    /// <summary>0 → "A", 26 → "AA".</summary>
    public static string ColumnName(int column)
    {
        Span<char> b = stackalloc char[4];
        var i = 4;
        for (var c = column + 1; c > 0; c = (c - 1) / 26) b[--i] = (char)('A' + (c - 1) % 26);
        return b[i..].ToString();
    }

    /// <summary>"B7" or "$B$7"; null when it is not a cell address.</summary>
    public static CellRef? Parse(ReadOnlySpan<char> s)
    {
        int i = 0, col = 0, row = 0;
        if (i < s.Length && s[i] == '$') i++;
        var from = i;
        while (i < s.Length && char.IsAsciiLetter(s[i]) && i - from < 3) col = col * 26 + (s[i++] & ~0x20) - 'A' + 1;
        if (i == from) return null;
        if (i < s.Length && s[i] == '$') i++;
        from = i;
        while (i < s.Length && char.IsAsciiDigit(s[i]) && i - from < 7) row = row * 10 + s[i++] - '0';
        return i == from || i < s.Length || col > MaxColumns || row is 0 or > MaxRows ? null : new CellRef(row - 1, col - 1);
    }
}

/// <summary>A block of cells, both corners inclusive. Whole columns / rows reach to the last possible one.</summary>
public readonly record struct CellRange(int Top, int Left, int Bottom, int Right)
{
    public CellRange(CellRef c) : this(c.Row, c.Column, c.Row, c.Column) { }

    public static CellRange Between(CellRef a, CellRef b) => new(Math.Min(a.Row, b.Row), Math.Min(a.Column, b.Column), Math.Max(a.Row, b.Row), Math.Max(a.Column, b.Column));

    public int Rows => Bottom - Top + 1;
    public int Columns => Right - Left + 1;
    public bool IsSingle => Top == Bottom && Left == Right;
    public CellRef TopLeft => new(Top, Left);

    public bool Contains(int row, int column) => row >= Top && row <= Bottom && column >= Left && column <= Right;
    public bool Intersects(CellRange o) => Left <= o.Right && o.Left <= Right && Top <= o.Bottom && o.Top <= Bottom;
    public CellRange Union(CellRange o) => new(Math.Min(Top, o.Top), Math.Min(Left, o.Left), Math.Max(Bottom, o.Bottom), Math.Max(Right, o.Right));

    public override string ToString() => IsSingle ? TopLeft.ToString() : $"{TopLeft}:{new CellRef(Bottom, Right)}";

    /// <summary>"A1", "A1:C3", "A:C", "2:5" (with or without $).</summary>
    public static CellRange? Parse(ReadOnlySpan<char> s)
    {
        var colon = s.IndexOf(':');
        if (colon < 0) return CellRef.Parse(s) is { } one ? new CellRange(one) : null;
        ReadOnlySpan<char> a = s[..colon], b = s[(colon + 1)..];
        if (CellRef.Parse(a) is { } x && CellRef.Parse(b) is { } y) return Between(x, y);
        if (Column(a) is { } c1 && Column(b) is { } c2) return new CellRange(0, Math.Min(c1, c2), CellRef.MaxRows - 1, Math.Max(c1, c2));
        if (Row(a) is { } r1 && Row(b) is { } r2) return new CellRange(Math.Min(r1, r2), 0, Math.Max(r1, r2), CellRef.MaxColumns - 1);
        return null;

        static int? Column(ReadOnlySpan<char> t) => t.TrimStart('$') is { Length: > 0 } n && CellRef.Parse(string.Concat(n, "1")) is { } c ? c.Column : null;

        static int? Row(ReadOnlySpan<char> t) => int.TryParse(t.TrimStart('$'), NumberStyles.None, CultureInfo.InvariantCulture, out var r) && r is > 0 and <= CellRef.MaxRows ? r - 1 : null;
    }
}
