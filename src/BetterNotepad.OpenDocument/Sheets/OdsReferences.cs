using System.Globalization;
using System.Text;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>One corner of a reference: a cell, a whole column (Row -1) or a whole row (Column -1).</summary>
internal readonly record struct OdsCorner(int Row, int Column, bool RowFixed, bool ColumnFixed);

/// <summary>A reference of OpenDocument taken apart: "$'My sheet'.A1:.B$2".</summary>
/// <param name="File">Address of another file; null for this one.</param>
/// <param name="Sheet">Null when the reference names none: the sheet of the formula.</param>
/// <param name="LastSheet">The other end of a row of sheets.</param>
internal sealed record OdsReference(string? File, string? Sheet, string? LastSheet, OdsCorner A, OdsCorner? B)
{
    public const int Rows = 1 << 20, Columns = 1 << 14;

    /// <summary>Null for something that is no reference, or one to cells that were deleted.</summary>
    public static OdsReference? Parse(ReadOnlySpan<char> s)
    {
        var i = 0;
        if (Part(s, ref i) is not { } first) return null;
        if (i == s.Length) return new OdsReference(first.File, first.Sheet, null, first.Corner, null);
        if (s[i] != ':') return null;
        i++;
        if (Part(s, ref i) is not { } second || i != s.Length) return null;
        // "A" and "1" stand only in pairs
        if ((first.Corner.Row < 0) != (second.Corner.Row < 0) || (first.Corner.Column < 0) != (second.Corner.Column < 0)) return null;
        return new OdsReference(first.File, first.Sheet, second.Sheet is { } last && !last.Equals(first.Sheet, StringComparison.OrdinalIgnoreCase) ? last : null, first.Corner, second.Corner);
    }

    private static (string? File, string? Sheet, OdsCorner Corner)? Part(ReadOnlySpan<char> s, ref int i)
    {
        string? file = null, sheet = null;
        if (i < s.Length && s[i] == '\'' && Quoted(s, ref i) is { } name)
        {
            if (i < s.Length && s[i] == '#') (file, i) = (name, i + 1);
            else sheet = name;
        }
        if (sheet is null)
        {
            if (i < s.Length && s[i] == '$' && (i + 1 < s.Length && s[i + 1] == '\'' || Point(s, i) >= 0)) i++;
            if (i < s.Length && s[i] == '\'')
            {
                sheet = Quoted(s, ref i);
                if (sheet is null) return null;
            }
            else if (Point(s, i) is >= 0 and var point)
            {
                if (point > i) sheet = s[i..point].ToString();
                i = point;
            }
        }
        if (i < s.Length && s[i] == '.') i++;
        else if (sheet is not null) return null;
        return Corner(s, ref i) is { } corner ? (file, sheet, corner) : null;
    }

    /// <summary>The point between sheet and cell of the part that starts here; -1 when it has none.</summary>
    private static int Point(ReadOnlySpan<char> s, int from)
    {
        var last = -1;
        for (var i = from; i < s.Length && s[i] != ':' && s[i] != '\''; i++)
            if (s[i] == '.') last = i;
        return last;
    }

    private static string? Quoted(ReadOnlySpan<char> s, ref int i)
    {
        var sb = new StringBuilder();
        for (var k = i + 1; k < s.Length; k++)
        {
            if (s[k] != '\'') sb.Append(s[k]);
            else if (k + 1 < s.Length && s[k + 1] == '\'') sb.Append(s[k++]);
            else
            {
                i = k + 1;
                return sb.ToString();
            }
        }
        return null;
    }

    private static OdsCorner? Corner(ReadOnlySpan<char> s, ref int i)
    {
        bool columnFixed = false, rowFixed = false;
        int column = 0, row = 0, k = i;
        if (k < s.Length && s[k] == '$') (columnFixed, k) = (true, k + 1);
        var letters = k;
        while (k < s.Length && char.IsAsciiLetter(s[k]) && k - letters < 4) column = column * 26 + (s[k++] | 0x20) - 'a' + 1;
        if (k == letters) (rowFixed, columnFixed) = (columnFixed, false);
        else if (k < s.Length && s[k] == '$') (rowFixed, k) = (true, k + 1);
        var digits = k;
        while (k < s.Length && char.IsAsciiDigit(s[k]) && k - digits < 8) row = row * 10 + s[k++] - '0';
        if (k == letters || (k == digits && rowFixed) || column > Columns || (k > digits && row is 0 or > Rows)) return null;
        i = k;
        return new OdsCorner(k == digits ? -1 : row - 1, digits == letters || column == 0 ? -1 : column - 1, rowFixed, columnFixed);
    }

    // ───────────── as Excel writes it ─────────────

    /// <summary>
    /// The text for a formula of Excel. Relative parts move by a distance: names and rules are written for one cell and Excel wants them for
    /// another.
    /// </summary>
    /// <param name="book">The number of another file, "[1]"; "" for this one.</param>
    public string ToExcel(string book = "", int rows = 0, int columns = 0)
    {
        var sb = new StringBuilder(24);
        if (Sheet is not null)
        {
            var name = book + Sheet + (LastSheet is null ? "" : ":" + LastSheet);
            if (NeedsQuotes(Sheet) || LastSheet is not null && NeedsQuotes(LastSheet)) sb.Append('\'').Append(name.Replace("'", "''")).Append("'!");
            else sb.Append(name).Append('!');
        }
        var a = Move(A, rows, columns);
        if (B is not { } end) return Add(sb, a).ToString();
        var b = Move(end, rows, columns);
        if (LastSheet is not null && a == b) return Add(sb, a).ToString();
        // all rows: the column alone; all columns (1024 in files of older versions): the row alone
        if (a.Row == 0 && b.Row == Rows - 1) (a, b) = (a with { Row = -1 }, b with { Row = -1 });
        else if (a.Column == 0 && b.Column is Columns - 1 or 1023 && a.Row >= 0) (a, b) = (a with { Column = -1 }, b with { Column = -1 });
        return Add(Add(sb, a).Append(':'), b).ToString();
    }

    private static OdsCorner Move(OdsCorner c, int rows, int columns)
    {
        static int Wrap(int v, int size) => ((v % size) + size) % size;
        if (rows != 0 && !c.RowFixed && c.Row >= 0) c = c with { Row = Wrap(c.Row + rows, Rows) };
        if (columns != 0 && !c.ColumnFixed && c.Column >= 0) c = c with { Column = Wrap(c.Column + columns, Columns) };
        return c;
    }

    private static StringBuilder Add(StringBuilder sb, OdsCorner c)
    {
        if (c.Column >= 0) sb.Append(c.ColumnFixed ? "$" : "").Append(ColumnName(c.Column));
        if (c.Row >= 0) sb.Append(c.RowFixed ? "$" : "").Append(c.Row + 1);
        return sb;
    }

    public static string ColumnName(int column)
    {
        Span<char> letters = stackalloc char[4];
        var at = 4;
        for (var c = column + 1; c > 0; c = (c - 1) / 26) letters[--at] = (char)('A' + (c - 1) % 26);
        return new string(letters[at..]);
    }

    /// <summary>"Sheet1!", "'My sheet'!".</summary>
    public static string Prefix(string sheet) => NeedsQuotes(sheet) ? "'" + sheet.Replace("'", "''") + "'!" : sheet + "!";

    /// <summary>True when a sheet name has to stand in apostrophes in a formula of Excel.</summary>
    public static bool NeedsQuotes(string sheet)
    {
        if (sheet.Length == 0 || !(char.IsLetter(sheet[0]) || sheet[0] == '_')) return true;
        foreach (var c in sheet)
            if (!char.IsLetterOrDigit(c) && c is not ('_' or '.')) return true;
        // names that read like a cell: A1, R1C1
        var letters = sheet.TakeWhile(char.IsAsciiLetter).Count();
        return (letters is >= 1 and <= 3 && letters < sheet.Length && sheet[letters..].All(char.IsAsciiDigit)) || sheet[0] is 'r' or 'R' or 'c' or 'C' && sheet[1..].All(static c => char.IsAsciiDigit(c) || c is 'c' or 'C')
            || sheet.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || sheet.Equals("FALSE", StringComparison.OrdinalIgnoreCase);
    }

    // ───────────── lists of areas ─────────────

    /// <summary>The areas of an attribute: "Sheet1.A1:Sheet1.B2 'My sheet'.D4", separated by blanks outside of apostrophes.</summary>
    public static List<OdsReference> List(string? s)
    {
        var list = new List<OdsReference>();
        if (s is null) return list;
        var (from, quoted) = (0, false);
        for (var i = 0; i <= s.Length; i++)
        {
            if (i < s.Length && s[i] == '\'') quoted = !quoted;
            if (i < s.Length && (quoted || s[i] != ' ')) continue;
            if (i > from && Parse(s.AsSpan(from, i - from)) is { } r) list.Add(r);
            from = i + 1;
        }
        return list;
    }

    /// <summary>First and last row and column, all ends included, whatever order they are written in.</summary>
    public (int Row1, int Column1, int Row2, int Column2) Bounds
    {
        get
        {
            var b = B ?? A;
            int row1 = Math.Max(0, A.Row), row2 = b.Row < 0 ? Rows - 1 : b.Row, column1 = Math.Max(0, A.Column), column2 = b.Column < 0 ? Columns - 1 : b.Column;
            return (Math.Min(row1, row2), Math.Min(column1, column2), Math.Max(row1, row2), Math.Max(column1, column2));
        }
    }

    public static string Area(int row1, int column1, int row2, int column2)
    {
        static string Cell(int row, int column) => ColumnName(column) + (row + 1).ToString(CultureInfo.InvariantCulture);
        return row1 == row2 && column1 == column2 ? Cell(row1, column1) : Cell(row1, column1) + ":" + Cell(row2, column2);
    }
}
