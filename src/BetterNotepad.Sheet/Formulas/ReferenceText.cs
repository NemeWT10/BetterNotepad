using System.Globalization;
using System.Text;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>Writes references back to text.</summary>
public static class ReferenceText
{
    /// <summary>True when a sheet name has to stand in apostrophes.</summary>
    public static bool NeedsQuotes(string sheet)
    {
        if (sheet.Length == 0) return false;
        if (char.IsAsciiDigit(sheet[0]) || sheet[0] == '.') return true;
        foreach (var c in sheet)
            if (!char.IsLetterOrDigit(c) && c is not ('_' or '.')) return true;
        // A name that reads as a cell or a boolean must be quoted too.
        return CellRef.Parse(sheet) is not null || Tokenizer.IsBool(sheet, out _);
    }

    public static string Prefix(string? book, string? sheet, string? last)
    {
        if (book is null && sheet is null) return "";
        var quote = sheet is not null && (NeedsQuotes(sheet) || last is not null && NeedsQuotes(last)) || book is { Length: > 0 } && book[0] != '[';
        var body = (book ?? "") + sheet + (last is null ? "" : ":" + last);
        return quote ? "'" + body.Replace("'", "''") + "'!" : body + "!";
    }

    /// <summary>The reference with all parts as they are (absolute positions).</summary>
    public static string Write(RefInfo r)
    {
        var sb = new StringBuilder(Prefix(r.Book, r.Sheet, r.LastSheet));
        var to = r.Trim switch { RefTrim.None => ":", RefTrim.Leading => ".:", RefTrim.Trailing => ":.", _ => ".:." };
        switch (r.Kind)
        {
            case RefKind.Invalid: sb.Append("#REF!"); break;
            case RefKind.Cell: Corner(sb, r.A, true, true); break;
            case RefKind.Range: Corner(sb, r.A, true, true); sb.Append(to); Corner(sb, r.B, true, true); break;
            case RefKind.Columns: Corner(sb, r.A, false, true); sb.Append(to); Corner(sb, r.B, false, true); break;
            case RefKind.Rows: Corner(sb, r.A, true, false); sb.Append(to); Corner(sb, r.B, true, false); break;
        }
        return sb.ToString();
    }

    /// <summary>The function files write around a reference whose empty edges are left out.</summary>
    internal static string? TrimFunction(RefTrim trim) => trim switch { RefTrim.Leading => "_TRO_LEADING", RefTrim.Trailing => "_TRO_TRAILING", RefTrim.Leading | RefTrim.Trailing => "_TRO_ALL", _ => null };

    internal static RefTrim TrimOf(string function) =>
        !function.StartsWith("_TRO_", StringComparison.OrdinalIgnoreCase) ? RefTrim.None : function[5..].ToUpperInvariant() switch { "LEADING" => RefTrim.Leading, "TRAILING" => RefTrim.Trailing, "ALL" => RefTrim.Leading | RefTrim.Trailing, _ => RefTrim.None };

    private static void Corner(StringBuilder sb, RefPart p, bool row, bool column)
    {
        if (column)
        {
            if (p.ColumnAbsolute) sb.Append('$');
            sb.Append(CellRef.ColumnName(p.Column));
        }
        if (row)
        {
            if (p.RowAbsolute) sb.Append('$');
            sb.Append((p.Row + 1).ToString(CultureInfo.InvariantCulture));
        }
    }
}
