using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>Small pieces of spreadsheet XML: cell addresses, numbers, texts.</summary>
internal static class XlsXml
{
    public const int LastRow = 0xFFFF, LastColumn = 0xFF, NewLastRow = 1048575, NewLastColumn = 16383;

    public static string Column(int column)
    {
        Span<char> letters = stackalloc char[4];
        var at = 4;
        for (var c = column + 1; c > 0; c = (c - 1) / 26) letters[--at] = (char)('A' + (c - 1) % 26);
        return new string(letters[at..]);
    }

    public static string Cell(int row, int column) => Column(column) + (row + 1).ToString(CultureInfo.InvariantCulture);

    /// <summary>An area; one that covered a whole row or column of the old, smaller sheet still does.</summary>
    public static string Area(int row1, int row2, int column1, int column2)
    {
        if (row1 == 0 && row2 >= LastRow) row2 = NewLastRow;
        if (column1 == 0 && column2 >= LastColumn) column2 = NewLastColumn;
        return row1 == row2 && column1 == column2 ? Cell(row1, column1) : Cell(row1, column1) + ":" + Cell(row2, column2);
    }

    public static string Number(double d) => double.IsFinite(d) ? d.ToString("R", CultureInfo.InvariantCulture) : "0";

    public static string Error(int code) => code switch
    {
        0x00 => "#NULL!", 0x07 => "#DIV/0!", 0x0F => "#VALUE!", 0x17 => "#REF!", 0x1D => "#NAME?", 0x24 => "#NUM!", _ => "#N/A",
    };

    /// <summary>A cell text as content: control characters are written the way Excel does (_x000D_).</summary>
    public static string Text(string s)
    {
        var plain = true;
        for (var i = 0; i < s.Length && plain; i++) plain = (s[i] >= ' ' || s[i] is '\n' or '\t') && s[i] != '_';
        if (!plain)
        {
            var sb = new StringBuilder(s.Length + 16);
            for (var i = 0; i < s.Length; i++)
            {
                if (s[i] < ' ' && s[i] is not ('\n' or '\t')) sb.Append("_x").Append(((int)s[i]).ToString("X4", CultureInfo.InvariantCulture)).Append('_');
                else if (s[i] == '_' && i + 6 < s.Length && s[i + 1] == 'x' && s[i + 6] == '_' && s.AsSpan(i + 2, 4).IndexOfAnyExcept("0123456789abcdefABCDEF") < 0) sb.Append("_x005F_");
                else sb.Append(s[i]);
            }
            s = sb.ToString();
        }
        return XmlText.Content(s);
    }

    /// <summary>The attribute that keeps outer spaces, where a text has some.</summary>
    public static string Space(string s) => s.Length > 0 && (char.IsWhiteSpace(s[0]) || char.IsWhiteSpace(s[^1]) || s.Contains('\n')) ? " xml:space=\"preserve\"" : "";

    public static string Attr(string s) => XmlText.Attr(s);

    public static string Double(double d) => d.ToString("0.################", CultureInfo.InvariantCulture);
}
