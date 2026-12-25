using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>A sheet as the workbook lists it.</summary>
internal sealed record XlsSheetInfo(string Name, int Position, int Visibility, int Kind)
{
    /// <summary>Worksheet; the others are macro sheets (1), chart sheets (2) and code (6).</summary>
    public bool IsWorksheet => Kind == 0;

    public bool IsChart => Kind == 2;
}

/// <summary>What a formula can point to outside its own sheet: this workbook, add-in functions, or another file.</summary>
internal sealed class XlsLink
{
    public bool Self, AddIn;

    /// <summary>The path of another workbook; null for links to other programs (DDE, OLE), which are not carried over.</summary>
    public string? Path;

    public string[] Sheets = [];
    public readonly List<(string Name, int Sheet)> Names = [];

    /// <summary>The last known values of the cells that are used: sheet, row, column, XML of the value.</summary>
    public readonly List<(int Sheet, int Row, int Column, string Type, string Value)> Values = [];

    /// <summary>The number of the part in the new file, 0 when it gets none.</summary>
    public int Number;
}

/// <summary>A defined name. Built-in names and hidden function names come through here too.</summary>
internal sealed record XlsName(string Text, bool BuiltIn, bool Hidden, bool Macro, int Sheet, byte[] Tokens, int TokenLength);

/// <summary>The part of an .xls that belongs to all sheets: texts, styles, names, links to other files.</summary>
internal sealed class XlsBook
{
    private static readonly string[] BuiltInNames =
        ["Consolidate_Area", "Auto_Open", "Auto_Close", "Extract", "Database", "Criteria", "Print_Area", "Print_Titles", "Recorder", "Data_Form", "Auto_Activate", "Auto_Deactivate", "Sheet_Title", "_FilterDatabase"];

    public byte[] Data { get; }
    public List<BiffRecord> Records { get; }

    public readonly List<XlsSheetInfo> Sheets = [];
    public readonly List<(string Text, TextRun[] Runs)> Texts = [];
    public readonly List<XlsLink> Links = [];
    public readonly List<(int Link, int First, int Last)> SheetRefs = [];
    public readonly List<XlsName> Names = [];
    public readonly List<BiffRecord> Drawings = [];
    public readonly XlsStyles Styles;

    public bool Date1904, StructureLocked, WindowsLocked, ReadOnlyRecommended;
    public int Password, WritePassword;
    public BiffRecord? Window;

    /// <summary>The theme, when the file carries one of its own.</summary>
    public string? ThemeXml;

    /// <summary>The colors theme numbers stand for.</summary>
    public Theme? Theme;

    public XlsBook(byte[] data)
    {
        Data = data;
        Records = Biff.Records(data, 0);
        var end = Records.FindIndex(r => r.Type == Biff.Eof);
        if (end < 0) throw new InvalidDataException("The workbook is cut short.");
        Styles = new XlsStyles(this);
        // the theme stands behind the styles that use its colors
        if (Records.FindIndex(0, end, r => r.Type == Biff.Theme) is >= 0 and var theme) ReadTheme(Records[theme], theme);
        for (var i = 1; i < end; i++) Read(Records[i], i);
        Styles.Finish();
    }

    public BiffReader Reader(BiffRecord r) => new(Data, r);

    private void Read(BiffRecord record, int index)
    {
        var r = Reader(record);
        switch (record.Type)
        {
            case Biff.BoundSheet:
                var position = r.I32();
                var visibility = r.U8() & 3;
                var kind = r.U8();
                Sheets.Add(new XlsSheetInfo(r.ShortText(), position, visibility, kind));
                break;
            case Biff.Sst:
                r.Skip(4);
                for (var n = r.U32(); n > 0 && !r.AtEnd; n--)
                {
                    var text = r.Text(r.U16(), out var runs);
                    Texts.Add((text, runs));
                }
                break;
            case Biff.SupBook: ReadLink(r, record); break;
            case Biff.ExternName when Links.Count > 0: ReadLinkedName(r, Links[^1]); break;
            case Biff.Crn when Links.Count > 0: ReadLinkedValues(r, index); break;
            case Biff.ExternSheet:
                for (var n = r.U16(); n > 0; n--) SheetRefs.Add((r.U16(), r.I16(), r.I16()));
                break;
            case Biff.Name: ReadName(r); break;
            case Biff.Date1904: Date1904 = r.U16() != 0; break;
            case Biff.Protect: StructureLocked = r.U16() != 0; break;
            case Biff.WindowProtect: WindowsLocked = r.U16() != 0; break;
            case Biff.Password: Password = r.U16(); break;
            case Biff.FileSharing:
                ReadOnlyRecommended = r.U16() != 0;
                WritePassword = r.U16();
                break;
            case Biff.Window1: Window ??= record; break;
            case Biff.MsoDrawingGroup: Drawings.Add(record); break;
            default: Styles.Read(record, r); break;
        }
    }

    // ───────────── names ─────────────

    private void ReadName(BiffReader r)
    {
        var flags = r.U16();
        r.Skip(1);
        var length = r.U8();
        var tokenLength = r.U16();
        r.Skip(2);
        var sheet = r.U16();
        r.Skip(4);
        var text = r.Characters(length, (r.U8() & 1) != 0);
        var builtIn = (flags & 0x20) != 0;
        if (builtIn) text = text.Length == 1 && text[0] < BuiltInNames.Length ? BuiltInNames[text[0]] : text;
        var macro = (flags & 0x0E) != 0 || (builtIn && text.StartsWith("Auto_", StringComparison.Ordinal));
        Names.Add(new XlsName(text, builtIn, (flags & 0x01) != 0, macro, sheet, r.Bytes(r.Left), tokenLength));
    }

    // ───────────── other files ─────────────

    private void ReadLink(BiffReader r, BiffRecord record)
    {
        var link = new XlsLink();
        Links.Add(link);
        var sheets = r.U16();
        var length = r.U16();
        if (record.Length == 4 && length is 0x0401 or 0x3A01)
        {
            (link.Self, link.AddIn) = (length == 0x0401, length == 0x3A01);
            return;
        }
        var path = r.Text(length);
        // a path with the separator but without sheets is a program and its topic, not a workbook
        if (sheets == 0 || path.Length < 2) return;
        link.Path = DecodePath(path);
        var names = new List<string>();
        for (var i = 0; i < sheets; i++) names.Add(r.LongText());
        link.Sheets = [.. names];
    }

    /// <summary>Paths are stored with control characters in place of drives and folders.</summary>
    private static string DecodePath(string path)
    {
        if (path[0] != '\u0001') return path;
        var sb = new StringBuilder();
        for (var i = 1; i < path.Length; i++)
        {
            switch (path[i])
            {
                case '\u0001' when i + 1 < path.Length:
                    i++;
                    if (path[i] == '@') sb.Append(@"\\");
                    else sb.Append(path[i]).Append(@":\");
                    break;
                case '\u0002' or '\u0003': sb.Append('\\'); break;
                case '\u0004': sb.Append(@"..\"); break;
                case '\u0005' when i + 1 < path.Length:
                    i++; // a web address follows, its length in front
                    break;
                case < ' ': break;
                default: sb.Append(path[i]); break;
            }
        }
        return sb.ToString();
    }

    private static void ReadLinkedName(BiffReader r, XlsLink link)
    {
        r.Skip(2);
        var sheet = r.U16();
        r.Skip(2);
        link.Names.Add((r.ShortText(), sheet));
    }

    private void ReadLinkedValues(BiffReader r, int index)
    {
        // the record that says which sheet the values are from stands before them
        var at = index - 1;
        while (at > 0 && Records[at].Type == Biff.Crn) at--;
        if (Records[at].Type != Biff.Xct || Links[^1].Path is null) return;
        var from = Reader(Records[at]);
        from.Skip(2);
        var sheet = from.U16();
        int last = r.U8(), first = r.U8(), row = r.U16();
        for (var c = first; c <= last; c++)
        {
            switch (r.U8())
            {
                case 1: Links[^1].Values.Add((sheet, row, c, "n", XlsXml.Number(r.F64()))); break;
                case 2: Links[^1].Values.Add((sheet, row, c, "str", r.LongText())); break;
                case 4: Links[^1].Values.Add((sheet, row, c, "b", r.U8() != 0 ? "1" : "0")); r.Skip(7); break;
                case 0x10: Links[^1].Values.Add((sheet, row, c, "e", XlsXml.Error(r.U8()))); r.Skip(7); break;
                default: r.Skip(8); break;
            }
        }
    }

    // ───────────── theme ─────────────

    private void ReadTheme(BiffRecord record, int index)
    {
        if (record.Length < 16) return;
        var r = Reader(record);
        r.Skip(16);
        // without a package behind it, the number means the standard theme of Excel 2007
        if (record.Length < 20 || Data[record.At + 16] != 'P') return;
        var zip = new List<byte>(r.Bytes(r.Left));
        for (var i = index + 1; i < Records.Count && Records[i].Type is Biff.ContinueFrt12 or Biff.Continue; i++)
            zip.AddRange(Data.AsSpan((Records[i].At + (Records[i].Type == Biff.ContinueFrt12 ? 12 : 0))..Records[i].End));
        ThemeXml = EmbeddedPackage.Theme([.. zip]);
        if (ThemeXml is not null) Theme = Theme.Parse(XmlParser.Parse(ThemeXml));
    }

    // ───────────── formulas ─────────────

    /// <summary>The sheets a reference goes to, ready to stand in front of it ("'My sheet'!"); null when they are gone or out of reach.</summary>
    public string? SheetPrefix(int index)
    {
        if (index >= SheetRefs.Count) return null;
        var (linkIndex, first, last) = SheetRefs[index];
        if (linkIndex >= Links.Count || first < 0 || last < 0) return null;
        var link = Links[linkIndex];
        string? Name(int i) => link.Self ? i < Sheets.Count && !IsDropped(Sheets[i]) ? Sheets[i].Name : null : i < link.Sheets.Length ? link.Sheets[i] : null;
        if (Name(first) is not { } a || Name(last) is not { } b || (!link.Self && link.Number == 0)) return null;
        var file = link.Self ? "" : $"[{link.Number}]";
        var text = a == b ? file + a : file + a + ":" + b;
        return NeedsQuotes(a) || NeedsQuotes(b) || !link.Self ? "'" + text.Replace("'", "''") + "'!" : text + "!";
    }

    /// <summary>Whether a reference leaves this workbook.</summary>
    public bool IsOutside(int index) => index < SheetRefs.Count && SheetRefs[index].Link < Links.Count && !Links[SheetRefs[index].Link].Self;

    /// <summary>Macro sheets and code are left behind.</summary>
    public static bool IsDropped(XlsSheetInfo s) => s is { IsWorksheet: false, IsChart: false };

    public static bool NeedsQuotes(string sheet)
    {
        if (sheet.Length == 0 || !(char.IsLetter(sheet[0]) || sheet[0] == '_')) return true;
        foreach (var c in sheet)
            if (!char.IsLetterOrDigit(c) && c is not ('_' or '.')) return true;
        // names that read like a cell: A1, R1C1
        var letters = sheet.TakeWhile(char.IsAsciiLetter).Count();
        return (letters is >= 1 and <= 3 && letters < sheet.Length && sheet[letters..].All(char.IsAsciiDigit)) || sheet[0] is 'r' or 'R' or 'c' or 'C' && sheet[1..].All(c => char.IsAsciiDigit(c) || c is 'c' or 'C');
    }

    /// <summary>A name in a formula; null when it stands for a macro, which is left behind.</summary>
    public string? NameOf(int number) => number < 1 || number > Names.Count ? null
        : Names[number - 1] switch
        {
            { BuiltIn: true } n => "_xlnm." + n.Text,
            { Macro: true } n when !n.Text.StartsWith("_xl", StringComparison.Ordinal) => null,
            var n => Modern(n.Text),
        };

    /// <summary>Functions that came with Excel 2007 are marked as foreign in an .xls and are at home in an .xlsx.</summary>
    private static string Modern(string name) => name.StartsWith("_xlfn.", StringComparison.Ordinal)
        && (name[6..] is "IFERROR" or "COUNTIFS" or "SUMIFS" or "AVERAGEIF" or "AVERAGEIFS" or "CUBEVALUE" or "CUBEMEMBER" or "CUBEMEMBERPROPERTY" or "CUBERANKEDMEMBER" or "CUBEKPIMEMBER" or "CUBESET" or "CUBESETCOUNT")
        ? name[6..] : name;

    /// <summary>A name from an add-in, another workbook, or a sheet of this one.</summary>
    public string? LinkedNameOf(int sheetRef, int number)
    {
        if (sheetRef >= SheetRefs.Count || SheetRefs[sheetRef].Link >= Links.Count) return null;
        var link = Links[SheetRefs[sheetRef].Link];
        if (link.Self) return NameOf(number);
        if (number < 1 || number > link.Names.Count) return null;
        return link.AddIn ? XlsFunctions.AddInName(link.Names[number - 1].Name) : link.Number > 0 ? $"[{link.Number}]!{link.Names[number - 1].Name}" : null;
    }
}
