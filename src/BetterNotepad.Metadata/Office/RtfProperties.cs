using System.Globalization;
using System.Text;

namespace BetterNotepad.Metadata;

/// <summary>
/// Properties of Rich Text files: the \info group, the user's own properties, the name of the program that wrote the file and the path of
/// its template. Only these groups are ever touched; every other byte of the file stays.
/// </summary>
internal static class RtfProperties
{
    private const string Prefix = "office.", CustomPrefix = "office.custom.";
    private const int MaxDepth = 100;

    private sealed record Field(string Key, string Word, MetadataValueKind Kind, bool Editable, bool Sensitive, bool AlwaysShow);

    private static readonly Field[] Fields =
    [
        new("Title", "title", MetadataValueKind.Text, true, false, true),
        new("Subject", "subject", MetadataValueKind.Text, true, false, true),
        new("Author", "author", MetadataValueKind.Text, true, true, true),
        new("Keywords", "keywords", MetadataValueKind.Text, true, false, true),
        new("Comments", "doccomm", MetadataValueKind.Text, true, true, true),
        new("LastModifiedBy", "operator", MetadataValueKind.Text, true, true, true),
        new("Created", "creatim", MetadataValueKind.DateTime, true, false, true),
        new("Modified", "revtim", MetadataValueKind.DateTime, true, false, true),
        new("LastPrinted", "printim", MetadataValueKind.DateTime, true, false, false),
        new("Category", "category", MetadataValueKind.Text, true, false, true),
        new("Company", "company", MetadataValueKind.Text, true, true, true),
        new("Manager", "manager", MetadataValueKind.Text, true, true, true),
        new("HyperlinkBase", "hlinkbase", MetadataValueKind.Text, true, true, false),
        new("Revision", "version", MetadataValueKind.Number, true, false, false),
        new("TotalTime", "edmins", MetadataValueKind.Number, false, false, false),
        new("Pages", "nofpages", MetadataValueKind.Number, false, false, false),
        new("Words", "nofwords", MetadataValueKind.Number, false, false, false),
        new("Characters", "nofchars", MetadataValueKind.Number, false, false, false),
        new("CharactersWithSpaces", "nofcharsws", MetadataValueKind.Number, false, false, false),
    ];

    /// <summary>Groups in front of the text; the properties stand behind them.</summary>
    private static readonly HashSet<string> Front = new(StringComparer.Ordinal)
    {
        "fonttbl", "filetbl", "colortbl", "defchp", "defpap", "stylesheet", "listtable", "listoverridetable", "listpicture", "revtbl", "rsidtbl", "mmathPr", "generator", "themedata", "colorschememapping", "latentstyles", "pgptbl", "xmlnstbl",
    };

    /// <summary>A group right below the document or below \info: from its brace to behind the closing one.</summary>
    private readonly record struct Group(string Word, int Start, int End);

    /// <summary>What a file has: whole groups in the order they stand in.</summary>
    private sealed class Map
    {
        public readonly List<Group> Top = [], Info = [];
        public int Page = 1252, InsertAt;
    }

    public static bool Is(ReadOnlySpan<byte> head) => head.StartsWith("{\\rtf"u8);

    // ───────────── finding ─────────────

    private static Map Read(ReadOnlySpan<byte> d)
    {
        var map = new Map();
        var open = new Stack<(string Word, int Start)>();
        var depth = 0;
        var fresh = false; // the group has not said yet what it is
        var began = false; // the text of the document has begun
        for (var i = 0; i < d.Length;)
        {
            switch (d[i])
            {
                case (byte)'{':
                    if (depth == 1 && map.InsertAt == 0) map.InsertAt = i;
                    if (++depth <= MaxDepth) open.Push(("", i));
                    fresh = true;
                    i++;
                    break;
                case (byte)'}':
                    i++;
                    if (depth == 0) break;
                    if (depth-- <= MaxDepth)
                    {
                        var (word, start) = open.Pop();
                        if (depth == 1)
                        {
                            map.Top.Add(new Group(word, start, i));
                            if (!Front.Contains(word) && Token(word) is null) began = true; // formatted text
                            else if (!began) map.InsertAt = i;
                        }
                        else if (depth == 2 && open.Peek().Word == "info") map.Info.Add(new Group(word, start, i));
                    }
                    fresh = false;
                    break;
                case (byte)'\\':
                    var at = i;
                    var (name, number, next) = Word(d, i);
                    i = next;
                    if (name == "bin") i = (int)Math.Min(d.Length, (long)i + Math.Max(0, number ?? 0));
                    else if (name == "*") break;
                    if (fresh && depth <= MaxDepth && open.TryPop(out var top)) open.Push((name, top.Start));
                    fresh = false;
                    if (depth != 1) break;
                    if (name == "ansicpg") map.Page = number ?? 1252;
                    if (name is "pard" or "plain" or "par" or "sectd" or "paperw" or "trowd")
                    {
                        if (map.InsertAt == 0) map.InsertAt = at;
                        began = true;
                    }
                    break;
                default:
                    if (d[i] > 32)
                    {
                        fresh = false;
                        if (depth == 1)
                        {
                            if (map.InsertAt == 0) map.InsertAt = i;
                            began = true;
                        }
                    }
                    i++;
                    break;
            }
        }
        return map;
    }

    /// <summary>The control word at a backslash, its number, and where it ends (with the one space that belongs to it).</summary>
    private static (string Name, int? Number, int Next) Word(ReadOnlySpan<byte> d, int at)
    {
        var i = at + 1;
        if (i >= d.Length) return ("", null, d.Length);
        if (!char.IsAsciiLetter((char)d[i])) return (((char)d[i]).ToString(), null, i + 1);
        while (i < d.Length && i - at < 40 && char.IsAsciiLetter((char)d[i])) i++;
        var name = Encoding.ASCII.GetString(d[(at + 1)..i]);
        var from = i;
        if (i + 1 < d.Length && d[i] == '-' && char.IsAsciiDigit((char)d[i + 1])) i++;
        while (i < d.Length && char.IsAsciiDigit((char)d[i])) i++;
        int? number = i > from && int.TryParse(d[from..i], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var n) ? n : null;
        if (i < d.Length && d[i] == ' ') i++;
        return (name, number, i);
    }

    /// <summary>The text in a group, without what groups inside of it say.</summary>
    private static string Text(ReadOnlySpan<byte> group, int page)
    {
        var encoding = CodePage(page);
        var sb = new StringBuilder();
        var bytes = new List<byte>();
        int depth = 0, skip = 0, replaced = 1;
        void Flush()
        {
            if (bytes.Count > 0) sb.Append(encoding.GetString(bytes.ToArray()));
            bytes.Clear();
        }
        for (var i = 0; i < group.Length;)
        {
            var c = group[i];
            if (c == '{' || c == '}')
            {
                depth += c == '{' ? 1 : -1;
                i++;
            }
            else if (c != '\\')
            {
                if (depth == 1 && c is not ((byte)'\r' or (byte)'\n'))
                {
                    if (skip > 0) skip--;
                    else bytes.Add(c);
                }
                i++;
            }
            else if (i + 3 < group.Length && group[i + 1] == '\'')
            {
                if (depth == 1)
                {
                    if (skip > 0) skip--;
                    else if (byte.TryParse(group.Slice(i + 2, 2), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var b)) bytes.Add(b);
                }
                i += 4;
            }
            else
            {
                var (name, number, next) = Word(group, i);
                i = next;
                if (depth != 1) continue;
                if (name == "u" && number is { } u)
                {
                    Flush();
                    sb.Append((char)(ushort)u);
                    skip = replaced;
                }
                else if (name == "uc") replaced = Math.Max(0, number ?? 1);
                else if (name is "\\" or "{" or "}") bytes.Add((byte)name[0]);
                else if (name == "~") bytes.Add((byte)' ');
                else if (name is "line" or "par") bytes.Add((byte)'\n');
                else if (name == "tab") bytes.Add((byte)'\t');
            }
        }
        Flush();
        return sb.ToString().Trim();
    }

    private static Encoding CodePage(int page)
    {
        try
        {
            return page == 65001 ? Encoding.UTF8 : CodePagesEncodingProvider.Instance.GetEncoding(page) ?? Encoding.Latin1;
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException)
        {
            return Encoding.Latin1;
        }
    }

    // ───────────── show ─────────────

    public static void Read(MetadataReport report, ReadOnlySpan<byte> d)
    {
        var map = Read(d);
        var group = new MetadataGroup(MetadataGroupId.Office);
        foreach (var f in Fields)
        {
            var value = Value(d, map, f);
            if (value.Length == 0 && !f.AlwaysShow) continue;
            group.Entries.Add(new MetadataEntry(Prefix + f.Key, "meta.office." + f.Key, Txt.Clip(value), f.Kind, f.Editable, f.Sensitive && value.Length > 0, f.Key));
        }
        foreach (var (key, word) in new[] { ("Application", "generator"), ("Template", "template") })
            if (map.Top.Find(g => g.Word == word) is { End: > 0 } found && Text(d[found.Start..found.End], map.Page).TrimEnd(';') is { Length: > 0 } text)
                group.Entries.Add(new MetadataEntry(Prefix + key, "meta.office." + key, Txt.Clip(text), MetadataValueKind.Text, false, true, key));
        foreach (var (key, name, value, _, isText) in Custom(d, map))
            group.Entries.Add(new MetadataEntry(key, "meta.office.Custom", Txt.Clip(value), MetadataValueKind.Text, isText, true, name));
        report.Groups.Add(group);
    }

    private static string Value(ReadOnlySpan<byte> d, Map map, Field f)
    {
        if (f.Kind == MetadataValueKind.Number)
        {
            // these are words without a group: {\info…\version3\edmins5
            if (map.Top.Find(static g => g.Word == "info") is not { End: > 0 } info) return "";
            return Numbers(d[info.Start..info.End], f.Word) is { Number: { } n } ? n.ToString(CultureInfo.InvariantCulture) : "";
        }
        if (map.Info.Find(g => g.Word == f.Word) is not { End: > 0 } found) return "";
        var part = d[found.Start..found.End];
        if (f.Kind != MetadataValueKind.DateTime) return Text(part, map.Page);
        int Of(ReadOnlySpan<byte> p, string word, int otherwise) => Numbers(p, word).Number ?? otherwise;
        int year = Of(part, "yr", 0), month = Of(part, "mo", 1), day = Of(part, "dy", 1), hour = Of(part, "hr", 0), minute = Of(part, "min", 0), second = Of(part, "sec", 0);
        if (year is < 1601 or > 9999 || month is < 1 or > 12 || day < 1 || day > DateTime.DaysInMonth(year, month) || hour is < 0 or > 23 || minute is < 0 or > 59 || second is < 0 or > 59) return "";
        return Txt.Iso(new DateTimeOffset(new DateTime(year, month, day, hour, minute, second, DateTimeKind.Local)));
    }

    /// <summary>A word with its number anywhere in a group, and where it stands.</summary>
    private static (int? Number, int Start, int End) Numbers(ReadOnlySpan<byte> group, string word)
    {
        for (var i = 0; i < group.Length;)
        {
            if (group[i] != '\\')
            {
                i++;
                continue;
            }
            var (name, number, next) = Word(group, i);
            if (name == word && number is not null) return (number, i, next);
            i = next;
        }
        return (null, 0, 0);
    }

    /// <summary>{\*\userprops {\propname Client}\proptype30{\staticval ACME}…}</summary>
    private static List<(string Key, string Name, string Value, Group At, bool IsText)> Custom(ReadOnlySpan<byte> d, Map map)
    {
        var list = new List<(string, string, string, Group, bool)>();
        if (map.Top.Find(static g => g.Word == "userprops") is not { End: > 0 } all) return list;
        var used = new HashSet<string>(StringComparer.Ordinal);
        var name = "";
        var isText = true;
        for (int i = all.Start + 1, depth = 1, start = 0; i < all.End;)
        {
            if (d[i] == '{')
            {
                if (depth++ == 1) start = i;
                i++;
            }
            else if (d[i] == '}')
            {
                i++;
                if (--depth != 1) continue;
                var (word, _, _) = Word(d, start + 1);
                if (word == "propname") name = Text(d[start..i], map.Page);
                else if (word == "staticval" && name.Length > 0)
                {
                    var key = CustomPrefix + name;
                    for (var n = 2; !used.Add(key); n++) key = CustomPrefix + name + "#" + n.ToString(CultureInfo.InvariantCulture);
                    list.Add((key, name, Text(d[start..i], map.Page), new Group(word, start, i), isText));
                }
            }
            else if (d[i] == '\\')
            {
                var (word, number, next) = Word(d, i);
                if (word == "proptype" && depth == 1) isText = number == 30;
                i = next;
            }
            else i++;
        }
        return list;
    }

    // ───────────── edit ─────────────

    private static string Written(string text)
    {
        var sb = new StringBuilder();
        foreach (var c in text)
            if (c is '\\' or '{' or '}') sb.Append('\\').Append(c);
            else if (c is >= ' ' and < '\u007F') sb.Append(c);
            else if (c >= ' ') sb.Append("\\u").Append(((short)c).ToString(CultureInfo.InvariantCulture)).Append('?');
            else sb.Append(' ');
        return sb.ToString();
    }

    /// <summary>False when nothing could be changed.</summary>
    public static bool Set(ReadOnlySpan<byte> d, IReadOnlyDictionary<string, string?> changes, SetResult result, Stream output)
    {
        var map = Read(d);
        var info = map.Top.Find(static g => g.Word == "info");
        var edits = new List<(int Start, int End, string Text)>();
        var added = new StringBuilder();
        var custom = Custom(d, map);
        foreach (var (key, given) in changes)
        {
            var value = given?.Trim() ?? "";
            if (key.StartsWith(CustomPrefix, StringComparison.Ordinal))
            {
                var own = custom.Find(c => c.Key == key);
                if (own.Key is null) result.Rejected[key] = "notPresent";
                else if (!own.IsText) result.Rejected[key] = "notEditable";
                else
                {
                    edits.Add((own.At.Start, own.At.End, "{\\staticval\\uc1 " + Written(value) + "}"));
                    result.Applied.Add(key);
                }
                continue;
            }
            if (Array.Find(Fields, f => Prefix + f.Key == key) is not { } field)
            {
                result.Rejected[key] = key is Prefix + "Application" or Prefix + "Template" ? "notEditable" : "unknown";
                continue;
            }
            if (!field.Editable)
            {
                result.Rejected[key] = "notEditable";
                continue;
            }
            string text;
            var old = map.Info.Find(g => g.Word == field.Word);
            if (field.Kind == MetadataValueKind.Number)
            {
                if (value.Length > 0 && !int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out _))
                {
                    result.Rejected[key] = "invalidValue";
                    continue;
                }
                text = value.Length == 0 ? "" : "\\" + field.Word + value;
                if (info.End > 0 && Numbers(d[info.Start..info.End], field.Word) is { Number: not null } at) old = new Group(field.Word, info.Start + at.Start, info.Start + at.End);
            }
            else if (value.Length == 0) text = "";
            else if (field.Kind == MetadataValueKind.DateTime)
            {
                if (!Txt.TryParseIso(value, out var date) || date.ToLocalTime() is not { Year: >= 1601 } t)
                {
                    result.Rejected[key] = "invalidValue";
                    continue;
                }
                text = string.Create(CultureInfo.InvariantCulture, $"{{\\{field.Word}\\yr{t.Year}\\mo{t.Month}\\dy{t.Day}\\hr{t.Hour}\\min{t.Minute}\\sec{t.Second}}}");
            }
            else text = (field.Word is "category" or "company" or "manager" or "hlinkbase" ? "{\\*\\" : "{\\") + field.Word + "\\uc1 " + Written(value) + "}";
            if (old.End > 0) edits.Add((old.Start, old.End, text));
            else added.Append(text);
            result.Applied.Add(key);
        }
        if (edits.Count == 0 && added.Length == 0) return false;
        if (added.Length > 0) edits.Add(info.End > 0 ? (info.End - 1, info.End - 1, added.ToString()) : (map.InsertAt, map.InsertAt, "{\\info" + added + "}"));
        var from = 0;
        foreach (var (start, end, text) in edits.OrderBy(static e => e.Start).ThenBy(static e => e.End))
        {
            output.Write(d[from..start]);
            output.Write(Encoding.ASCII.GetBytes(text));
            from = end;
        }
        output.Write(d[from..]);
        return true;
    }

    // ───────────── clean ─────────────

    private static string? Token(string word) => word switch { "info" => "office.core", "userprops" => "office.custom", "generator" => "office.app", "template" => "office.template", _ => null };

    public static bool Strip(ReadOnlySpan<byte> d, StripOptions o, List<string> removed, Stream output)
    {
        if (!o.DocumentProperties) return false;
        var gone = Read(d).Top.Where(static g => Token(g.Word) is not null).ToList();
        if (gone.Count == 0) return false;
        removed.AddRange(gone.Select(static g => Token(g.Word)!).Distinct());
        Without(d, gone, output);
        return true;
    }

    private static void Without(ReadOnlySpan<byte> d, List<Group> gone, Stream output)
    {
        var from = 0;
        foreach (var g in gone)
        {
            output.Write(d[from..g.Start]);
            from = g.End;
        }
        output.Write(d[from..]);
    }

    /// <summary>Everything but the properties is the same, byte for byte.</summary>
    public static void Verify(ReadOnlySpan<byte> original, ReadOnlySpan<byte> result)
    {
        static byte[] Core(ReadOnlySpan<byte> d)
        {
            using var ms = new MemoryStream();
            Without(d, [.. Read(d).Top.Where(static g => Token(g.Word) is not null)], ms);
            return ms.ToArray();
        }
        if (!Core(original).AsSpan().SequenceEqual(Core(result))) throw new MetadataException(MetadataErrorCode.VerificationFailed, "The text would change; nothing was written.");
    }
}
