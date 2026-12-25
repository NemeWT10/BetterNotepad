using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet.Reading;

/// <summary>Reads the shared strings part. Plain texts (nearly all) are cut straight out of the bytes; only formatted ones become XML elements.</summary>
internal static class SharedStringsReader
{
    public static (string[] Texts, StringTable.RichTextMap Rich) Read(byte[] xml)
    {
        if (xml is [0xFF, 0xFE, ..] or [0xFE, 0xFF, ..]) xml = Encoding.UTF8.GetBytes((xml[0] == 0xFF ? Encoding.Unicode : Encoding.BigEndianUnicode).GetString(xml, 2, xml.Length - 2));
        var s = xml.AsSpan();
        var rich = new StringTable.RichTextMap();
        // the prefix of the elements: <x:sst
        var root = s.IndexOf("sst"u8);
        if (root < 1) return ([], rich);
        var prefix = 0;
        while (root - prefix > 0 && s[root - prefix - 1] != '<') prefix++;
        var p = root + s[root..].IndexOf((byte)'>') + 1;
        var list = new List<string>(CountOf(s[root..p]));
        while (true)
        {
            var lt = s[p..].IndexOf((byte)'<');
            if (lt < 0) break;
            p += lt;
            var name = p + 1 + prefix;
            if (name + 3 >= s.Length || s[p + 1] == '/') break;
            if (s[name] != 's' || s[name + 1] != 'i')
            {
                p = End(s, p); // extLst
                if (p < 0) break;
                continue;
            }
            if (s[name + 2] == '/')
            {
                list.Add("");
                p = name + 4;
                continue;
            }
            // <si><t …>text</t></si>
            var q = name + 3;
            while (q < s.Length && s[q] != '<') q++;
            var t = q + 1 + prefix;
            if (t + 1 < s.Length && s[t] == 't' && s[t + 1] is (byte)'>' or (byte)' ' or (byte)'/')
            {
                var open = t + s[t..].IndexOf((byte)'>');
                var text = "";
                var after = open + 1;
                if (s[open - 1] != '/')
                {
                    var n = s[after..].IndexOf((byte)'<');
                    if (n < 0) break;
                    text = Utf8Numbers.Text(s.Slice(after, n));
                    after += n;
                    after += s[after..].IndexOf((byte)'>') + 1;
                }
                while (after < s.Length && s[after] != '<') after++;
                if (after + 1 < s.Length && s[after + 1] == '/')
                {
                    list.Add(text);
                    p = after + s[after..].IndexOf((byte)'>') + 1;
                    continue;
                }
            }
            var end = End(s, p);
            if (end < 0) break;
            var declared = prefix > 1 ? ":" + Encoding.UTF8.GetString(s.Slice(p + 1, prefix - 1)) : "";
            var item = Item(XmlParser.Parse($"<w xmlns{declared}=\"{Namespaces.X}\">{Encoding.UTF8.GetString(s[p..end])}</w>").Children[0]);
            if (item.Rich is { } r) rich[list.Count] = r;
            list.Add(item.Text);
            p = end;
        }
        return (list.ToArray(), rich);
    }

    private static int CountOf(ReadOnlySpan<byte> tag)
    {
        var at = tag.IndexOf("uniqueCount="u8);
        if (at < 0) return 16;
        var v = tag[(at + 13)..];
        var end = v.IndexOfAny((byte)'"', (byte)'\'');
        return end < 0 ? 16 : Math.Clamp(Utf8Numbers.Int(v[..end], 16), 16, 1 << 22);
    }

    private static int End(ReadOnlySpan<byte> s, int p)
    {
        var depth = 0;
        while (true)
        {
            var lt = s[p..].IndexOf((byte)'<');
            if (lt < 0) return -1;
            p += lt;
            var gt = s[p..].IndexOf((byte)'>');
            if (gt < 0) return -1;
            if (s[p + 1] == '/') depth--;
            else if (s[p + gt - 1] != '/') depth++;
            p += gt + 1;
            if (depth <= 0) return p;
        }
    }

    /// <summary>A string item (x:si, x:is, the text of a comment); reading aids (x:rPh) are left out.</summary>
    public static (string Text, RichText? Rich) Item(XElem si)
    {
        string? plain = null;
        List<TextRun>? runs = null;
        foreach (var c in si.Children)
        {
            if (c.Name == "x:t") plain += Clean(c.Text);
            else if (c.Name == "x:r")
            {
                var text = "";
                foreach (var t in c.ChildrenNamed("x:t")) text += Clean(t.Text);
                (runs ??= []).Add(new TextRun(text, c.Child("x:rPr") is { } f ? StylesReader.Font(f) : null));
            }
        }
        if (runs is null) return (plain ?? "", null);
        if (plain is { Length: > 0 }) runs.Insert(0, new TextRun(plain, null));
        var rich = new RichText(Seq<TextRun>.Of(runs));
        return runs.TrueForAll(r => r.Font is null) ? (rich.Text, null) : (rich.Text, rich);
    }

    private static string Clean(string t) => Utf8Numbers.Unescape(t.Contains('\r') ? t.Replace("\r\n", "\n").Replace('\r', '\n') : t);
}
