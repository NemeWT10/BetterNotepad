using System.Buffers.Binary;
using System.Text;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>A small Word 97 document built byte by byte: a heading, a bold word, a list, a table, a field, a footnote, a header and a comment.</summary>
internal static class MicroDoc
{
    private const string Body = "Tytuł\rZwykły i gruby tekst\u0002 oraz \u0013 PAGE \u00141\u0015.\rPierwszy punkt\rA1\aB1\a\aUwaga\u0005 ukryta?\r";
    private const string Note = "\u0002 Treść przypisu\r\r", Header = "Nagłówek strony\r\r", Remark = "\u0005Komentarz\r\r";

    public static byte[] Build(Func<Dictionary<string, byte[]>, Dictionary<string, byte[]>>? change = null, Action<CompoundWriter>? more = null)
    {
        var streams = Streams();
        if (change is not null) streams = change(streams);
        var w = new CompoundWriter();
        foreach (var (name, data) in streams) w.Add(name, data);
        more?.Invoke(w);
        return w.ToArray();
    }

    /// <summary>The streams protected with a password: the text of both, except what stays readable.</summary>
    public static Dictionary<string, byte[]> Protected(OldProtection protection)
    {
        var streams = Streams(protection.Header);
        var main = protection.Apply(streams["WordDocument"], 512);
        streams["WordDocument"].AsSpan(0, 68).CopyTo(main);
        main[11] |= 1;
        BinaryPrimitives.WriteInt32LittleEndian(main.AsSpan(14), protection.Header.Length);
        var table = protection.Apply(streams["1Table"], 512);
        protection.Header.CopyTo(table, 0);
        return new() { ["WordDocument"] = main, ["1Table"] = table };
    }

    private static Dictionary<string, byte[]> Streams(byte[]? inFront = null)
    {
        const int textAt = 2048;
        var text = Body + Note + Header + Remark + "\r";
        var bytes = Encoding.Unicode.GetBytes(text);
        var pages = (textAt + bytes.Length + 511) / 512;
        var main = new byte[(pages + 2) * 512 + 64];
        bytes.CopyTo(main, textAt);

        int At(string piece) => text.IndexOf(piece, StringComparison.Ordinal);
        // ranges of characters: bold, and the marks that stand for something
        var runs = new SortedDictionary<int, byte[]> { [0] = [] };
        void Run(int from, int length, byte[] look)
        {
            runs[from] = look;
            runs.TryAdd(from + length, []);
        }
        Run(At("gruby"), 5, [0x35, 0x08, 1]);
        for (var i = 0; i < text.Length; i++)
            if (text[i] is '\u0002' or '\u0005') Run(i, 1, [0x55, 0x08, 1]);
        Page(main.AsSpan(pages * 512, 512), textAt, text.Length, runs, paragraphs: false);

        var paragraphs = new SortedDictionary<int, byte[]>();
        var start = 0;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] is not ('\r' or '\a')) continue;
            var piece = text[start..i];
            paragraphs[start] = piece switch
            {
                "Tytuł" => [1, 0],
                "Pierwszy punkt" => [0, 0, 0x0A, 0x26, 0, 0x0B, 0x46, 1, 0],
                "A1" or "B1" => [0, 0, 0x16, 0x24, 1],
                "" when text[i] == '\a' => [0, 0, 0x16, 0x24, 1, 0x17, 0x24, 1, 0x08, 0xD6, .. U16(48), 2, .. U16(-108, 3000, 6000), .. new byte[40]],
                _ => [0, 0],
            };
            start = i + 1;
        }
        Page(main.AsSpan((pages + 1) * 512, 512), textAt, text.Length, paragraphs, paragraphs: true);

        // section: A5, margins
        var section = (pages + 2) * 512;
        ((byte[])[.. U16(16), 0x1F, 0xB0, .. U16(8391), 0x20, 0xB0, .. U16(11906), 0x21, 0xB0, .. U16(1000), 0x22, 0xB0, .. U16(1000)]).CopyTo(main, section);

        var table = new MemoryStream();
        table.Write(inFront ?? []);
        var entries = new int[2 * 93];
        void Entry(int number, byte[] data)
        {
            (entries[number * 2], entries[number * 2 + 1]) = ((int)table.Length, data.Length);
            table.Write(data);
        }
        Entry(1, [.. U16(20, 2, 10, 1, 91, 15, 0, 0, 0, 0, 0), .. Style(0, 0xFFF, "Normal", [0x43, 0x4A, 24, 0]), .. Style(1, 0, "heading 1", [0x35, 0x08, 1])]);
        Entry(2, [.. U32(At("\u0002"), Body.Length), .. U16(1)]);
        Entry(3, U32(0, Note.Length - 1, Note.Length));
        Entry(4, [.. U32(At("\u0005"), Body.Length), .. U16(2), .. Encoding.Unicode.GetBytes("AT"), .. new byte[14], .. U16(0, 0, 0), .. U32(-1)]);
        Entry(5, U32(0, Remark.Length - 1, Remark.Length));
        Entry(6, [.. U32(0, Body.Length), .. U16(0), .. U32(section), .. U16(0), .. U32(0)]);
        Entry(11, U32([.. Enumerable.Repeat(0, 8), .. Enumerable.Repeat(Header.Length, 5), Header.Length]));
        Entry(12, U32(textAt, textAt + bytes.Length, pages));
        Entry(13, U32(textAt, textAt + bytes.Length, pages + 1));
        Entry(15, [.. U16(1, 0), 39 + 12, 0x26, .. U16(400), 238, 0, .. new byte[10], .. new byte[24], .. Encoding.Unicode.GetBytes("Arial\0")]);
        Entry(31, [.. new byte[10], .. U16(709), .. new byte[72]]);
        Entry(33, [2, .. U32(16), .. U32(0, text.Length), .. U16(0), .. U32(textAt), .. U16(0)]);
        Entry(36, [.. U16(5), .. Encoding.Unicode.GetBytes("Autor")]);
        Entry(73, [.. U16(1), .. U32(77, 0), .. U16([.. Enumerable.Repeat(0xFFF, 9)]), 1, 0]);
        table.Write([.. U32(1), 0, 0, .. new byte[9], 0, .. new byte[8], 0, 0, 0, 0, .. U16(2, 0, '.')]);
        Entry(74, [.. U32(1), .. U32(77, 0, 0, 0), .. U32(0)]);

        main[0] = 0xEC;
        (main[1], main[2], main[11]) = (0xA5, 0xC1, 0x02);
        U16(14).CopyTo(main, 32);
        U16(22).CopyTo(main, 62);
        U32(Body.Length, Note.Length, Header.Length, 0, Remark.Length, 0, 0, 0).CopyTo(main, 64 + 12);
        U16(93).CopyTo(main, 152);
        U32(entries).CopyTo(main, 154);
        return new() { ["WordDocument"] = main, ["1Table"] = table.ToArray() };
    }

    private static void Page(Span<byte> page, int textAt, int length, SortedDictionary<int, byte[]> runs, bool paragraphs)
    {
        var starts = runs.Keys.Where(k => k < length).ToList();
        page[511] = (byte)starts.Count;
        var end = 510;
        for (var i = 0; i < starts.Count; i++)
        {
            BinaryPrimitives.WriteInt32LittleEndian(page[(i * 4)..], textAt + starts[i] * 2);
            var look = runs[starts[i]];
            if (look.Length == 0) continue;
            // sizes: bytes for characters, pairs of bytes behind a zero for paragraphs
            byte[] item = paragraphs ? [0, (byte)((look.Length + 1) / 2), .. look, .. new byte[look.Length % 2]] : [(byte)look.Length, .. look];
            end = (end - item.Length) / 2 * 2;
            item.CopyTo(page[end..]);
            page[(starts.Count + 1) * 4 + i * (paragraphs ? 13 : 1)] = (byte)(end / 2);
        }
        BinaryPrimitives.WriteInt32LittleEndian(page[(starts.Count * 4)..], textAt + length * 2);
    }

    private static byte[] Style(int number, int basedOn, string name, byte[] look)
    {
        byte[] body = [.. U16(number, 1 | basedOn << 4, 2 | number << 4, 0, 0), .. U16(name.Length), .. Encoding.Unicode.GetBytes(name + "\0"), .. U16(2, number), .. U16(look.Length), .. look, .. new byte[look.Length % 2]];
        return [.. U16(body.Length), .. body];
    }

    private static byte[] U16(params int[] values) => values.SelectMany(v => BitConverter.GetBytes((ushort)v)).ToArray();

    private static byte[] U32(params int[] values) => values.SelectMany(BitConverter.GetBytes).ToArray();
}
