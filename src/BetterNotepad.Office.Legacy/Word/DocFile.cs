using System.Buffers.Binary;
using System.Text;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>One change of a property: its kind and its value, a slice of the stream it came from.</summary>
internal readonly record struct Sprm(int Code, ReadOnlyMemory<byte> Value)
{
    public int Byte => Value.Length > 0 ? Value.Span[0] : 0;

    public int U16 => Value.Length > 1 ? BinaryPrimitives.ReadUInt16LittleEndian(Value.Span) : Byte;

    public int I16 => (short)U16;

    public int I32 => Value.Length > 3 ? BinaryPrimitives.ReadInt32LittleEndian(Value.Span) : 0;

    /// <summary>Splits a list of changes; ends where it stops making sense.</summary>
    public static List<Sprm> Read(ReadOnlyMemory<byte> list)
    {
        var result = new List<Sprm>();
        while (list.Length > 2)
        {
            var code = BinaryPrimitives.ReadUInt16LittleEndian(list.Span);
            list = list[2..];
            int size;
            switch (code >> 13)
            {
                case 0 or 1: size = 1; break;
                case 2 or 4 or 5: size = 2; break;
                case 3: size = 4; break;
                case 7: size = 3; break;
                default:
                    if (code == 0xD608) // the table definition: its size takes two bytes and counts one too many
                    {
                        if (list.Length < 2) return result;
                        size = BinaryPrimitives.ReadUInt16LittleEndian(list.Span) - 1;
                        list = list[2..];
                    }
                    else
                    {
                        size = list.Span[0];
                        if (code == 0xC615 && size == 255 && list.Length > 1) // changes of tab stops: too many for one byte, counted instead
                        {
                            var deleted = list.Span[1];
                            var added = 2 + deleted * 4 < list.Length ? list.Span[2 + deleted * 4] : 0;
                            size = 2 + deleted * 4 + added * 3;
                        }
                        list = list[1..];
                    }
                    break;
            }
            if (size < 0 || size > list.Length) return result;
            result.Add(new Sprm(code, list[..size]));
            list = list[size..];
        }
        return result;
    }
}

/// <summary>The parts of a .doc and the way from a character to its place and properties.</summary>
internal sealed class DocFile
{
    /// <summary>Entries of the table of tables, by their number.</summary>
    public const int Styles = 1, FootnoteRefs = 2, FootnoteTexts = 3, CommentRefs = 4, CommentTexts = 5, Sections = 6, HeaderTexts = 11, CharacterPages = 12, ParagraphPages = 13, Fonts = 15,
        BookmarkNames = 21, BookmarkStarts = 22, BookmarkEnds = 23, Settings = 31, Pieces = 33, CommentAuthors = 36, CommentMarkNames = 37, ShapesMain = 40, ShapesHeader = 41, CommentStarts = 42,
        CommentEnds = 43, EndnoteRefs = 46, EndnoteTexts = 47, DrawingInfo = 50, RevisionAuthors = 51, BoxTexts = 56, HeaderBoxTexts = 58, Lists = 73, ListUses = 74, CommentDates = 112;

    private readonly record struct Piece(int From, int To, int Place, bool Narrow, int Change);

    private readonly record struct Range(int From, int To, int Style, ReadOnlyMemory<byte> Changes);

    private readonly int[] _entries;
    private readonly List<Piece> _pieces = [];
    private readonly List<ReadOnlyMemory<byte>> _changes = [];
    private readonly List<Range> _characters, _paragraphs;

    public byte[] Main { get; }
    public byte[] Table { get; }
    public byte[] Data { get; }

    /// <summary>All the text: the document, then notes, headers, comments, endnotes, boxes.</summary>
    public string Text { get; }

    /// <summary>Lengths of the parts of the text: main, footnotes, headers, macros, comments, endnotes, boxes, boxes of headers.</summary>
    public int[] Lengths { get; }

    public DocFile(IReadOnlyDictionary<string, byte[]> streams)
    {
        Main = streams["WordDocument"];
        if (!streams.TryGetValue((Main[11] & 2) != 0 ? "1Table" : "0Table", out var table)) throw new InvalidDataException("The document has no tables.");
        Table = table;
        Data = streams.GetValueOrDefault("Data") ?? [];
        var at = 32;
        at += 2 + U16(Main, at) * 2;
        var longs = at + 2;
        at += 2 + U16(Main, at) * 4;
        Lengths = [.. Enumerable.Range(3, 8).Select(i => I32(Main, longs + i * 4))];
        if (Lengths.Any(n => n < 0 || n > 1 << 28)) throw new InvalidDataException("The document is damaged.");
        var count = Math.Min(U16(Main, at), 256);
        _entries = new int[count * 2];
        for (var i = 0; i < _entries.Length && at + 6 + i * 4 <= Main.Length; i++) _entries[i] = I32(Main, at + 2 + i * 4);
        Text = ReadPieces();
        _characters = ReadPages(CharacterPages, paragraphs: false);
        _paragraphs = ReadPages(ParagraphPages, paragraphs: true);
    }

    /// <summary>Where a part of the text starts.</summary>
    public int StartOf(int part) => Lengths.Take(part).Sum();

    /// <summary>A table the document names by number; empty when it has none.</summary>
    public ReadOnlyMemory<byte> Entry(int number)
    {
        if (number * 2 + 1 >= _entries.Length) return default;
        int from = _entries[number * 2], length = _entries[number * 2 + 1];
        return from < 0 || length <= 0 || from >= Table.Length ? default : Table.AsMemory(from, Math.Min(length, Table.Length - from));
    }

    /// <summary>Everything from a table to the end of the stream: some have more data behind them than they say.</summary>
    public ReadOnlyMemory<byte> EntryAndMore(int number) => Entry(number).Length == 0 ? default : Table.AsMemory(_entries[number * 2]);

    // ───────────── numbers ─────────────

    public static int U16(ReadOnlySpan<byte> b, int at) => at >= 0 && at + 2 <= b.Length ? BinaryPrimitives.ReadUInt16LittleEndian(b[at..]) : 0;

    public static int I16(ReadOnlySpan<byte> b, int at) => (short)U16(b, at);

    public static int I32(ReadOnlySpan<byte> b, int at) => at >= 0 && at + 4 <= b.Length ? BinaryPrimitives.ReadInt32LittleEndian(b[at..]) : 0;

    /// <summary>A list of positions with an item of a fixed size for each pair of them.</summary>
    public List<(int From, int To, ReadOnlyMemory<byte> Item)> Plc(int entry, int itemSize) => Plc(Entry(entry), itemSize);

    private static List<(int From, int To, ReadOnlyMemory<byte> Item)> Plc(ReadOnlyMemory<byte> data, int itemSize)
    {
        var count = data.Length < 4 ? 0 : (data.Length - 4) / (4 + itemSize);
        var list = new List<(int, int, ReadOnlyMemory<byte>)>(count);
        for (var i = 0; i < count; i++) list.Add((I32(data.Span, i * 4), I32(data.Span, i * 4 + 4), data.Slice((count + 1) * 4 + i * itemSize, itemSize)));
        return list;
    }

    /// <summary>A list of texts.</summary>
    public List<string> Texts(int entry)
    {
        var d = Entry(entry).Span;
        var list = new List<string>();
        if (d.Length < 6) return list;
        var wide = U16(d, 0) == 0xFFFF;
        int count = U16(d, wide ? 2 : 0), extra = U16(d, wide ? 4 : 2), at = wide ? 6 : 4;
        for (var i = 0; i < count && at < d.Length; i++)
        {
            var length = wide ? U16(d, at) : d[at];
            at += wide ? 2 : 1;
            var bytes = wide ? length * 2 : length;
            if (at + bytes > d.Length) break;
            list.Add(wide ? Encoding.Unicode.GetString(d.Slice(at, bytes)) : Encoding.Latin1.GetString(d.Slice(at, bytes)));
            at += bytes + extra;
        }
        return list;
    }

    // ───────────── text ─────────────

    private const string Windows1252 = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";

    private string ReadPieces()
    {
        var d = Entry(Pieces);
        var at = 0;
        while (at + 3 <= d.Length && d.Span[at] == 1)
        {
            var size = U16(d.Span, at + 1);
            if (at + 3 + size > d.Length) break;
            _changes.Add(d.Slice(at + 3, size));
            at += 3 + size;
        }
        if (at + 5 > d.Length || d.Span[at] != 2) throw new InvalidDataException("The document has no text.");
        var length = Math.Min(I32(d.Span, at + 1), d.Length - at - 5);
        if (length < 4) throw new InvalidDataException("The document has no text.");
        var sb = new StringBuilder();
        long total = Lengths.Sum(n => (long)n);
        foreach (var (from, to, item) in Plc(d.Slice(at + 5, length), 8))
        {
            if (from != sb.Length || to < from) throw new InvalidDataException("The text of the document is out of order.");
            var place = I32(item.Span, 2);
            var narrow = (place & 0x40000000) != 0;
            place &= 0x3FFFFFFF;
            if (narrow) place /= 2;
            var bytes = (to - (long)from) * (narrow ? 1 : 2);
            if (place + bytes > Main.Length) throw new InvalidDataException("The text of the document is cut short.");
            _pieces.Add(new Piece(from, to, place, narrow, U16(item.Span, 6)));
            if (!narrow) sb.Append(Encoding.Unicode.GetString(Main, place, (int)bytes));
            else
                foreach (var b in Main.AsSpan(place, (int)bytes)) sb.Append(b is >= 0x80 and < 0xA0 ? Windows1252[b - 0x80] : (char)b);
            // pieces may overlap in a broken file: text cannot be longer than the lengths of its parts allow
            if (sb.Length > total + 16) break;
        }
        return sb.ToString();
    }

    private Piece PieceAt(int character)
    {
        int low = 0, high = _pieces.Count - 1;
        while (low < high)
        {
            var middle = (low + high + 1) / 2;
            if (_pieces[middle].From <= character) low = middle;
            else high = middle - 1;
        }
        return _pieces[low];
    }

    private static int PlaceOf(Piece p, int character) => p.Place + (character - p.From) * (p.Narrow ? 1 : 2);

    // ───────────── properties ─────────────

    private List<Range> ReadPages(int entry, bool paragraphs)
    {
        var list = new List<Range>();
        foreach (var (_, _, item) in Plc(entry, 4))
        {
            var page = (I32(item.Span, 0) & 0x3FFFFF) * 512L;
            if (page + 512 > Main.Length) continue;
            var d = Main.AsMemory((int)page, 512);
            int count = d.Span[511];
            for (var i = 0; i < count && (count + 1) * 4 + i < 511; i++)
            {
                int from = I32(d.Span, i * 4), to = I32(d.Span, i * 4 + 4);
                var place = (count + 1) * 4 + i * (paragraphs ? 13 : 1);
                var offset = place < 511 ? d.Span[place] * 2 : 0;
                ReadOnlyMemory<byte> changes = default;
                var style = 0;
                if (offset != 0 && offset < 510)
                {
                    int size = d.Span[offset];
                    if (!paragraphs) changes = d.Slice(offset + 1, Math.Min(size, 511 - offset - 1));
                    else
                    {
                        if (size == 0) (offset, size) = (offset + 1, d.Span[offset + 1] * 2);
                        else size = size * 2 - 1;
                        size = Math.Min(size, 511 - offset - 1);
                        if (size >= 2) (style, changes) = (U16(d.Span, offset + 1), d.Slice(offset + 3, size - 2));
                    }
                }
                if (to > from) list.Add(new Range(from, to, style, changes));
            }
        }
        list.Sort((a, b) => a.From.CompareTo(b.From));
        return list;
    }

    private static Range? Find(List<Range> ranges, int place)
    {
        int low = 0, high = ranges.Count - 1;
        while (low <= high)
        {
            var middle = (low + high) / 2;
            if (ranges[middle].To <= place) low = middle + 1;
            else if (ranges[middle].From > place) high = middle - 1;
            else return ranges[middle];
        }
        return null;
    }

    /// <summary>The direct formatting of a character and how far it goes on (not past <paramref name="end"/>).</summary>
    public List<Sprm> CharacterChanges(int character, int end, out int until)
    {
        var piece = PieceAt(character);
        var place = PlaceOf(piece, character);
        until = Math.Min(end, Math.Max(character + 1, piece.To));
        var range = Find(_characters, place);
        if (range is { } r) until = Math.Min(until, character + Math.Max(1, (r.To - place + (piece.Narrow ? 0 : 1)) / (piece.Narrow ? 1 : 2)));
        var list = range is { } found ? Sprm.Read(found.Changes) : [];
        AddPieceChange(piece, list, character: true);
        return list;
    }

    /// <summary>The style and the direct formatting of a paragraph, kept with the mark at its end.</summary>
    public (int Style, List<Sprm> Changes) ParagraphChanges(int mark)
    {
        var piece = PieceAt(mark);
        var range = Find(_paragraphs, PlaceOf(piece, mark));
        var list = range is { } r ? Sprm.Read(r.Changes) : [];
        // properties too long for their page lie in the data stream
        for (var i = list.Count - 1; i >= 0; i--)
        {
            if (list[i].Code is not (0x6646 or 0x646B) || list[i].I32 is var at && (at < 0 || at + 2 > Data.Length)) continue;
            var size = Math.Min(U16(Data, list[i].I32), Data.Length - list[i].I32 - 2);
            var more = Sprm.Read(Data.AsMemory(list[i].I32 + 2, size));
            list.RemoveAt(i);
            list.InsertRange(i, more.Where(m => m.Code is not (0x6646 or 0x646B)));
        }
        AddPieceChange(piece, list, character: false);
        var style = range?.Style ?? 0;
        foreach (var s in list)
            if (s.Code == 0x4600) style = s.U16;
        return (style, list);
    }

    /// <summary>Changes of a whole piece, left by a fast save.</summary>
    private void AddPieceChange(Piece piece, List<Sprm> list, bool character)
    {
        if ((piece.Change & 1) == 0) return; // the short form holds properties later versions never write
        var number = piece.Change >> 1;
        if (number < _changes.Count) list.AddRange(Sprm.Read(_changes[number]).Where(s => (s.Code >> 10 & 7) == (character ? 2 : 1)));
    }
}
