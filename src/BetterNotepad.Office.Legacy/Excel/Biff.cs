using System.Buffers.Binary;
using System.Text;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>One record of an .xls stream: its kind and where its content lies.</summary>
internal readonly record struct BiffRecord(int Type, int At, int Length)
{
    public int End => At + Length;
}

/// <summary>The kinds of records this reader knows.</summary>
internal static class Biff
{
    public const int Dimensions = 0x0200, Formula = 0x0006, Eof = 0x000A, CalcCount = 0x000C, CalcMode = 0x000D, Precision = 0x000E, CalcDelta = 0x0010, Iteration = 0x0011,
        Protect = 0x0012, Password = 0x0013, Header = 0x0014, Footer = 0x0015, ExternSheet = 0x0017, Name = 0x0018, WindowProtect = 0x0019, VerticalBreaks = 0x001A,
        HorizontalBreaks = 0x001B, Note = 0x001C, Selection = 0x001D, Date1904 = 0x0022, ExternName = 0x0023, LeftMargin = 0x0026, RightMargin = 0x0027, TopMargin = 0x0028,
        BottomMargin = 0x0029, PrintHeadings = 0x002A, PrintGrid = 0x002B, Font = 0x0031, Continue = 0x003C, Window1 = 0x003D, Pane = 0x0041, DefColWidth = 0x0055,
        Xct = 0x0059, Crn = 0x005A, FileSharing = 0x005B, Obj = 0x005D, ObjProtect = 0x0063, ColInfo = 0x007D, WsBool = 0x0081, HCenter = 0x0083, VCenter = 0x0084,
        BoundSheet = 0x0085, Palette = 0x0092, StandardWidth = 0x0099, AutoFilterInfo = 0x009D, AutoFilter = 0x009E, Scl = 0x00A0, Setup = 0x00A1, MulRk = 0x00BD, MulBlank = 0x00BE, RString = 0x00D6,
        ScenProtect = 0x00DD, Xf = 0x00E0, MergeCells = 0x00E5, MsoDrawingGroup = 0x00EB, MsoDrawing = 0x00EC, Sst = 0x00FC, LabelSst = 0x00FD, CondFmt = 0x01B0, Cf = 0x01B1,
        Txo = 0x01B6, HLink = 0x01B8, Dv = 0x01BE, SupBook = 0x01AE, Blank = 0x0201, Number = 0x0203, Label = 0x0204, BoolErr = 0x0205, String = 0x0207, Row = 0x0208,
        Array = 0x0221, DefaultRowHeight = 0x0225, Table = 0x0236, Window2 = 0x023E, Rk = 0x027E, Style = 0x0293, Format = 0x041E, SharedFormula = 0x04BC, HLinkTooltip = 0x0800,
        Bof = 0x0809, SheetExt = 0x0862, FeatHeader = 0x0867, Feature11 = 0x0872, Feature12 = 0x0878, List12 = 0x0877, CondFmt12 = 0x0879, Cf12 = 0x087A, CfEx = 0x087B,
        XfExt = 0x087D, AutoFilter12 = 0x087E, ContinueFrt12 = 0x087F, StyleExt = 0x0892, Theme = 0x0896, HeaderFooter = 0x089C;

    /// <summary>The records from a position to the end of the stream; stops where they stop making sense.</summary>
    public static List<BiffRecord> Records(byte[] stream, int from)
    {
        var list = new List<BiffRecord>();
        for (var at = from; at >= 0 && at + 4 <= stream.Length;)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
            var length = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2));
            if (type == 0 && length == 0 || at + 4 + length > stream.Length) break;
            list.Add(new BiffRecord(type, at + 4, length));
            at += 4 + length;
        }
        return list;
    }
}

/// <summary>A piece of a rich text: from this character on, this font.</summary>
internal readonly record struct TextRun(int Start, int Font);

/// <summary>
/// Reads the content of one record and, where it runs over, of the Continue records behind it. Reading past the end throws
/// <see cref="InvalidDataException"/>; every count in the file is therefore paid for with bytes that are there.
/// </summary>
internal sealed class BiffReader
{
    private readonly byte[] _data;
    private readonly bool _single;
    private int _at, _end;

    /// <param name="single">Nothing that follows belongs to the record (it is a piece of one).</param>
    public BiffReader(byte[] data, BiffRecord record, bool single = false) => (_data, _at, _end, _single) = (data, record.At, record.End, single);

    /// <summary>What is left in the current record, without its continuations.</summary>
    public int Left => _end - _at;

    public bool AtEnd => _at >= _end && !HasContinue;

    private bool HasContinue => !_single && _end + 4 <= _data.Length && BinaryPrimitives.ReadUInt16LittleEndian(_data.AsSpan(_end)) == Biff.Continue
        && _end + 4 + BinaryPrimitives.ReadUInt16LittleEndian(_data.AsSpan(_end + 2)) <= _data.Length;

    public int U8()
    {
        while (_at >= _end) Next();
        return _data[_at++];
    }

    public int U16()
    {
        if (_end - _at < 2) return U8() | U8() << 8;
        _at += 2;
        return BinaryPrimitives.ReadUInt16LittleEndian(_data.AsSpan(_at - 2));
    }

    public int I16() => (short)U16();

    public uint U32() => (uint)U16() | (uint)U16() << 16;

    public int I32() => (int)U32();

    public double F64() => BitConverter.Int64BitsToDouble((long)(U32() | (ulong)U32() << 32));

    public Guid Guid() => new(Bytes(16));

    public byte[] Bytes(int count)
    {
        if (count < 0 || count > _data.Length) throw Short();
        var result = new byte[count];
        for (var done = 0; done < count;)
        {
            while (_at >= _end) Next();
            var take = Math.Min(count - done, _end - _at);
            System.Array.Copy(_data, _at, result, done, take);
            (done, _at) = (done + take, _at + take);
        }
        return result;
    }

    public void Skip(long count)
    {
        while (count > 0)
        {
            while (_at >= _end) Next();
            var take = (int)Math.Min(count, _end - _at);
            (count, _at) = (count - take, _at + take);
        }
    }

    /// <summary>Text with its length in one byte in front.</summary>
    public string ShortText() => Text(U8());

    /// <summary>Text with its length in two bytes in front.</summary>
    public string LongText() => Text(U16());

    /// <summary>Text of a known length: a flag byte, then one or two bytes for each character.</summary>
    public string Text(int length) => Text(length, out _);

    public string Text(int length, out TextRun[] runs)
    {
        runs = [];
        var flags = U8();
        var runCount = (flags & 0x08) != 0 ? U16() : 0;
        long extra = (flags & 0x04) != 0 ? U32() : 0;
        var text = Characters(length, (flags & 0x01) != 0);
        if (runCount > 0)
        {
            var list = new List<TextRun>();
            for (var i = 0; i < runCount; i++) list.Add(new TextRun(U16(), U16()));
            runs = [.. list];
        }
        Skip(extra);
        return text;
    }

    public string Characters(int length, bool wide)
    {
        var sb = new StringBuilder(Math.Min(length, 4096));
        while (length > 0)
        {
            if (_at >= _end)
            {
                Next();
                wide = (U8() & 0x01) != 0; // text cut between two records says again how wide its characters are
                continue;
            }
            var width = wide ? 2 : 1;
            var take = Math.Min(length, (_end - _at) / width);
            if (take == 0) throw Short();
            if (wide) sb.Append(Encoding.Unicode.GetString(_data, _at, take * 2));
            else sb.Append(Encoding.Latin1.GetString(_data, _at, take));
            (length, _at) = (length - take, _at + take * width);
        }
        return sb.ToString();
    }

    private void Next()
    {
        if (!HasContinue) throw Short();
        _at = _end + 4;
        _end = _at + BinaryPrimitives.ReadUInt16LittleEndian(_data.AsSpan(_end + 2));
    }

    private static InvalidDataException Short() => new("A record is cut short.");
}
