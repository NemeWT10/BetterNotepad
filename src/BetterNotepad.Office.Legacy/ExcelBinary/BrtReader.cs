using System.Buffers.Binary;
using System.Runtime.InteropServices;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>
/// Goes through the records of one binary part of an .xlsb and reads the content of the current one. A record has a number, a length and
/// its content; reading past the end of it throws <see cref="InvalidDataException"/>, so every count in a file is paid for with bytes
/// that are there.
/// </summary>
internal sealed class BrtReader(byte[] data)
{
    private int _next;

    public byte[] Data { get; } = data;

    /// <summary>Where the next value is read, and where the record ends.</summary>
    public int At { get; private set; }

    public int End { get; private set; }

    /// <summary>Which record this is (<see cref="Brt"/>).</summary>
    public int Type { get; private set; } = -1;

    public int Left => End - At;

    /// <summary>To the next record; false at the end of the part.</summary>
    public bool Next()
    {
        if (_next >= Data.Length)
        {
            (Type, At, End) = (-1, Data.Length, Data.Length);
            return false;
        }
        int type = Data[_next++];
        if (type >= 0x80) type = (type & 0x7F) | (Byte() & 0x7F) << 7;
        int length = 0;
        for (var i = 0; i < 4; i++)
        {
            var b = Byte();
            length |= (b & 0x7F) << (7 * i);
            if (b < 0x80) break;
        }
        if (length > Data.Length - _next) throw new InvalidDataException("The part ends within a record.");
        (Type, At, End) = (type, _next, _next + length);
        _next = End;
        return true;

        int Byte() => _next < Data.Length ? Data[_next++] : throw new InvalidDataException("The part ends within a record.");
    }

    /// <summary>The next record without going there; -1 at the end.</summary>
    public int Peek()
    {
        if (_next >= Data.Length) return -1;
        int type = Data[_next];
        return type < 0x80 ? type : _next + 1 < Data.Length ? (type & 0x7F) | (Data[_next + 1] & 0x7F) << 7 : -1;
    }

    /// <summary>Goes on after the record that ends what the current one began.</summary>
    public void SkipTo(int end)
    {
        while (Next())
            if (Type == end) return;
    }

    private int Take(int count)
    {
        if (count < 0 || count > End - At) throw new InvalidDataException("A record is cut short.");
        At += count;
        return At - count;
    }

    public int U8() => Data[Take(1)];

    public int U16() => BinaryPrimitives.ReadUInt16LittleEndian(Data.AsSpan(Take(2)));

    public int I16() => (short)U16();

    public int I32() => BinaryPrimitives.ReadInt32LittleEndian(Data.AsSpan(Take(4)));

    public uint U32() => (uint)I32();

    public double F64() => BinaryPrimitives.ReadDoubleLittleEndian(Data.AsSpan(Take(8)));

    public Guid Guid() => new(Data.AsSpan(Take(16), 16));

    public ReadOnlySpan<byte> Bytes(int count) => Data.AsSpan(Take(count), count);

    public void Skip(int count) => Take(count);

    /// <summary>Text with its length in front; empty when there is none.</summary>
    public string Text() => TextOrNull() ?? "";

    /// <summary>Text with its length in front; null where the file says "no text", which is not the same as an empty one.</summary>
    public string? TextOrNull() => Chars(out var chars) ? new string(chars) : null;

    /// <summary>The id of a link in a record of Excel 2010 or later: a mark that there is one, its length in two bytes, its letters.</summary>
    public string NewLink()
    {
        if ((I32() & 8) == 0) return "";
        return new string(MemoryMarshal.Cast<byte, char>(Bytes(U16() * 2)));
    }

    /// <summary>The same without making a string.</summary>
    public bool Chars(out ReadOnlySpan<char> chars)
    {
        var length = I32();
        chars = default;
        if (length == -1) return false;
        if (length < 0 || length > (End - At) / 2) throw new InvalidDataException("A text is cut short.");
        chars = MemoryMarshal.Cast<byte, char>(Data.AsSpan(Take(length * 2), length * 2));
        return true;
    }
}

/// <summary>A rectangle of cells, all ends included.</summary>
internal readonly record struct BrtArea(int Row1, int Row2, int Column1, int Column2)
{
    public static BrtArea Read(BrtReader r) => new(r.I32(), r.I32(), r.I32(), r.I32());

    public override string ToString() => Row1 == Row2 && Column1 == Column2 ? Excel.XlsXml.Cell(Row1, Column1) : Excel.XlsXml.Cell(Row1, Column1) + ":" + Excel.XlsXml.Cell(Row2, Column2);

    /// <summary>A list of areas: "A1:B2 D4".</summary>
    public static string List(BrtReader r) => List(r, out _);

    public static string List(BrtReader r, out BrtArea first)
    {
        var count = r.I32();
        if (count < 0 || count > r.Left / 16) throw new InvalidDataException("A list of areas is cut short.");
        first = default;
        var areas = new string[count];
        for (var i = 0; i < count; i++)
        {
            var a = Read(r);
            if (i == 0) first = a;
            areas[i] = a.ToString();
        }
        return string.Join(' ', areas);
    }
}
