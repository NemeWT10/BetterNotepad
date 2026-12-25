using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>
/// Walks the tags of a piece of UTF-8 XML without making anything of them: a sheet with 100,000 rows is 170 MB of it. Names must have their
/// usual prefixes (<see cref="OdsRows"/> takes care of that); comments and instructions are stepped over.
/// </summary>
internal ref struct OdsTags(ReadOnlySpan<byte> data, int at, int end)
{
    private readonly ReadOnlySpan<byte> _data = data[..end];
    private int _attributes;

    /// <summary>Where the present tag starts, and one past it.</summary>
    public int Start { get; private set; } = at;
    public int After { get; private set; } = at;

    /// <summary>The text between the tag before and this one: where it starts (it ends at <see cref="Start"/>).</summary>
    public int TextStart { get; private set; } = at;

    public ReadOnlySpan<byte> Name { get; private set; }
    public bool IsEnd { get; private set; }

    /// <summary>&lt;a/&gt;</summary>
    public bool IsEmpty { get; private set; }

    /// <summary>To the next tag; false at the end of the piece.</summary>
    public bool Next()
    {
        TextStart = After;
        var i = After;
        while (true)
        {
            var lt = _data[i..].IndexOf((byte)'<');
            if (lt < 0)
            {
                (Start, After) = (_data.Length, _data.Length);
                return false;
            }
            i += lt;
            if (i + 1 >= _data.Length) throw Broken();
            if (_data[i + 1] is not ((byte)'!' or (byte)'?')) break;
            var rest = _data[i..];
            var skip = rest.StartsWith("<!--"u8) ? Skip(rest, "-->"u8) : rest.StartsWith("<![CDATA["u8) ? Skip(rest, "]]>"u8) : Skip(rest, ">"u8);
            i += skip;
        }
        Start = i;
        IsEnd = _data[i + 1] == '/';
        var name = IsEnd ? i + 2 : i + 1;
        var stop = name;
        while (stop < _data.Length && _data[stop] is not ((byte)' ' or (byte)'>' or (byte)'/' or (byte)'\n' or (byte)'\r' or (byte)'\t')) stop++;
        Name = _data[name..stop];
        _attributes = stop;
        // the end of the tag; a ">" may stand in a value
        var p = stop;
        while (true)
        {
            var q = _data[p..].IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
            if (q < 0) throw Broken();
            p += q;
            if (_data[p] == '>') break;
            var close = _data[(p + 1)..].IndexOf(_data[p]);
            if (close < 0) throw Broken();
            p += close + 2;
        }
        IsEmpty = !IsEnd && _data[p - 1] == '/';
        After = p + 1;
        return true;

        static int Skip(ReadOnlySpan<byte> rest, ReadOnlySpan<byte> to) => rest.IndexOf(to) is >= 0 and var n ? n + to.Length : throw Broken();
    }

    private static InvalidDataException Broken() => new("The document is damaged: a tag is cut short.");

    /// <summary>The attributes of the present tag one after another, values as they stand (entities not decoded).</summary>
    public bool NextAttribute(out ReadOnlySpan<byte> name, out ReadOnlySpan<byte> value)
    {
        var i = _attributes;
        while (i < After && _data[i] is (byte)' ' or (byte)'\n' or (byte)'\r' or (byte)'\t') i++;
        var from = i;
        while (i < After && _data[i] is not ((byte)'=' or (byte)'>' or (byte)'/' or (byte)' ')) i++;
        name = _data[from..i];
        while (i < After && _data[i] is (byte)' ' or (byte)'=' or (byte)'\n' or (byte)'\r' or (byte)'\t') i++;
        if (name.Length == 0 || i >= After || _data[i] is not ((byte)'"' or (byte)'\''))
        {
            value = default;
            return false;
        }
        var close = _data[(i + 1)..After].IndexOf(_data[i]);
        if (close < 0) throw Broken();
        value = _data.Slice(i + 1, close);
        _attributes = i + close + 2;
        return true;
    }

    /// <summary>From a start tag to one past the end of its element.</summary>
    public int SkipElement()
    {
        var depth = IsEmpty ? 0 : 1;
        while (depth > 0)
        {
            if (!Next()) throw new InvalidDataException("The document is damaged: an element is not closed.");
            if (IsEnd) depth--;
            else if (!IsEmpty) depth++;
        }
        return After;
    }

    public static string Decode(ReadOnlySpan<byte> value)
    {
        var text = Encoding.UTF8.GetString(value);
        return value.IndexOf((byte)'&') < 0 ? text : XmlText.Decode(text);
    }

    /// <summary>A whole number, or what is given when it is none.</summary>
    public static int Int(ReadOnlySpan<byte> value, int otherwise) => System.Buffers.Text.Utf8Parser.TryParse(value, out int n, out var used) && used == value.Length ? n : otherwise;
}
