using System.Buffers.Binary;
using System.IO;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Fonts;

/// <summary>Raw tables of a font file. WPF rounds and mixes the metrics line heights depend on, so they are read here.</summary>
internal sealed class OpenTypeFile
{
    private readonly byte[] _data;
    private readonly Dictionary<string, (int Offset, int Length)> _tables = new(StringComparer.Ordinal);

    public OpenTypeFile(GlyphTypeface face)
    {
        using var s = face.GetFontStream();
        _data = new byte[s.Length];
        s.ReadExactly(_data);
        var at = 0;
        if (U32(0) == 0x74746366) // a collection: GetFontStream gives the whole file; the face's index is in its address (#1)
        {
            var index = int.TryParse(face.FontUri.Fragment.TrimStart('#'), out var i) ? i : 0;
            at = (int)U32(12 + 4 * index);
        }
        int count = U16(at + 4);
        for (var i = 0; i < count; i++)
        {
            var r = at + 12 + 16 * i;
            _tables[System.Text.Encoding.ASCII.GetString(_data, r, 4)] = ((int)U32(r + 8), (int)U32(r + 12));
        }
    }

    public ReadOnlySpan<byte> Table(string tag) => _tables.TryGetValue(tag, out var t) && t.Offset + t.Length <= _data.Length ? _data.AsSpan(t.Offset, t.Length) : default;

    private uint U32(int at) => BinaryPrimitives.ReadUInt32BigEndian(_data.AsSpan(at));

    private ushort U16(int at) => BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(at));
}
