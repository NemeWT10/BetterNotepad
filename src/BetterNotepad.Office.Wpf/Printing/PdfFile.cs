using System.Buffers;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>The file structure of a PDF, written front to back: numbered objects, streams, cross reference table.</summary>
internal sealed class PdfFile
{
    private readonly Stream _out;
    private readonly List<long> _offsets = [0];
    private readonly IncrementalHash _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
    private long _position;

    public PdfFile(Stream output)
    {
        _out = output;
        Put("%PDF-1.7\n");
        Put([(byte)'%', 0xE2, 0xE3, 0xCF, 0xD3, (byte)'\n']);
    }

    /// <summary>A number for an object written later (or never referenced before it is written).</summary>
    public int Reserve()
    {
        _offsets.Add(0);
        return _offsets.Count - 1;
    }

    public void Object(int id, string body)
    {
        _offsets[id] = _position;
        Put($"{id} 0 obj\n{body}\nendobj\n");
    }

    public int Object(string body)
    {
        var id = Reserve();
        Object(id, body);
        return id;
    }

    /// <summary>A stream object. <paramref name="entries"/> is the inside of its dictionary without /Length (and /Filter when compressing).</summary>
    public void Stream(int id, string entries, ReadOnlySpan<byte> data, bool compress = true)
    {
        _offsets[id] = _position;
        byte[]? packed = null;
        if (compress && data.Length > 48)
        {
            packed = Deflate(data);
            if (packed.Length >= data.Length) packed = null;
        }
        var body = packed is null ? data : packed;
        Put($"{id} 0 obj\n<<{entries}{(packed is null ? "" : "/Filter/FlateDecode")}/Length {body.Length}>>\nstream\n");
        Put(body);
        Put("\nendstream\nendobj\n");
    }

    public static byte[] Deflate(ReadOnlySpan<byte> data)
    {
        var ms = new MemoryStream();
        using (var z = new ZLibStream(ms, CompressionLevel.Optimal, leaveOpen: true)) z.Write(data);
        return ms.ToArray();
    }

    public void Finish(int root, int info)
    {
        var start = _position;
        var sb = new StringBuilder();
        sb.Append("xref\n0 ").Append(_offsets.Count).Append("\n0000000000 65535 f \n");
        for (var i = 1; i < _offsets.Count; i++)
            sb.Append(_offsets[i].ToString("D10", CultureInfo.InvariantCulture)).Append(_offsets[i] == 0 ? " 00000 f \n" : " 00000 n \n");
        var id = Convert.ToHexString(_hash.GetCurrentHash().AsSpan(0, 16));
        sb.Append($"trailer\n<</Size {_offsets.Count}/Root {root} 0 R/Info {info} 0 R/ID[<{id}><{id}>]>>\nstartxref\n{start}\n%%EOF\n");
        Put(sb.ToString());
        _out.Flush();
        _hash.Dispose();
    }

    /// <summary>A number as PDF writes it: invariant, no exponent, at most four decimals.</summary>
    public static string N(double v)
    {
        if (!double.IsFinite(v)) return "0";
        v = Math.Round(Math.Clamp(v, -1e9, 1e9), 4);
        return v == 0 ? "0" : v.ToString("0.####", CultureInfo.InvariantCulture);
    }

    /// <summary>A matrix component: more decimals than a position, because it is multiplied with one.</summary>
    public static string N6(double v) => !double.IsFinite(v) ? "0" : Math.Round(v, 7) == 0 ? "0" : Math.Round(v, 7).ToString("0.#######", CultureInfo.InvariantCulture);

    /// <summary>A text string (titles, bookmarks): UTF-16 with a byte order mark, as hex.</summary>
    public static string Text(string s) => "<FEFF" + Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(s)) + ">";

    /// <summary>An ASCII string in parentheses.</summary>
    public static string Literal(string s) => "(" + s.Replace("\\", "\\\\").Replace("(", "\\(").Replace(")", "\\)").Replace("\r", "\\r").Replace("\n", "\\n") + ")";

    private void Put(string s)
    {
        var buffer = ArrayPool<byte>.Shared.Rent(s.Length);
        for (var i = 0; i < s.Length; i++) buffer[i] = (byte)s[i];
        Put(buffer.AsSpan(0, s.Length));
        ArrayPool<byte>.Shared.Return(buffer);
    }

    private void Put(ReadOnlySpan<byte> bytes)
    {
        _out.Write(bytes);
        _hash.AppendData(bytes);
        _position += bytes.Length;
    }
}
