using System.Buffers.Binary;
using System.IO;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// The outlines of an OpenType CFF font cut down to some glyphs and written as a CID-keyed CFF (PDF's CIDFontType0C): glyph n of
/// the result is CID n. Subroutines nobody calls are emptied.
/// </summary>
internal static class CffSubset
{
    /// <param name="table">The 'CFF ' table.</param>
    /// <param name="glyphs">Source glyph of every CID; the first one must be 0.</param>
    /// <param name="redraw">Gives the outline of a glyph made of two others in the old way ('seac'), which fonts in a PDF may not have; null = such a glyph stays empty.</param>
    /// <returns>Null when the table cannot be read.</returns>
    public static byte[]? Build(ReadOnlySpan<byte> table, IReadOnlyList<ushort> glyphs, string name, Func<ushort, Geometry?>? redraw = null)
    {
        try
        {
            return Write(new Source(table.ToArray()), glyphs, name, redraw);
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or InvalidDataException or OverflowException)
        {
            return null;
        }
    }

    private sealed class Source
    {
        public readonly byte[] Data;
        public readonly Dictionary<int, double[]> Top;
        public readonly List<byte[]> CharStrings, Global;
        public readonly List<(Dictionary<int, double[]> Font, Dictionary<int, double[]> Private, List<byte[]> Subrs)> Dicts = [];
        private readonly byte[]? _select;

        public Source(byte[] data)
        {
            Data = data;
            int at = data[2]; // header size
            Index(ref at);    // names
            var tops = Index(ref at);
            Index(ref at);    // strings: nothing that is kept refers to them
            Global = Index(ref at);
            Top = Dict(tops[0]);
            var charsAt = Int(Top, 17);
            CharStrings = Index(ref charsAt);

            if (Top.ContainsKey(1230)) // already CID-keyed
            {
                var arrayAt = Int(Top, 1236);
                foreach (var font in Index(ref arrayAt))
                {
                    var d = Dict(font);
                    var (p, s) = Private(d);
                    Dicts.Add((d, p, s));
                }
                var selectAt = Int(Top, 1237);
                _select = new byte[CharStrings.Count];
                if (data[selectAt] == 0) Array.Copy(data, selectAt + 1, _select, 0, _select.Length);
                else
                {
                    int ranges = U16(selectAt + 1), r = selectAt + 3;
                    for (var i = 0; i < ranges; i++, r += 3)
                        for (int g = U16(r), end = U16(r + 3); g < end && g < _select.Length; g++)
                            _select[g] = data[r + 2];
                }
            }
            else
            {
                var (p, s) = Private(Top);
                Dicts.Add((new(), p, s));
            }
        }

        public int DictOf(int glyph) => _select is null ? 0 : Math.Min(_select[glyph], Dicts.Count - 1);

        private (Dictionary<int, double[]>, List<byte[]>) Private(Dictionary<int, double[]> owner)
        {
            if (!owner.TryGetValue(18, out var v) || v.Length < 2) return (new(), []);
            int size = (int)v[0], offset = (int)v[1];
            var dict = Dict(Data.AsSpan(offset, size).ToArray());
            List<byte[]> subrs = [];
            if (dict.ContainsKey(19))
            {
                var at = offset + Int(dict, 19);
                subrs = Index(ref at);
            }
            return (dict, subrs);
        }

        private int U16(int at) => Data[at] << 8 | Data[at + 1];

        private List<byte[]> Index(ref int at)
        {
            var count = U16(at);
            at += 2;
            var items = new List<byte[]>(count);
            if (count == 0) return items;
            int size = Data[at++], table = at;
            int Offset(int i)
            {
                var v = 0;
                for (var k = 0; k < size; k++) v = v << 8 | Data[table + i * size + k];
                return v;
            }
            var origin = table + (count + 1) * size - 1;
            for (var i = 0; i < count; i++) items.Add(Data.AsSpan(origin + Offset(i), Offset(i + 1) - Offset(i)).ToArray());
            at = origin + Offset(count);
            return items;
        }

        private static int Int(Dictionary<int, double[]> d, int key) => d.TryGetValue(key, out var v) && v.Length > 0 ? (int)v[0] : throw new InvalidDataException("CFF: missing offset");

        /// <summary>Operator (two byte ones as 1200 + the second byte) → operands.</summary>
        private static Dictionary<int, double[]> Dict(byte[] d)
        {
            var result = new Dictionary<int, double[]>();
            var stack = new List<double>();
            for (var i = 0; i < d.Length;)
            {
                int b = d[i++];
                if (b <= 21)
                {
                    if (b == 12) b = 1200 + d[i++];
                    result[b] = [.. stack];
                    stack.Clear();
                }
                else if (b == 28) { stack.Add(BinaryPrimitives.ReadInt16BigEndian(d.AsSpan(i))); i += 2; }
                else if (b == 29) { stack.Add(BinaryPrimitives.ReadInt32BigEndian(d.AsSpan(i))); i += 4; }
                else if (b == 30) stack.Add(Real(d, ref i));
                else if (b <= 246) stack.Add(b - 139);
                else if (b <= 250) stack.Add((b - 247) * 256 + d[i++] + 108);
                else stack.Add(-(b - 251) * 256 - d[i++] - 108);
            }
            return result;
        }

        private static double Real(byte[] d, ref int i)
        {
            var text = new System.Text.StringBuilder();
            while (i < d.Length)
            {
                var b = d[i++];
                foreach (var nibble in new[] { b >> 4, b & 15 })
                {
                    if (nibble == 15) return double.TryParse(text.ToString(), System.Globalization.CultureInfo.InvariantCulture, out var v) ? v : 0;
                    text.Append(nibble switch { <= 9 => ((char)('0' + nibble)).ToString(), 10 => ".", 11 => "E", 12 => "E-", 14 => "-", _ => "" });
                }
            }
            return 0;
        }
    }

    // ───────────── which subroutines the kept glyphs call ─────────────

    private sealed class Calls(List<byte[]> global, List<byte[]> local)
    {
        public readonly HashSet<int> Global = [], Local = [];
        private readonly List<double> _stack = [];
        private int _stems;
        private int _steps;

        /// <summary>The glyph is an accent put on a letter by naming both.</summary>
        public bool IsComposed { get; private set; }

        /// <summary>The width the glyph states (as the difference to the font's nominal one), when it does.</summary>
        public double? Width { get; private set; }

        public void Glyph(byte[] code)
        {
            _stack.Clear();
            _stems = 0;
            Run(code, 0);
        }

        private bool Run(byte[] c, int depth)
        {
            for (var i = 0; i < c.Length;)
            {
                if (++_steps > 5_000_000) throw new InvalidDataException("CFF: endless subroutines");
                int b = c[i++];
                if (b == 28) { _stack.Add(BinaryPrimitives.ReadInt16BigEndian(c.AsSpan(i))); i += 2; }
                else if (b >= 32)
                {
                    if (b <= 246) _stack.Add(b - 139);
                    else if (b <= 250) _stack.Add((b - 247) * 256 + c[i++] + 108);
                    else if (b <= 254) _stack.Add(-(b - 251) * 256 - c[i++] - 108);
                    else { _stack.Add(BinaryPrimitives.ReadInt32BigEndian(c.AsSpan(i)) / 65536.0); i += 4; }
                }
                else if (b is 1 or 3 or 18 or 23) { _stems += _stack.Count / 2; _stack.Clear(); }
                else if (b is 19 or 20) { _stems += _stack.Count / 2; _stack.Clear(); i += (_stems + 7) / 8; }
                else if (b is 10 or 29)
                {
                    if (_stack.Count == 0 || depth > 10) return true;
                    var list = b == 10 ? local : global;
                    var index = (int)_stack[^1] + Bias(list.Count);
                    _stack.RemoveAt(_stack.Count - 1);
                    if (index < 0 || index >= list.Count) continue;
                    (b == 10 ? Local : Global).Add(index);
                    if (Run(list[index], depth + 1)) return true;
                }
                else if (b == 11) return false;
                else if (b == 14)
                {
                    IsComposed = _stack.Count >= 4;
                    if (_stack.Count >= 5) Width = _stack[0];
                    return true;
                }
                else if (b == 12) { i++; _stack.Clear(); }
                else _stack.Clear();
            }
            return false;
        }

        private static int Bias(int count) => count < 1240 ? 107 : count < 33900 ? 1131 : 32768;
    }

    private static List<byte[]> Keep(List<byte[]> subrs, HashSet<int> used) => [.. subrs.Select((s, i) => used.Contains(i) ? s : [(byte)11])];

    // ───────────── writing ─────────────

    private static byte[] Write(Source source, IReadOnlyList<ushort> glyphs, string name, Func<ushort, Geometry?>? redraw)
    {
        var strings = new List<byte[]> { "Adobe"u8.ToArray(), "Identity"u8.ToArray() };
        var dictsUsed = new List<int>();
        var select = new byte[glyphs.Count];
        var charStrings = new List<byte[]>(glyphs.Count);
        var globalUsed = new HashSet<int>();
        var localUsed = new List<HashSet<int>>();
        for (var i = 0; i < glyphs.Count; i++)
        {
            int glyph = glyphs[i] < source.CharStrings.Count ? glyphs[i] : 0;
            var dict = source.DictOf(glyph);
            var k = dictsUsed.IndexOf(dict);
            if (k < 0)
            {
                k = dictsUsed.Count;
                dictsUsed.Add(dict);
                localUsed.Add([]);
            }
            select[i] = (byte)k;
            var calls = new Calls(source.Global, source.Dicts[dict].Subrs);
            calls.Glyph(source.CharStrings[glyph]);
            if (calls.IsComposed)
            {
                charStrings.Add(Drawn(redraw?.Invoke((ushort)glyph), calls.Width));
                continue;
            }
            charStrings.Add(source.CharStrings[glyph]);
            globalUsed.UnionWith(calls.Global);
            localUsed[k].UnionWith(calls.Local);
        }

        var header = new byte[] { 1, 0, 4, 4 };
        var names = Index([System.Text.Encoding.ASCII.GetBytes(name)]);
        var stringIndex = Index(strings);
        var global = Index(Keep(source.Global, globalUsed));
        var chars = Index(charStrings);

        // charset format 2: one range, CID = glyph number (SID 0 is .notdef and is not listed)
        byte[] charset = glyphs.Count > 1 ? [2, 0, 1, (byte)((glyphs.Count - 2) >> 8), (byte)(glyphs.Count - 2)] : [0];
        var fdSelect = new byte[1 + glyphs.Count];
        select.CopyTo(fdSelect, 1);

        byte[] TopDict(int charsetAt, int selectAt, int charsAt, int arrayAt)
        {
            var d = new MemoryStream();
            Number(d, 391); Number(d, 392); Number(d, 0); Op(d, 1230); // ROS Adobe Identity 0
            foreach (var key in new[] { 5, 1207, 1202, 1203, 1204, 1205, 1208 }) // FontBBox, FontMatrix, italic, underline, paint, stroke
                if (source.Top.TryGetValue(key, out var v))
                {
                    foreach (var x in v) Number(d, x);
                    Op(d, key);
                }
            Number(d, glyphs.Count); Op(d, 1234); // CIDCount
            Offset(d, charsetAt); Op(d, 15);
            Offset(d, selectAt); Op(d, 1237);
            Offset(d, charsAt); Op(d, 17);
            Offset(d, arrayAt); Op(d, 1236);
            return d.ToArray();
        }

        // offsets are always five bytes, so the sizes do not depend on their values
        var topSize = Index([TopDict(0, 0, 0, 0)]).Length;
        var charsetAt = header.Length + names.Length + topSize + stringIndex.Length + global.Length;
        var selectAt = charsetAt + charset.Length;
        var charsAt = selectAt + fdSelect.Length;
        var arrayAt = charsAt + chars.Length;

        var privates = new List<(byte[] Dict, byte[] Subrs)>();
        foreach (var (dict, k) in dictsUsed.Select((d, k) => (source.Dicts[d], k)))
        {
            var subrs = dict.Subrs.Count > 0 ? Index(Keep(dict.Subrs, localUsed[k])) : [];
            var d = new MemoryStream();
            foreach (var (key, values) in dict.Private.OrderBy(p => p.Key))
            {
                if (key == 19) continue;
                foreach (var v in values) Number(d, v);
                Op(d, key);
            }
            if (subrs.Length > 0)
            {
                Offset(d, (int)d.Length + 6); // right after this dictionary: five bytes of offset, one of operator
                Op(d, 19);
            }
            privates.Add((d.ToArray(), subrs));
        }

        byte[] FontArray(int privateAt)
        {
            var fonts = new List<byte[]>();
            for (var k = 0; k < dictsUsed.Count; k++)
            {
                var d = new MemoryStream();
                if (source.Dicts[dictsUsed[k]].Font.TryGetValue(1207, out var matrix))
                {
                    foreach (var x in matrix) Number(d, x);
                    Op(d, 1207);
                }
                Offset(d, privates[k].Dict.Length); Offset(d, privateAt); Op(d, 18);
                privateAt += privates[k].Dict.Length + privates[k].Subrs.Length;
                fonts.Add(d.ToArray());
            }
            return Index(fonts);
        }

        var array = FontArray(arrayAt + FontArray(0).Length);
        var result = new MemoryStream();
        result.Write(header);
        result.Write(names);
        result.Write(Index([TopDict(charsetAt, selectAt, charsAt, arrayAt)]));
        result.Write(stringIndex);
        result.Write(global);
        result.Write(charset);
        result.Write(fdSelect);
        result.Write(chars);
        result.Write(array);
        foreach (var (dict, subrs) in privates)
        {
            result.Write(dict);
            result.Write(subrs);
        }
        return result.ToArray();
    }

    /// <summary>An outline (y down, thousandths of the size) as a charstring: moves, lines and curves only.</summary>
    private static byte[] Drawn(Geometry? outline, double? width)
    {
        var d = new MemoryStream();
        double x = 0, y = 0;
        if (width is { } w) Put(w);
        foreach (var figure in outline is null ? [] : PathGeometry.CreateFromGeometry(outline).Figures.Select(f => f))
        {
            To(figure.StartPoint, 21);
            var at = figure.StartPoint;
            foreach (var s in figure.Segments)
                switch (s)
                {
                    case LineSegment l: To(at = l.Point, 5); break;
                    case PolyLineSegment l:
                        foreach (var p in l.Points) To(at = p, 5);
                        break;
                    case BezierSegment b: Curve(b.Point1, b.Point2, at = b.Point3); break;
                    case PolyBezierSegment b:
                        for (var i = 0; i + 2 < b.Points.Count; i += 3) Curve(b.Points[i], b.Points[i + 1], at = b.Points[i + 2]);
                        break;
                    case QuadraticBezierSegment q: Curve(at + (q.Point1 - at) * (2.0 / 3), q.Point2 + (q.Point1 - q.Point2) * (2.0 / 3), at = q.Point2); break;
                }
        }
        d.WriteByte(14);
        return d.ToArray();

        void To(System.Windows.Point p, byte op)
        {
            Step(p);
            d.WriteByte(op);
        }

        void Curve(System.Windows.Point a, System.Windows.Point b, System.Windows.Point c)
        {
            Step(a);
            Step(b);
            Step(c);
            d.WriteByte(8);
        }

        void Step(System.Windows.Point p)
        {
            Put(Math.Round(p.X) - x);
            Put(Math.Round(-p.Y) - y);
            (x, y) = (Math.Round(p.X), Math.Round(-p.Y));
        }

        void Put(double v)
        {
            var n = (int)Math.Clamp(Math.Round(v), short.MinValue, short.MaxValue);
            if (n is >= -107 and <= 107)
            {
                d.WriteByte((byte)(n + 139));
                return;
            }
            d.WriteByte(28);
            d.WriteByte((byte)(n >> 8));
            d.WriteByte((byte)n);
        }
    }

    private static byte[] Index(IReadOnlyList<byte[]> items)
    {
        if (items.Count == 0) return [0, 0];
        var total = items.Sum(i => i.Length);
        var result = new MemoryStream(3 + (items.Count + 1) * 4 + total);
        result.WriteByte((byte)(items.Count >> 8));
        result.WriteByte((byte)items.Count);
        result.WriteByte(4);
        var offset = 1;
        Span<byte> four = stackalloc byte[4];
        for (var i = 0; i <= items.Count; i++)
        {
            BinaryPrimitives.WriteInt32BigEndian(four, offset);
            result.Write(four);
            if (i < items.Count) offset += items[i].Length;
        }
        foreach (var item in items) result.Write(item);
        return result.ToArray();
    }

    private static void Offset(MemoryStream d, int value)
    {
        d.WriteByte(29);
        Span<byte> four = stackalloc byte[4];
        BinaryPrimitives.WriteInt32BigEndian(four, value);
        d.Write(four);
    }

    private static void Number(MemoryStream d, double value)
    {
        if (value == Math.Floor(value) && Math.Abs(value) < int.MaxValue)
        {
            var v = (int)value;
            if (v is >= -107 and <= 107) d.WriteByte((byte)(v + 139));
            else Offset(d, v);
            return;
        }
        var text = value.ToString("R", System.Globalization.CultureInfo.InvariantCulture).Replace("E-", "c").Replace("E+", "b").Replace("E", "b");
        var nibbles = text.Select(c => c switch { '.' => 10, 'b' => 11, 'c' => 12, '-' => 14, _ => c - '0' }).ToList();
        nibbles.Add(15);
        if (nibbles.Count % 2 != 0) nibbles.Add(15);
        d.WriteByte(30);
        for (var i = 0; i < nibbles.Count; i += 2) d.WriteByte((byte)(nibbles[i] << 4 | nibbles[i + 1]));
    }

    private static void Op(MemoryStream d, int op)
    {
        if (op >= 1200)
        {
            d.WriteByte(12);
            d.WriteByte((byte)(op - 1200));
        }
        else d.WriteByte((byte)op);
    }
}
