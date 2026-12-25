using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>
/// A shape: its place and its properties by name. The names are those of the drawing format the old Word files have in numbers
/// ([MS-ODRAW]), so it is turned into one of its records and drawn by the same code.
/// </summary>
internal sealed class RtfShape
{
    public int Left, Top, Right, Bottom, Order, Wrap = 3, Side;
    public bool IsGroup, Behind, FromPageX, FromMarginX, FromPageY, FromMarginY, IgnoreX, IgnoreY;
    public readonly Dictionary<string, string> Props = new(StringComparer.Ordinal);
    public RtfPicture? Picture, FillPicture;
    /// <summary>Its text as paragraphs.</summary>
    public string? Text;
    public readonly List<RtfShape> Children = [];

    public int Number(string name, int otherwise = 0) => Props.TryGetValue(name, out var v) && long.TryParse(v, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var n) ? unchecked((int)n) : otherwise;

    /// <summary>Numbers of the properties that are used, by name.</summary>
    private static readonly Dictionary<string, int> Known = new(StringComparer.Ordinal)
    {
        ["rotation"] = 0x4, ["dxTextLeft"] = 0x81, ["dyTextTop"] = 0x82, ["dxTextRight"] = 0x83, ["dyTextBottom"] = 0x84, ["WrapText"] = 0x85, ["anchorText"] = 0x87, ["txflTextFlow"] = 0x88, ["gtextSize"] = 0xC3,
        ["cropFromTop"] = 0x100, ["cropFromBottom"] = 0x101, ["cropFromLeft"] = 0x102, ["cropFromRight"] = 0x103, ["geoLeft"] = 0x140, ["geoTop"] = 0x141, ["geoRight"] = 0x142, ["geoBottom"] = 0x143, ["shapePath"] = 0x144,
        ["adjustValue"] = 0x147, ["adjust2Value"] = 0x148, ["adjust3Value"] = 0x149, ["fillType"] = 0x180, ["fillColor"] = 0x181, ["fillOpacity"] = 0x182, ["fillBackColor"] = 0x183, ["fillBackOpacity"] = 0x184, ["fillAngle"] = 0x18B,
        ["fillFocus"] = 0x18C, ["lineColor"] = 0x1C0, ["lineOpacity"] = 0x1C1, ["lineWidth"] = 0x1CB, ["lineStyle"] = 0x1CD, ["lineDashing"] = 0x1CE, ["lineStartArrowhead"] = 0x1D0, ["lineEndArrowhead"] = 0x1D1,
        ["shadowType"] = 0x200, ["shadowColor"] = 0x201, ["shadowOpacity"] = 0x204, ["shadowOffsetX"] = 0x205, ["shadowOffsetY"] = 0x206, ["shadowSoftness"] = 0x21C, ["dxWrapDistLeft"] = 0x384, ["dyWrapDistTop"] = 0x385, ["dxWrapDistRight"] = 0x386,
        ["dyWrapDistBottom"] = 0x387, ["posh"] = 0x38F, ["posrelh"] = 0x390, ["posv"] = 0x391, ["posrelv"] = 0x392,
    };

    /// <summary>Switches: which number they are part of, and their bit.</summary>
    private static readonly Dictionary<string, (int Id, int Bit)> Switches = new(StringComparer.Ordinal)
    {
        ["fFitShapeToText"] = (0xBF, 2), ["gtextFBold"] = (0xFF, 0x20), ["gtextFItalic"] = (0xFF, 0x10), ["fFilled"] = (0x1BF, 0x10), ["fLine"] = (0x1FF, 8), ["fShadow"] = (0x23F, 2), ["fHidden"] = (0x3BF, 2),
        ["fBehindDocument"] = (0x3BF, 0x20), ["fAllowOverlap"] = (0x3BF, 0x200), ["fLayoutInCell"] = (0x3BF, 0x8000),
    };

    private static readonly Dictionary<string, int> Texts = new(StringComparer.Ordinal) { ["gtextUNICODE"] = 0xC0, ["gtextFont"] = 0xC5, ["wzName"] = 0x380, ["wzDescription"] = 0x381 };

    private static readonly Dictionary<string, int> Lists = new(StringComparer.Ordinal) { ["pVerticies"] = 0x145, ["pSegmentInfo"] = 0x146, ["pWrapPolygonVertices"] = 0x383 };

    /// <param name="drawing">Stores pictures.</param>
    /// <param name="boxes">Texts of boxes; a shape names its own by the number in it, from 1.</param>
    public EscherRecord Record(DocDrawing drawing, List<string> boxes, bool inner = false)
    {
        var info = new byte[8];
        var flags = (Number(inner ? "fRelFlipH" : "fFlipH") != 0 ? 0x40 : 0) | (Number(inner ? "fRelFlipV" : "fFlipV") != 0 ? 0x80 : 0);
        BinaryPrimitives.WriteInt32LittleEndian(info.AsSpan(4), flags);
        var shape = new EscherRecord { Type = EscherRecord.Shape };
        shape.Children.Add(new EscherRecord { Type = EscherRecord.ShapeInfo, Instance = Number("shapeType", IsGroup ? 0 : 1), Data = info });
        shape.Children.Add(Options(drawing, boxes));
        if (inner) shape.Children.Add(new EscherRecord { Type = EscherRecord.ChildAnchor, Data = Four(Number("relLeft"), Number("relTop"), Number("relRight"), Number("relBottom")) });
        if (!IsGroup) return shape;
        shape.Children.Add(new EscherRecord { Type = EscherRecord.GroupBox, Data = Four(Number("groupLeft"), Number("groupTop"), Number("groupRight"), Number("groupBottom")) });
        var group = new EscherRecord { Type = EscherRecord.Group };
        group.Children.Add(shape);
        foreach (var c in Children) group.Children.Add(c.Record(drawing, boxes, inner: true));
        return group;
    }

    private static byte[] Four(int a, int b, int c, int d)
    {
        var data = new byte[16];
        foreach (var (at, v) in new[] { (0, a), (4, b), (8, c), (12, d) }) BinaryPrimitives.WriteInt32LittleEndian(data.AsSpan(at), v);
        return data;
    }

    private EscherRecord Options(DocDrawing drawing, List<string> boxes)
    {
        var values = new SortedDictionary<int, int>();
        var data = new SortedDictionary<int, byte[]>();
        foreach (var (name, text) in Props)
        {
            if (Known.TryGetValue(name, out var id)) values[id] = Number(name);
            else if (Switches.TryGetValue(name, out var bit)) values[bit.Id] = values.GetValueOrDefault(bit.Id) | bit.Bit << 16 | (Number(name) != 0 ? bit.Bit : 0);
            else if (Texts.TryGetValue(name, out id) && text.Length > 0) data[id] = Encoding.Unicode.GetBytes(text + "\0");
            else if (Lists.TryGetValue(name, out id) && ListOf(text) is { } list) data[id] = list;
        }
        if (Behind) values[0x3BF] = values.GetValueOrDefault(0x3BF) | 0x20 << 16 | 0x20;
        if (Picture?.ToPicture() is { } picture) values[0x104] = drawing.Store(picture);
        if (FillPicture?.ToPicture() is { } fill) values[0x186] = drawing.Store(fill);
        if (Text is not null)
        {
            boxes.Add(Text);
            values[0x80] = boxes.Count << 16;
        }
        var count = values.Count + data.Count;
        var bytes = new List<byte>();
        void Entry(int id, int value)
        {
            Span<byte> b = stackalloc byte[6];
            BinaryPrimitives.WriteUInt16LittleEndian(b, (ushort)id);
            BinaryPrimitives.WriteInt32LittleEndian(b[2..], value);
            bytes.AddRange(b);
        }
        foreach (var (id, v) in values) Entry(id, v);
        foreach (var (id, d) in data) Entry(id | 0x8000, d.Length);
        foreach (var d in data.Values) bytes.AddRange(d);
        return new EscherRecord { Type = EscherRecord.Options, Instance = count, Data = bytes.ToArray() };
    }

    /// <summary>"8;4;(0,0);(100,0);…": bytes of an item, how many, the items.</summary>
    private static byte[]? ListOf(string text)
    {
        var parts = text.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (parts.Length < 2 || !int.TryParse(parts[0], NumberStyles.None, CultureInfo.InvariantCulture, out var size) || size is not (2 or 4 or 8) || parts.Length > 20000) return null;
        var data = new List<byte>();
        var count = 0;
        foreach (var item in parts.Skip(2))
        {
            var numbers = item.Trim('(', ')').Split(',');
            if (numbers.Length != (size == 8 ? 2 : 1)) return null;
            foreach (var n in numbers)
            {
                if (!long.TryParse(n, NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite, CultureInfo.InvariantCulture, out var v)) return null;
                var b = new byte[8];
                BinaryPrimitives.WriteInt64LittleEndian(b, v);
                data.AddRange(b.AsSpan(0, size == 2 ? 2 : 4));
            }
            count++;
        }
        var head = new byte[6];
        BinaryPrimitives.WriteUInt16LittleEndian(head, (ushort)count);
        BinaryPrimitives.WriteUInt16LittleEndian(head.AsSpan(2), (ushort)count);
        BinaryPrimitives.WriteUInt16LittleEndian(head.AsSpan(4), (ushort)size);
        return [.. head, .. data];
    }

    /// <summary>The line text follows closely around a picture that does not have one: as Word makes it, two pixels inside its right and lower edge.</summary>
    public void Outline()
    {
        if (Picture is null || Wrap is not (4 or 5) || Props.ContainsKey("pWrapPolygonVertices") || Right <= Left || Bottom <= Top) return;
        static int Edge(int twips) => twips / 15.0 is var pixels && pixels > 4 ? (int)(21600 * (Math.Floor(pixels) - 2) / pixels) : 21600;
        int x = Edge(Right - Left), y = Edge(Bottom - Top);
        Props["pWrapPolygonVertices"] = string.Create(CultureInfo.InvariantCulture, $"8;5;(0,0);(0,{y});({x},{y});({x},0);(0,0)");
    }

    /// <summary>Its frame and the way text goes around, as .doc files keep them.</summary>
    public DocAnchor Anchor()
    {
        // (which edge the place is measured from is said by a property too; without one by the older words)
        int x = FromPageX ? 1 : FromMarginX ? 0 : 2, y = FromPageY ? 1 : FromMarginY ? 0 : 2;
        // 1 = around the top and bottom, 2 = square, 3 = none, 4 = tight, 5 = through
        return new DocAnchor(0, Left, Top, Right, Bottom, x << 1 | y << 3 | Wrap << 5 | Side << 9 | (Behind ? 0x4000 : 0));
    }
}

/// <summary>The words and properties of a shape, a group or a picture.</summary>
internal sealed class RtfShapeDest(RtfShape shape) : RtfDest
{
    public RtfShape Shape => shape;

    /// <summary>Name of the property being read.</summary>
    public string Name { get; set; } = "";

    public override void Word(RtfState s, RtfScanner t)
    {
        var n = t.Number;
        switch (t.Word)
        {
            case "shpleft": shape.Left = n; break;
            case "shptop": shape.Top = n; break;
            case "shpright": shape.Right = n; break;
            case "shpbottom": shape.Bottom = n; break;
            case "shpz": shape.Order = Math.Clamp(n, 0, 1 << 20); break;
            case "shpwr": shape.Wrap = n is >= 1 and <= 5 ? n : 2; break;
            case "shpwrk": shape.Side = n is >= 0 and <= 3 ? n : 0; break;
            case "shpfblwtxt": shape.Behind = n == 1; break;
            case "shpbxpage": shape.FromPageX = true; break;
            case "shpbxmargin": shape.FromMarginX = true; break;
            case "shpbypage": shape.FromPageY = true; break;
            case "shpbymargin": shape.FromMarginY = true; break;
        }
    }
}

/// <summary>\pict: the bytes of a picture and how large it is shown.</summary>
internal sealed class RtfPicture : RtfDest
{
    private readonly MemoryStream _data = new();
    private int _half = -1;
    private string _kind = "";
    private int _mapping, _width, _height, _goalX, _goalY, _scaleX = 100, _scaleY = 100, _cropLeft, _cropTop, _cropRight, _cropBottom;

    /// <summary>\picprop: crop, line, name.</summary>
    public RtfShape Shape { get; } = new();

    public override bool Raw => true;

    public override void Word(RtfState s, RtfScanner t)
    {
        var n = t.Number;
        switch (t.Word)
        {
            case "pngblip" or "jpegblip" or "emfblip" or "macpict" or "wmetafile" or "dibitmap" or "wbitmap" or "pmmetafile": (_kind, _mapping) = (t.Word, n); break;
            case "picw": _width = n; break;
            case "pich": _height = n; break;
            case "picwgoal": _goalX = n; break;
            case "pichgoal": _goalY = n; break;
            case "picscalex": _scaleX = Math.Clamp(n, 1, 10000); break;
            case "picscaley": _scaleY = Math.Clamp(n, 1, 10000); break;
            case "piccropl": _cropLeft = n; break;
            case "piccropt": _cropTop = n; break;
            case "piccropr": _cropRight = n; break;
            case "piccropb": _cropBottom = n; break;
        }
    }

    public override void Bytes(ReadOnlySpan<byte> bytes)
    {
        foreach (var b in bytes)
        {
            var v = b switch { >= (byte)'0' and <= (byte)'9' => b - '0', >= (byte)'a' and <= (byte)'f' => b - 'a' + 10, >= (byte)'A' and <= (byte)'F' => b - 'A' + 10, _ => -1 };
            if (v < 0) continue;
            if (_half < 0) _half = v;
            else
            {
                _data.WriteByte((byte)(_half << 4 | v));
                _half = -1;
            }
        }
    }

    public override void Binary(ReadOnlyMemory<byte> bytes) => _data.Write(bytes.Span);

    /// <summary>What was read so far.</summary>
    public byte[] Data => _data.ToArray();

    private EscherPicture? _picture;

    /// <summary>The picture as a file of its own; null when there is none that can be shown.</summary>
    public EscherPicture? ToPicture()
    {
        if (_picture is not null || _data.Length < 8) return _picture;
        var d = _data.ToArray();
        // what it is counts, not what it is called
        if (d.AsSpan().StartsWith((ReadOnlySpan<byte>)[0x89, 0x50, 0x4E, 0x47])) return _picture = new(d, ".png", "image/png");
        if (d[0] == 0xFF && d[1] == 0xD8) return _picture = new(d, ".jpeg", "image/jpeg");
        if (d.AsSpan().StartsWith("GIF8"u8)) return _picture = new(d, ".gif", "image/gif");
        if (d.AsSpan().StartsWith("BM"u8) && _kind != "wmetafile") return _picture = new(d, ".bmp", "image/bmp");
        switch (_kind)
        {
            case "emfblip": return _picture = new(d, ".emf", "image/x-emf");
            case "wmetafile": return _picture = EscherPicture.Metafile(d, Size.Width, Size.Height);
            case "dibitmap" when EscherPicture.Dib(d) is { } bitmap: return _picture = bitmap;
            default: return null;
        }
    }

    /// <summary>The whole picture in twips, before it is scaled and cropped.</summary>
    private (int Width, int Height) Size
    {
        get
        {
            if (_goalX > 0 && _goalY > 0) return (_goalX, _goalY);
            // hundredths of a millimetre for metafiles, pixels for others
            if (_width > 0 && _height > 0) return _kind is "wmetafile" or "emfblip" ? ((int)(_width * 1440L / 2540), (int)(_height * 1440L / 2540)) : ((int)Math.Min(_width * 15L, 31680), (int)Math.Min(_height * 15L, 31680));
            return _data.Length > 8 && _kind != "wmetafile" && ImageInfo.Read(_data.GetBuffer().AsSpan(0, (int)_data.Length)) is { Points: var size } ? ((int)Math.Min(size.Width * 20, 31680), (int)Math.Min(size.Height * 20, 31680)) : (1440, 1440);
        }
    }

    /// <summary>As it is shown, in EMU; what is cut off goes into <see cref="Shape"/>.</summary>
    public (long Width, long Height) Shown()
    {
        var (width, height) = Size;
        void Crop(string name, int twips, int of)
        {
            if (twips != 0 && !Shape.Props.ContainsKey(name)) Shape.Props[name] = ((long)twips * 65536 / Math.Max(1, of)).ToString(CultureInfo.InvariantCulture);
        }
        Crop("cropFromLeft", _cropLeft, width);
        Crop("cropFromRight", _cropRight, width);
        Crop("cropFromTop", _cropTop, height);
        Crop("cropFromBottom", _cropBottom, height);
        return (Math.Max(1, (long)(width - _cropLeft - _cropRight) * _scaleX / 100 * 635), Math.Max(1, (long)(height - _cropTop - _cropBottom) * _scaleY / 100 * 635));
    }
}

/// <summary>{\*\do …}: drawings of Word 6 and 95.</summary>
internal sealed class RtfOldDrawing : RtfDest
{
    public readonly RtfShape Shape = new() { Wrap = 3 };
    private int _x, _y, _width, _height, _fromX, _fromY, _toX, _toY;
    private readonly int[] _line = new int[3], _front = [255, 255, 255], _back = [255, 255, 255];
    private bool _isLine;
    private int _pattern = 1;

    /// <summary>One simple shape was found.</summary>
    public bool Any { get; private set; }

    private void Kind(int type)
    {
        if (Any) return;
        (Any, _isLine) = (true, type == 20);
        Shape.Props["shapeType"] = type.ToString(CultureInfo.InvariantCulture);
    }

    public override void Word(RtfState s, RtfScanner t)
    {
        var n = t.Number;
        switch (t.Word)
        {
            case "dobxpage": Shape.FromPageX = true; break;
            case "dobxmargin": Shape.FromMarginX = true; break;
            case "dobypage": Shape.FromPageY = true; break;
            case "dobymargin": Shape.FromMarginY = true; break;
            case "dodhgt": Shape.Order = Math.Clamp(n - 8192, 0, 10000); break;
            case "dprect": Kind(1); break;
            case "dproundr": Kind(2); break;
            case "dpellipse": Kind(3); break;
            case "dpline": Kind(20); break;
            case "dptxbx": Kind(202); break;
            case "dpptx": (_fromX, _toX) = _isLine && _points++ == 0 ? (n, _toX) : (_fromX, n); break;
            case "dppty": (_fromY, _toY) = _isLine && _points++ == 1 ? (n, _toY) : (_fromY, n); break;
            case "dpx": _x = n; break;
            case "dpy": _y = n; break;
            case "dpxsize": _width = n; break;
            case "dpysize": _height = n; break;
            case "dplinew": Shape.Props["lineWidth"] = (n * 635L).ToString(CultureInfo.InvariantCulture); break;
            case "dplinehollow": Shape.Props["fLine"] = "0"; break;
            case "dplinedash": Shape.Props["lineDashing"] = "6"; break;
            case "dplinedot": Shape.Props["lineDashing"] = "2"; break;
            case "dplinecor": _line[0] = n; break;
            case "dplinecog": _line[1] = n; break;
            case "dplinecob": _line[2] = n; break;
            case "dpfillfgcr": _front[0] = n; break;
            case "dpfillfgcg": _front[1] = n; break;
            case "dpfillfgcb": _front[2] = n; break;
            case "dpfillbgcr": _back[0] = n; break;
            case "dpfillbgcg": _back[1] = n; break;
            case "dpfillbgcb": _back[2] = n; break;
            case "dpfillpat": _pattern = n; break;
        }
    }

    private int _points;

    private static string Color(int[] c) => ((c[0] & 0xFF) | (c[1] & 0xFF) << 8 | (c[2] & 0xFF) << 16).ToString(CultureInfo.InvariantCulture);

    public void Finish()
    {
        (Shape.Left, Shape.Top, Shape.Right, Shape.Bottom) = _isLine && _points >= 4 ? (_x + Math.Min(_fromX, _toX), _y + Math.Min(_fromY, _toY), _x + Math.Max(_fromX, _toX), _y + Math.Max(_fromY, _toY)) : (_x, _y, _x + _width, _y + _height);
        if (_isLine && _fromX > _toX) Shape.Props["fFlipH"] = "1";
        if (_isLine && _fromY > _toY) Shape.Props["fFlipV"] = "1";
        Shape.Props["lineColor"] = Color(_line);
        if (_pattern == 0) Shape.Props["fFilled"] = "0";
        else Shape.Props["fillColor"] = Color(_pattern == 1 ? _back : _front);
    }
}
