using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>The pictures, shapes, charts and comments floating over one sheet, written as the drawing parts of the new format.</summary>
internal sealed class XlsDrawing
{
    private const double EmuPerPoint = 12700, EmuPerPixel = 9525;

    private readonly XlsBook _book;
    private readonly XlsSheet _sheet;
    private readonly Func<int, string?> _picture;
    private readonly Func<(int First, int Last), string?> _chart;
    private readonly StringBuilder _xml = new();
    private readonly Dictionary<int, (EscherRecord Anchor, EscherOptions Options)> _boxes = [];
    private readonly ShapeLook _look;
    private int _object, _id = 1;

    /// <param name="picture">Gives the relationship of a stored picture.</param>
    /// <param name="chart">Gives the relationship of a chart.</param>
    public XlsDrawing(XlsBook book, XlsSheet sheet, Func<int, string?> picture, Func<(int First, int Last), string?> chart)
    {
        (_book, _sheet, _picture, _chart) = (book, sheet, picture, chart);
        _look = new ShapeLook(book.Styles.PaletteColor, picture);
        foreach (var drawing in EscherRecord.Read(sheet.Drawing).Where(r => r.Type == EscherRecord.Drawing))
            foreach (var group in drawing.Children.Where(c => c.Type == EscherRecord.Group))
                foreach (var shape in group.Children) Top(shape);
    }

    /// <summary>The drawing part, null when nothing is left to show.</summary>
    public string? Xml => _xml.Length == 0 ? null
        : "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" + _xml + "</xdr:wsDr>";

    /// <summary>The shape itself, or the one that stands for a group.</summary>
    private static EscherRecord? Head(EscherRecord r) => r.Type == EscherRecord.Shape ? r : r.Type == EscherRecord.Group ? r.Children.FirstOrDefault(c => c.Type == EscherRecord.Shape) : null;

    private void Top(EscherRecord record)
    {
        if (Head(record) is not { } head) return;
        if (head.Child(EscherRecord.ClientAnchor) is not { Data.Length: >= 18 } anchor)
        {
            // the root of the drawing; whatever has data still takes its object
            Skip(record);
            return;
        }
        int left = Position(anchor.Short(2), anchor.Short(4), true), top = Position(anchor.Short(6), anchor.Short(8), false),
            right = Position(anchor.Short(10), anchor.Short(12), true), bottom = Position(anchor.Short(14), anchor.Short(16), false);
        var content = Shape(record, (left, top, Math.Max(0, right - left), Math.Max(0, bottom - top)), anchor, out var o);
        if (content is null) return;
        var move = anchor.Short(0);
        _xml.Append($"<xdr:twoCellAnchor editAs=\"{((move & 1) == 0 ? "twoCell" : (move & 2) != 0 ? "absolute" : "oneCell")}\">");
        Corner("from", anchor.Short(2), anchor.Short(4), anchor.Short(6), anchor.Short(8));
        Corner("to", anchor.Short(10), anchor.Short(12), anchor.Short(14), anchor.Short(16));
        _xml.Append(content).Append("<xdr:clientData").Append(o?.Locked == false ? " fLocksWithSheet=\"0\"" : "").Append(o?.Printed == false ? " fPrintsWithSheet=\"0\"/>" : "/>").Append("</xdr:twoCellAnchor>");
    }

    private void Skip(EscherRecord record)
    {
        if (record.Type == EscherRecord.ClientData) _object++;
        foreach (var c in record.Children) Skip(c);
    }

    private void Corner(string name, int column, int x, int row, int y)
    {
        var dx = (long)(Math.Min(x, 1024) / 1024.0 * _sheet.ColumnPixels(column) * EmuPerPixel);
        var dy = (long)(Math.Min(y, 256) / 256.0 * _sheet.RowPoints(row) * EmuPerPoint);
        _xml.Append(CultureInfo.InvariantCulture, $"<xdr:{name}><xdr:col>{column}</xdr:col><xdr:colOff>{dx}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{dy}</xdr:rowOff></xdr:{name}>");
    }

    /// <summary>The distance of a place from the corner of the sheet in EMU.</summary>
    private int Position(int cell, int part, bool horizontal)
    {
        double sum = 0;
        for (var i = 0; i < cell; i++) sum += horizontal ? _sheet.ColumnPixels(i) * EmuPerPixel : _sheet.RowPoints(i) * EmuPerPoint;
        sum += horizontal ? Math.Min(part, 1024) / 1024.0 * _sheet.ColumnPixels(cell) * EmuPerPixel : Math.Min(part, 256) / 256.0 * _sheet.RowPoints(cell) * EmuPerPoint;
        return (int)Math.Min(sum, int.MaxValue);
    }

    // ───────────── shapes ─────────────

    private string? Shape(EscherRecord record, (long X, long Y, long W, long H) box, EscherRecord? anchor, out XlsObject? o)
    {
        var head = Head(record)!;
        o = head.Child(EscherRecord.ClientData) is not null && _object < _sheet.Objects.Count ? _sheet.Objects[_object] : null;
        if (head.Child(EscherRecord.ClientData) is not null) _object++;
        var options = new EscherOptions(head);
        var info = head.Child(EscherRecord.ShapeInfo);
        var flags = info?.Int(4) ?? 0;
        if (record.Type == EscherRecord.Group) return GroupXml(record, head, box, options, flags);
        if (o is { Kind: 0x19 })
        {
            if (anchor is not null) _boxes[o.Id] = (anchor, options);
            return null;
        }
        // buttons, lists and other controls run macros or belong to a filter
        if (o is { Kind: 0x07 or (>= 0x0B and <= 0x14) } || (flags & 8) != 0 || options.Flag(0x3BF, 2, false)) return null;
        var id = ++_id;
        var name = $"<xdr:cNvPr id=\"{id}\" name=\"{XlsXml.Attr(options.Text(0x380) is { Length: > 0 } n ? n : (o?.Chart is not null ? "Chart " : "Shape ") + id)}\"{(options.Text(0x381) is { Length: > 0 } d ? $" descr=\"{XlsXml.Attr(d)}\"" : "")}/>";
        if (o?.Chart is { } chart)
            return _chart(chart) is { } chartRel ? ChartFrame(name, chartRel) : null;

        var type = info?.Instance ?? 1;
        var transform = ShapeLook.Transform(box, options, flags);
        if (options.Get(0x104) is > 0 and var number && _picture(number) is { } rel)
        {
            return $"<xdr:pic><xdr:nvPicPr>{name}<xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip {ShapeLook.RelNames} r:embed=\"{rel}\"/>"
                + $"{ShapeLook.Crop(options)}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>{transform}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{(options.Flag(0x1FF, 8, false) ? _look.Line(options) : "")}</xdr:spPr></xdr:pic>";
        }
        var isLine = ShapeXml.IsLine(type);
        // newer versions keep the whole shape in their own words; it counts while the text is still the same, and outside of groups
        if (anchor is not null && _book.ThemeXml is not null && options.Data(0x3A9) is { Length: > 0 } modern && EmbeddedPackage.Shape(modern.ToArray()) is { } own && Same(own.Text, o?.Text ?? "")) return own.Xml;
        var look = $"<xdr:spPr>{transform}{ShapeLook.Geometry(type, options)}{(isLine ? "" : _look.Fill(options))}{_look.Line(options)}{_look.Shadow(options)}</xdr:spPr>";
        if (isLine) return $"<xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr>{name}<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>{look}</xdr:cxnSp>";
        return $"<xdr:sp macro=\"\" textlink=\"\"{(o is { Text.Length: > 0 } && (o.TextAlign & 0x200) == 0 ? " fLocksText=\"0\"" : "")}><xdr:nvSpPr>{name}<xdr:cNvSpPr{(type == 202 ? " txBox=\"1\"" : "")}/></xdr:nvSpPr>{look}{Text(o, options)}</xdr:sp>";
    }

    private static bool Same(string a, string b) => a.Where(c => c > ' ').SequenceEqual(b.Where(c => c > ' '));

    public static string ChartFrame(string name, string rel) =>
        $"<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>{name}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
        + $"<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" {ShapeLook.RelNames} r:id=\"{rel}\"/></a:graphicData></a:graphic></xdr:graphicFrame>";

    private string? GroupXml(EscherRecord record, EscherRecord head, (long X, long Y, long W, long H) box, EscherOptions options, int flags)
    {
        var inner = head.Child(EscherRecord.GroupBox);
        if (inner is null) return null;
        long x = inner.Int(0), y = inner.Int(4), w = Math.Max(1, (long)inner.Int(8) - x), h = Math.Max(1, (long)inner.Int(12) - y);
        var id = ++_id;
        var sb = new StringBuilder();
        foreach (var child in record.Children.Where(c => c != head))
        {
            if (Head(child) is not { } shape) continue;
            var a = shape.Child(EscherRecord.ChildAnchor);
            var place = a is null ? (x, y, w, h) : (a.Int(0), a.Int(4), Math.Max(0, (long)a.Int(8) - a.Int(0)), Math.Max(0, (long)a.Int(12) - a.Int(4)));
            sb.Append(Shape(child, place, null, out _));
        }
        if (sb.Length == 0) return null;
        var transform = ShapeLook.Transform(box, options, flags, $"<a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/>");
        return $"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{id}\" name=\"Group {id}\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>{transform}</xdr:grpSpPr>{sb}</xdr:grpSp>";
    }

    private string Text(XlsObject? o, EscherOptions options)
    {
        var text = o?.Text ?? "";
        if (text.Length == 0) return "";
        var vertical = (o!.TextAlign >> 4 & 7) switch { 2 => "ctr", 3 => "b", _ => "t" };
        var turn = o.TextRotation switch { 1 => " vert=\"wordArtVert\"", 2 => " vert=\"vert270\"", 3 => " vert=\"vert\"", _ => "" };
        var sb = new StringBuilder($"<xdr:txBody><a:bodyPr{turn} vertOverflow=\"clip\" wrap=\"{(options.Get(0x85) == 2 ? "none" : "square")}\" lIns=\"{options.Get(0x81, 91440)}\" tIns=\"{options.Get(0x82, 45720)}\" rIns=\"{options.Get(0x83, 91440)}\" bIns=\"{options.Get(0x84, 45720)}\" anchor=\"{vertical}\"/><a:lstStyle/>");
        var align = (o.TextAlign >> 1 & 7) switch { 2 => "ctr", 3 => "r", 4 => "just", 7 => "dist", _ => "l" };
        var at = 0;
        foreach (var line in text.Split('\n'))
        {
            sb.Append($"<a:p><a:pPr algn=\"{align}\"/>");
            foreach (var (from, length, font) in Pieces(o.Runs, at, line.Length))
                sb.Append($"<a:r>{RunProperties(font)}<a:t>{XlsXml.Text(line.Substring(from - at, length).TrimEnd('\r'))}</a:t></a:r>");
            sb.Append("</a:p>");
            at += line.Length + 1;
        }
        return sb.Append("</xdr:txBody>").ToString();
    }

    /// <summary>Cuts a line of text where its font changes.</summary>
    private static IEnumerable<(int From, int Length, int Font)> Pieces(TextRun[] runs, int from, int length)
    {
        var end = from + length;
        while (from < end)
        {
            var font = 0;
            var next = end;
            foreach (var run in runs)
            {
                if (run.Start <= from) font = run.Font;
                else if (run.Start < next) next = run.Start;
            }
            yield return (from, next - from, font);
            from = next;
        }
    }

    private string RunProperties(int font)
    {
        if (_book.Styles.DrawingFont(font) is not { } f) return "";
        return $"<a:rPr sz=\"{(int)Math.Round(f.Size * 100)}\"{(f.Bold ? " b=\"1\"" : "")}{(f.Italic ? " i=\"1\"" : "")}{(f.Underline ? " u=\"sng\"" : "")}><a:solidFill><a:srgbClr val=\"{f.Color ?? 0:X6}\"/></a:solidFill><a:latin typeface=\"{XlsXml.Attr(f.Name)}\"/></a:rPr>";
    }

    // ───────────── comments ─────────────

    public bool HasNotes => _sheet.Notes.Count > 0;

    public string CommentsXml()
    {
        var authors = _sheet.Notes.Select(n => n.Author).Distinct().ToList();
        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors>");
        foreach (var a in authors) sb.Append($"<author>{XlsXml.Text(a)}</author>");
        sb.Append("</authors><commentList>");
        foreach (var n in _sheet.Notes)
        {
            sb.Append($"<comment ref=\"{XlsXml.Cell(n.Row, n.Column)}\" authorId=\"{authors.IndexOf(n.Author)}\"><text>");
            if (_sheet.Objects.Find(o => o.Id == n.Object && o.Kind == 0x19) is { } o)
                foreach (var (from, length, font) in Pieces(o.Runs, 0, o.Text.Length))
                    sb.Append($"<r><rPr>{NoteFont(font)}</rPr><t xml:space=\"preserve\">{XlsXml.Text(o.Text.Substring(from, length))}</t></r>");
            sb.Append("</text></comment>");
        }
        return sb.Append("</commentList></comments>").ToString();
    }

    private string NoteFont(int font) => _book.Styles.RunFont(font);

    /// <summary>The boxes of the comments; Excel still wants them in the drawing language of 1998.</summary>
    public string BoxesXml()
    {
        var sb = new StringBuilder("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>"
            + "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>");
        var number = 1025;
        foreach (var n in _sheet.Notes)
        {
            var place = $"{n.Column + 1}, 15, {n.Row}, 2, {n.Column + 3}, 15, {n.Row + 4}, 4";
            var fill = "#ffffe1";
            if (_boxes.TryGetValue(n.Object, out var box))
            {
                int X(int column, int part) => (int)(Math.Min(part, 1024) / 1024.0 * _sheet.ColumnPixels(column));
                int Y(int row, int part) => (int)(Math.Min(part, 256) / 256.0 * _sheet.RowPoints(row) * 96 / 72);
                var a = box.Anchor;
                place = $"{a.Short(2)}, {X(a.Short(2), a.Short(4))}, {a.Short(6)}, {Y(a.Short(6), a.Short(8))}, {a.Short(10)}, {X(a.Short(10), a.Short(12))}, {a.Short(14)}, {Y(a.Short(14), a.Short(16))}";
                // the usual color of notes is a color of Windows
                if (box.Options.Get(0x181, 0x10000050) is var c && (c & 0x10000000) == 0) fill = "#" + ((c & 0x08000000) != 0 ? _book.Styles.PaletteColor(c & 0xFF) ?? 0xFFFFE1 : (uint)((c & 0xFF) << 16 | (c & 0xFF00) | (c >> 16 & 0xFF))).ToString("x6", CultureInfo.InvariantCulture);
            }
            sb.Append($"<v:shape id=\"_x0000_s{number++}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:60pt;margin-top:2pt;width:108pt;height:60pt;z-index:{number - 1025};visibility:{(n.Shown ? "visible" : "hidden")}\" fillcolor=\"{fill}\" o:insetmode=\"auto\">"
                + $"<v:fill color2=\"{fill}\"/><v:shadow color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox>"
                + $"<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{place}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{n.Row}</x:Row><x:Column>{n.Column}</x:Column>{(n.Shown ? "<x:Visible/>" : "")}</x:ClientData></v:shape>");
        }
        return sb.Append("</xml>").ToString();
    }
}
