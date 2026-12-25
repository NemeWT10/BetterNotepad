using System.Globalization;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Sheet.Reading;

/// <summary>Reads the parts linked from a sheet: tables, notes, conversations, drawings.</summary>
internal static class PartsReader
{
    public static Seq<SheetTable> Tables(Worksheet s)
    {
        if (s.Part is null) return default;
        var list = new List<SheetTable>();
        foreach (var rel in s.Workbook.Package.RelsOf(s.Part))
            if (rel is { Kind: "table", External: false } && s.Workbook.Package.Exists(rel.Target) && Table(s.Workbook, rel.Target) is { } t) list.Add(t);
        return Seq<SheetTable>.Of(list);
    }

    private static SheetTable? Table(Workbook w, string part)
    {
        var xml = w.Package.ReadText(part);
        var e = XmlParser.Parse(xml);
        if (CellRange.Parse(e["ref"]) is not { } range) return null;
        var columns = (e.Child("x:tableColumns")?.ChildrenNamed("x:tableColumn") ?? []).Select(c => new TableColumn(c.Int("id") ?? 0, Utf8Numbers.Unescape(c["name"] ?? ""))
        {
            Totals = c["totalsRowFunction"] switch
            {
                "average" => TotalsFunction.Average, "count" => TotalsFunction.Count, "countNums" => TotalsFunction.CountNumbers, "max" => TotalsFunction.Max, "min" => TotalsFunction.Min, "sum" => TotalsFunction.Sum,
                "stdDev" => TotalsFunction.StdDev, "var" => TotalsFunction.Var, "custom" => TotalsFunction.Custom, _ => TotalsFunction.None,
            },
            TotalsLabel = c["totalsRowLabel"], TotalsFormula = c.Child("x:totalsRowFormula")?.Text, Formula = c.Child("x:calculatedColumnFormula")?.Text,
        });
        var style = e.Child("x:tableStyleInfo");
        var t = new SheetTable(e.Int("id") ?? 0, e["displayName"] ?? e["name"] ?? "", range, Seq<TableColumn>.Of(columns))
        {
            HasHeader = (e.Int("headerRowCount") ?? 1) > 0, HasTotals = (e.Int("totalsRowCount") ?? 0) > 0, StyleName = style?["name"], RowStripes = style?.Bool("showRowStripes") ?? false,
            ColumnStripes = style?.Bool("showColumnStripes") ?? false, FirstColumn = style?.Bool("showFirstColumn") ?? false, LastColumn = style?.Bool("showLastColumn") ?? false, Part = part,
            Filter = e.Child("x:autoFilter") is { } f ? FrameReader.Filter(f, xml, w.Styles.Diffs, e.Child("x:sortState")) : null,
        };
        t.SetSource(xml);
        return t;
    }

    public static Seq<PivotArea> Pivots(Worksheet s)
    {
        if (s.Part is null) return default;
        var list = new List<PivotArea>();
        foreach (var rel in s.Workbook.Package.RelsOf(s.Part))
            if (rel is { Kind: "pivotTable", External: false } && s.Workbook.Package.Exists(rel.Target) && Whole(s.Workbook.Package, rel.Target) is { } e && CellRange.Parse(e.Child("x:location")?["ref"]) is { } range)
            {
                var pages = e.Child("x:location")!.Int("rowPageCount") is > 0 and var n ? Math.Min(n + 1, range.Top) : 0;
                list.Add(new PivotArea(e["name"] ?? "", range with { Top = range.Top - pages }) { Part = rel.Target, PageRows = pages, Layout = Layout(e), State = s.Workbook.LoadPivot(rel.Target, s.FileId) });
            }
        return Seq<PivotArea>.Of(list);
    }

    /// <summary>A part as XML; null when it is cut off or no XML at all: its cells are shown, it stays in the file.</summary>
    internal static XElem? Whole(OfficePackage package, string part)
    {
        try
        {
            return package.ReadXml(part);
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    private static PivotLayout Layout(XElem e)
    {
        var place = e.Child("x:location")!;
        var style = e.Child("x:pivotTableStyleInfo");
        var rowFields = e.Child("x:rowFields")?.ChildrenNamed("x:field").Select(f => f.Int("x") ?? 0).ToArray() ?? [];
        var columnFields = e.Child("x:colFields")?.ChildrenNamed("x:field").Count() ?? 0;
        var fields = e.Child("x:pivotFields")?.ChildrenNamed("x:pivotField").ToArray() ?? [];
        // a field stands in the column of the one before it when both layouts say so
        var shared = e.Bool("compact") != false && rowFields.Length > 1 && ((uint)rowFields[0] >= (uint)fields.Length || (fields[rowFields[0]].Bool("compact") != false && fields[rowFields[0]].Bool("outline") != false));
        return new PivotLayout
        {
            StyleName = style?["name"], RowHeaders = style?.Bool("showRowHeaders") ?? false, ColumnHeaders = style?.Bool("showColHeaders") ?? false, RowStripes = style?.Bool("showRowStripes") ?? false,
            ColumnStripes = style?.Bool("showColStripes") ?? false, LastColumn = style?.Bool("showLastColumn") ?? false,
            HeaderRows = place.Int("firstDataRow") ?? 1, FirstHeaderRow = place.Int("firstHeaderRow") ?? 0, LabelColumns = place.Int("firstDataCol") ?? 1,
            Rows = Lines(e.Child("x:rowItems"), rowFields.Length), Columns = Lines(e.Child("x:colItems"), columnFields),
            PageFields = e.Child("x:pageFields")?.ChildrenNamed("x:pageField").Count() ?? 0, PageFieldRows = place.Int("rowPageCount") ?? 0, Buttons = shared && e.Bool("showDrill") != false,
        };
    }

    /// <summary>An item names its groups from depth r on; one that does not reach the innermost is the heading of a group.</summary>
    private static PivotLookLine[] Lines(XElem? items, int fields)
    {
        if (items is null) return [];
        var list = new List<PivotLookLine>();
        foreach (var i in items.ChildrenNamed("x:i"))
        {
            var level = i.Int("r") ?? 0;
            list.Add(i["t"] switch
            {
                null or "data" => level + i.ChildrenNamed("x:x").Count() < fields ? new PivotLookLine(PivotLookKind.Heading, level) : new PivotLookLine(PivotLookKind.Data, level),
                "grand" => new PivotLookLine(PivotLookKind.Grand, 0), "blank" => new PivotLookLine(PivotLookKind.Blank, level), _ => new PivotLookLine(PivotLookKind.Subtotal, level),
            });
        }
        return [.. list];
    }

    public static void Notes(Worksheet s)
    {
        if (s.Part is null) return;
        var package = s.Workbook.Package;
        if (package.PartByKind(s.Part, "comments") is { } part)
        {
            var xml = package.ReadText(part);
            var root = XmlParser.Parse(xml);
            var shapes = Shapes(s);
            var authors = (root.Child("x:authors")?.ChildrenNamed("x:author") ?? []).Select(a => a.Text).ToArray();
            var list = new List<CellNote>();
            foreach (var c in root.Child("x:commentList")?.ChildrenNamed("x:comment") ?? [])
            {
                if (CellRef.Parse(c["ref"]) is not { } at) continue;
                var (text, rich) = c.Child("x:text") is { } t ? SharedStringsReader.Item(t) : ("", null);
                var shape = shapes.GetValueOrDefault(at);
                var note = new CellNote(at, c.Int("authorId") is { } a && (uint)a < (uint)authors.Length ? authors[a] : "", rich ?? new RichText(new TextRun[] { new(text, null) })) { Visible = shape.Visible, Anchor = shape.Anchor };
                note.SetSource(xml[c.Start..c.End]);
                list.Add(note);
            }
            s.Notes = Seq<CellNote>.Of(list);
        }
        var threads = new List<ThreadedComment>();
        foreach (var rel in package.RelsOf(s.Part))
        {
            if (rel.Kind != "threadedComment" || !package.Exists(rel.Target)) continue;
            var xml = package.ReadText(rel.Target);
            var tc = XmlParser.Parse(xml);
            var people = package.PartByKind(s.Workbook.MainPart, "person") is { } pp && package.ReadXml(pp) is { } persons
                ? persons.Children.Where(p => p["id"] is not null).GroupBy(p => p["id"]!).ToDictionary(g => g.Key, g => g.First()["displayName"] ?? "", StringComparer.OrdinalIgnoreCase) : [];
            foreach (var c in tc.Children)
            {
                if (c.Local != "threadedComment" || CellRef.Parse(c["ref"]) is not { } at) continue;
                var comment = new ThreadedComment(at, c["id"] ?? "", people.GetValueOrDefault(c["personId"] ?? "", ""), c.Children.FirstOrDefault(x => x.Local == "text")?.Text ?? "",
                    DateTime.TryParse(c["dT"], CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out var d) ? d : null, c["parentId"], c.Bool("done") ?? false);
                comment.SetSource(xml[c.Start..c.End]);
                threads.Add(comment);
            }
        }
        s.Comments = Seq<ThreadedComment>.Of(threads);
    }

    /// <summary>The boxes of notes are old VML shapes; a broken VML part only costs their places.</summary>
    private static Dictionary<CellRef, (bool Visible, Seq<int> Anchor)> Shapes(Worksheet s)
    {
        var result = new Dictionary<CellRef, (bool, Seq<int>)>();
        try
        {
            if (s.Workbook.Package.RelById(s.Part!, s.NotesShapes) is not { External: false, Target: var part } || s.Workbook.Package.ReadXml(part) is not { } root) return result;
            foreach (var shape in root.ChildrenNamed("v:shape"))
            {
                if (shape.Child("xvml:ClientData") is not { } data || data["ObjectType"] != "Note") continue;
                if (XElem.ParseInt(data.Child("xvml:Row")?.Text.Trim()) is not { } row || XElem.ParseInt(data.Child("xvml:Column")?.Text.Trim()) is not { } column) continue;
                var anchor = (data.Child("xvml:Anchor")?.Text ?? "").Split(',').Select(x => XElem.ParseInt(x.Trim()) ?? 0).ToArray();
                result[new CellRef(row, column)] = (data.Child("xvml:Visible") is { } v && v.Text.Trim() is not ("False" or "false" or "f"), anchor.Length == 8 ? anchor : []);
            }
        }
        catch (InvalidDataException) { }
        return result;
    }

    public static Seq<SheetDrawing> Drawings(Worksheet s)
    {
        if (s.Part is null || s.Workbook.Package.PartByKind(s.Part, "drawing") is not { } part) return default;
        return DrawingsOf(s.Workbook.Package, part, s.Workbook.Package.ReadText(part));
    }

    public static Seq<SheetDrawing> DrawingsOf(OfficePackage package, string part, string xml)
    {
        var list = new List<SheetDrawing>();
        foreach (var a in XmlParser.Parse(xml).Children)
            if (Drawing(package, part, a) is { } d)
            {
                d.SetSource(xml[a.Start..a.End]);
                list.Add(d);
            }
        return Seq<SheetDrawing>.Of(list);
    }

    private static SheetDrawing? Drawing(OfficePackage package, string part, XElem a)
    {
        var kind = a.Name switch { "xdr:twoCellAnchor" => AnchorKind.TwoCell, "xdr:oneCellAnchor" => AnchorKind.OneCell, "xdr:absoluteAnchor" => AnchorKind.Absolute, _ => (AnchorKind?)null };
        if (kind is null) return null;
        var from = kind == AnchorKind.Absolute ? new AnchorPoint(0, a.Child("xdr:pos")?.Long("x") ?? 0, 0, a.Child("xdr:pos")?.Long("y") ?? 0) : Point(a.Child("xdr:from"));
        var anchor = new DrawingAnchor(kind.Value, from, Point(a.Child("xdr:to")), a.Child("xdr:ext")?.Long("cx") ?? 0, a.Child("xdr:ext")?.Long("cy") ?? 0)
        {
            EditAs = a["editAs"] ?? (kind == AnchorKind.TwoCell ? "twoCell" : kind == AnchorKind.OneCell ? "oneCell" : "absolute"),
        };
        var e = a.Children.FirstOrDefault(IsObject);
        if (e is null && a.Child("mc:AlternateContent") is { } alt)
            e = alt.ChildrenNamed("mc:Choice").FirstOrDefault(c => (c["Requires"] ?? "").Split(' ').All(Namespaces.Understands))?.Children.FirstOrDefault(IsObject) ?? alt.Child("mc:Fallback")?.Children.FirstOrDefault(IsObject)
                ?? alt.ChildrenNamed("mc:Choice").FirstOrDefault()?.Children.FirstOrDefault(IsObject);
        if (e is null) return null;
        var props = e.Children.FirstOrDefault(c => c.Local.StartsWith("nv", StringComparison.Ordinal))?.Child("xdr:cNvPr");
        var type = e.Name switch { "xdr:pic" => DrawingKind.Picture, "xdr:sp" => DrawingKind.Shape, "xdr:cxnSp" => DrawingKind.Connector, "xdr:grpSp" => DrawingKind.Group, _ => DrawingKind.Other };
        string? target = null;
        if (type == DrawingKind.Picture) target = package.RelById(part, e.Child("xdr:blipFill")?.Child("a:blip")?["r:embed"])?.Target;
        else if (e.Name == "xdr:graphicFrame" && e.Path("a:graphic", "a:graphicData") is { } data && (data.Child("c:chart") ?? data.Child("cx:chart")) is { } chart)
        {
            type = DrawingKind.Chart;
            target = package.RelById(part, chart["r:id"])?.Target;
        }
        else if (e.Name == "xdr:graphicFrame" && e.Path("a:graphic", "a:graphicData")?.Children is [{ Local: "slicer" or "timeslicer" } filter]) type = filter.Local == "slicer" ? DrawingKind.Slicer : DrawingKind.Timeline;
        return new SheetDrawing(type, anchor, e)
        {
            Id = props?.Int("id") ?? 0, Name = props?["name"] ?? "", Description = props?["descr"], Hidden = props?.Bool("hidden") ?? false, Part = part, Target = target,
            Locked = a.Child("xdr:clientData")?.Bool("fLocksWithSheet") ?? true,
        };

        static bool IsObject(XElem x) => x.Name is "xdr:pic" or "xdr:sp" or "xdr:cxnSp" or "xdr:grpSp" or "xdr:graphicFrame" or "xdr:contentPart";

        static AnchorPoint Point(XElem? p) => p is null ? default : new AnchorPoint(XElem.ParseInt(p.Child("xdr:col")?.Text) ?? 0, Emu(p.Child("xdr:colOff")), XElem.ParseInt(p.Child("xdr:row")?.Text) ?? 0, Emu(p.Child("xdr:rowOff")));

        static long Emu(XElem? x) => long.TryParse(x?.Text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var v) ? v : 0;
    }
}
