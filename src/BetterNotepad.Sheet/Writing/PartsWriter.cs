using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;

namespace BetterNotepad.Sheet.Writing;

/// <summary>Writes the parts linked from a sheet: tables, notes with their shapes, conversations, drawings, and the formulas inside charts.</summary>
internal sealed partial class PartsWriter(Workbook book)
{
    private const string Main = "application/vnd.openxmlformats-officedocument.spreadsheetml.", Drawing = "application/vnd.openxmlformats-officedocument.drawing+xml", Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";

    private readonly OfficePackage _package = book.Package;

    // ───────────── tables ─────────────

    /// <summary>Gives the relationship ids of the sheet's tables in their order.</summary>
    public List<string> Tables(Worksheet s, FrameWriter filters)
    {
        var part = s.Part!;
        var ids = new List<string>();
        var kept = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < s.Tables.Count; i++)
        {
            var t = s.Tables[i];
            // a part of that name may belong to another table by now: only one linked from this sheet is this table's
            if (t.Part is null || !_package.Exists(t.Part) || kept.Contains(t.Part) || IdOf(part, t.Part) is null)
            {
                var name = book.FreshPart("xl/tables/table", ".xml");
                var fresh = t with { Part = name };
                _package.SetText(name, Table(fresh, filters), Main + "table+xml");
                fresh.SetSource(_package.ReadText(name));
                s.Tables = s.Tables.SetAt(i, t = fresh);
            }
            else if (t.SourceXml is { } known)
            {
                if (_package.ReadText(t.Part) != known) _package.SetText(t.Part, known); // undo went back over a saving
            }
            else
            {
                _package.SetText(t.Part, Table(t, filters));
                t.SetSource(_package.ReadText(t.Part));
            }
            kept.Add(t.Part!);
            ids.Add(_package.AddRel(part, "table", t.Part!));
        }
        foreach (var r in _package.RelsOf(part).Where(r => r is { Kind: "table", External: false } && !kept.Contains(r.Target)).ToArray())
        {
            _package.RemoveRel(part, r.Id);
            _package.RemovePart(r.Target);
        }
        return ids;
    }

    private static string Table(SheetTable t, FrameWriter filters)
    {
        var origin = t.OriginXml;
        var root = origin is null ? null : XmlParser.Parse(origin);
        var p = root is null ? "" : StylesWriter.Prefix(origin!, root);
        var tag = root is null ? new StartTag("table").Set("xmlns", Namespaces.X) : StartTag.Parse(origin![root.Start..root.ContentStart]);
        tag.Set("id", t.Id).Set("name", t.Name).Set("displayName", t.Name).Set("ref", t.Range.ToString()).Set("headerRowCount", t.HasHeader ? (int?)null : 0).Set("totalsRowCount", t.HasTotals ? 1 : (int?)null).Set("totalsRowShown", t.HasTotals ? (int?)null : 0);
        var sb = new StringBuilder(Head).Append(tag.Write(false));
        if (t.Filter is { } f) sb.Append(filters.Filter(f, p, tag.Write(false))).Append(FrameWriter.SortState(f, p));
        sb.Append($"<{p}tableColumns count=\"{t.Columns.Count}\">");
        var old = root?.Child("x:tableColumns")?.Children.Where(c => c["id"] is not null).GroupBy(c => c["id"]!).ToDictionary(g => g.Key, g => g.First()) ?? [];
        foreach (var c in t.Columns)
        {
            var e = old.GetValueOrDefault(StyleXml.I(c.Id));
            var ct = e is null ? new StartTag(p + "tableColumn") : StartTag.Parse(origin![e.Start..e.ContentStart]);
            ct.Set("id", c.Id).Set("name", Utf8Numbers.Escape(c.Name).Replace("\n", "_x000a_")).Set("totalsRowLabel", c.TotalsLabel).Set("totalsRowFunction", c.Totals switch
            {
                TotalsFunction.None => null, TotalsFunction.CountNumbers => "countNums", TotalsFunction.StdDev => "stdDev", _ => c.Totals.ToString().ToLowerInvariant(),
            });
            var inside = (c.Formula is null ? "" : $"<{p}calculatedColumnFormula>{XmlText.Content(c.Formula)}</{p}calculatedColumnFormula>") + (c.TotalsFormula is null ? "" : $"<{p}totalsRowFormula>{XmlText.Content(c.TotalsFormula)}</{p}totalsRowFormula>");
            sb.Append(inside.Length == 0 ? ct.Write(true) : ct.Write(false) + inside + ct.End);
        }
        sb.Append($"</{p}tableColumns>").Append(new StartTag(p + "tableStyleInfo").Set("name", t.StyleName).Set("showFirstColumn", t.FirstColumn ? 1 : 0).Set("showLastColumn", t.LastColumn ? 1 : 0).Set("showRowStripes", t.RowStripes ? 1 : 0)
            .Set("showColumnStripes", t.ColumnStripes ? 1 : 0).Write(true));
        if (root?.Child("x:extLst") is { } ext) sb.Append(origin, ext.Start, ext.End - ext.Start);
        return sb.Append(tag.End).ToString();
    }

    /// <summary>Pivot tables stay as they are but for their place.</summary>
    public void Pivots(Worksheet s)
    {
        var part = s.Part!;
        for (var i = 0; i < s.Pivots.Count; i++)
        {
            var p = s.Pivots[i];
            if (p.Part.Length > 0) book.Revive(p.Part);
            var place = p.Range with { Top = p.Range.Top + p.PageRows };
            var known = p.State is { IsValueCreated: true, Value: { } state } ? state : null;
            if (!_package.Exists(p.Part) || (known is not null && s.Pivots.IndexOf(x => string.Equals(x.Part, p.Part, StringComparison.OrdinalIgnoreCase)) < i))
            {
                if (known is null) continue;
                var name = book.FreshPart("xl/pivotTables/pivotTable", ".xml");
                _package.SetText(name, "", Main + "pivotTable+xml");
                s.Pivots = s.Pivots.SetAt(i, p = p with { Part = name });
            }
            if (known is { Table: var table })
            {
                var cache = book.PivotCachePart(table.Cache);
                var made = table.SourceXml is null;
                if (made) table.SetSource(Sheet.Pivots.PivotTableWriter.Definition(table, known.Lines, place, book.FormatId));
                var text = Placed(table.SourceXml!, place);
                if (_package.ReadText(p.Part) != text) _package.SetText(p.Part, text); // changed here, or undo went back over a saving
                foreach (var r in _package.RelsOf(p.Part).Where(r => r is { Kind: "pivotCacheDefinition", External: false } && !string.Equals(r.Target, cache, StringComparison.OrdinalIgnoreCase)).ToArray()) _package.RemoveRel(p.Part, r.Id);
                _package.AddRel(p.Part, "pivotCacheDefinition", cache);
            }
            else if (_package.ReadText(p.Part) is var xml && Placed(xml, place) is var now && now != xml) _package.SetText(p.Part, now);
            _package.AddRel(part, "pivotTable", p.Part);
        }
        foreach (var r in _package.RelsOf(part).Where(r => r is { Kind: "pivotTable", External: false } && s.Pivots.IndexOf(p => string.Equals(p.Part, r.Target, StringComparison.OrdinalIgnoreCase)) < 0 && Reading.PartsReader.Whole(_package, r.Target) is not null).ToArray()) book.Unlink(part, r);
    }

    /// <summary>The definition with the place the table is at now.</summary>
    private static string Placed(string xml, CellRange place) =>
        XmlParser.Parse(xml).Child("x:location") is not { } e || e["ref"] == place.ToString() ? xml : string.Concat(xml.AsSpan(0, e.Start), StartTag.Parse(xml[e.Start..e.ContentStart]).Set("ref", place.ToString()).Write(e.ContentStart == e.End), xml.AsSpan(e.ContentStart));

    // ───────────── notes ─────────────

    /// <summary>Writes comments, their shapes and conversations; gives the id for legacyDrawing.</summary>
    public string? Notes(Worksheet s)
    {
        var part = s.Part!;
        var comments = _package.PartByKind(part, "comments");
        // by its link, not by its kind: the pictures of a header live in a part of the same kind
        var vml = _package.RelById(part, s.NotesShapes) is { External: false, Kind: "vmlDrawing" } link && _package.Exists(link.Target) ? link.Target : null;
        Threads(s);
        if (s.Notes.Count == 0)
        {
            if (comments is not null) Drop(part, comments);
            if (vml is null) return null;
            var rest = Shapes(s, _package.ReadText(vml));
            if (rest is null)
            {
                Drop(part, vml);
                return s.NotesShapes = null;
            }
            _package.SetText(vml, rest);
            return IdOf(part, vml);
        }
        var oldXml = comments is null ? null : _package.ReadText(comments);
        var root = oldXml is null ? null : XmlParser.Parse(oldXml);
        var p = root is null ? "" : StylesWriter.Prefix(oldXml!, root);
        var authors = (root?.Child("x:authors")?.ChildrenNamed("x:author") ?? []).Select(a => a.Text).ToList();
        var body = new StringBuilder();
        var fresh = new List<(CellNote Note, string Xml)>();
        foreach (var n in ((IEnumerable<CellNote>)s.Notes).OrderBy(n => n.Cell))
        {
            var id = authors.IndexOf(n.Author);
            if (id < 0)
            {
                authors.Add(n.Author);
                id = authors.Count - 1;
            }
            string xml;
            if (n.SourceXml is { } same && root is not null) xml = same;
            else
            {
                var tag = n.OriginXml is { } o && root is not null ? StartTag.Parse(o).For(oldXml!) : new StartTag(p + "comment");
                tag.Set("ref", n.Cell.ToString()).Set("authorId", id);
                // Excel finds the conversation by this
                if (n.IsConversation) tag.Set("shapeId", "0").Set("xr:uid", oldXml is null || oldXml[..root!.ContentStart].Contains("xmlns:xr=", StringComparison.Ordinal) ? n.Author[3..] : null);
                xml = tag.Write(false) + $"<{p}text>{(n.Text.Runs is { Count: 1 } runs && runs[0].Font is null ? StyleXml.T(p, runs[0].Text) : StyleXml.Rich(p, n.Text))}</{p}text>" + tag.End;
                fresh.Add((n, xml));
            }
            body.Append(xml);
        }
        foreach (var (n, xml) in fresh) n.SetSource(xml);
        var start = root is null ? $"<comments xmlns=\"{Namespaces.X}\" xmlns:mc=\"{Namespaces.Mc}\" mc:Ignorable=\"xr\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\">" : oldXml![root.Start..root.ContentStart];
        comments ??= book.FreshPart("xl/comments", ".xml");
        _package.SetText(comments, $"{Head}{start}<{p}authors>{string.Concat(authors.Select(a => $"<{p}author>{XmlText.Content(a)}</{p}author>"))}</{p}authors><{p}commentList>{body}</{p}commentList></{p}comments>", Main + "comments+xml");
        _package.AddRel(part, "comments", comments);
        var shapes = Shapes(s, vml is null ? null : _package.ReadText(vml))!;
        vml ??= book.FreshPart("xl/drawings/vmlDrawing", ".vml");
        _package.SetText(vml, shapes, "application/vnd.openxmlformats-officedocument.vmlDrawing");
        return s.NotesShapes = _package.AddRel(part, "vmlDrawing", vml);
    }

    private string? IdOf(string part, string target) => _package.RelsOf(part).FirstOrDefault(r => string.Equals(r.Target, target, StringComparison.OrdinalIgnoreCase))?.Id;

    private void Drop(string part, string target)
    {
        if (IdOf(part, target) is { } id) _package.RemoveRel(part, id);
        _package.RemovePart(target);
    }

    /// <summary>The VML part with one box per note; null when nothing would be in it.</summary>
    private static string? Shapes(Worksheet s, string? old)
    {
        var wanted = ((IEnumerable<CellNote>)s.Notes).GroupBy(n => n.Cell).ToDictionary(g => g.Key, g => g.First());
        XElem? root = null;
        if (old is not null)
            try
            {
                root = XmlParser.Parse(old);
            }
            catch (InvalidDataException) { }
        var sb = new StringBuilder();
        var others = false;
        var max = 1024;
        if (root is null)
            sb.Append("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>"
                + "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>");
        else
        {
            sb.Append(old, 0, root.ContentStart);
            foreach (var e in root.Children)
            {
                if (e.Name == "v:shape" && Number().Match(e["id"] ?? "") is { Success: true } m && int.TryParse(m.Value, out var id)) max = Math.Max(max, id);
                if (e.Name != "v:shape" || e.Child("xvml:ClientData") is not { } data || data["ObjectType"] != "Note")
                {
                    others |= e.Name is "v:shape" or "v:group" or "v:rect";
                    sb.Append(old, e.Start, e.End - e.Start);
                    continue;
                }
                if (XElem.ParseInt(data.Child("xvml:Row")?.Text.Trim()) is not { } row || XElem.ParseInt(data.Child("xvml:Column")?.Text.Trim()) is not { } column || !wanted.TryGetValue(new CellRef(row, column), out var note)) continue;
                // the box of a note that is still there
                var known = (data.Child("xvml:Anchor")?.Text ?? "").Split(',').Select(x => XElem.ParseInt(x.Trim()) ?? 0).ToArray();
                if (note.Anchor.Count == 8 && !note.Anchor.Span.SequenceEqual(known) || (data.Child("xvml:Visible") is not null) != note.Visible) continue; // made anew below
                wanted.Remove(note.Cell);
                sb.Append(old, e.Start, e.End - e.Start);
            }
        }
        foreach (var n in wanted.Values.OrderBy(n => n.Cell)) sb.Append(Box(s, n, ++max));
        if (s.Notes.Count == 0 && !others) return null;
        return sb.Append(root is null ? "</xml>" : old![root.ContentEnd..]).ToString();
    }

    [GeneratedRegex(@"\d+$")]
    private static partial Regex Number();

    private static string Box(Worksheet s, CellNote n, int id)
    {
        var a = n.Anchor.Count == 8 ? n.Anchor.Span.ToArray() : DefaultAnchor(s, n);
        return $"<v:shape id=\"_x0000_s{id}\" type=\"#_x0000_t202\" style='position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:{id - 1024};visibility:{(n.Visible ? "visible" : "hidden")}' fillcolor=\"#ffffe1\" o:insetmode=\"auto\">"
            + "<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox><x:ClientData ObjectType=\"Note\">"
            + $"<x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{string.Join(", ", a)}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{n.Cell.Row}</x:Row><x:Column>{n.Cell.Column}</x:Column>{(n.Visible ? "<x:Visible/>" : "")}</x:ClientData></v:shape>";
    }

    /// <summary>Right of the cell, a bit above, as large as Excel makes a new note.</summary>
    private static int[] DefaultAnchor(Worksheet s, CellNote n)
    {
        int left = s.ColumnLeft(Math.Min(n.Cell.Column + 1, CellRef.MaxColumns - 1)) + 15;
        var top = Math.Max(0, s.RowTop(n.Cell.Row) - 10);
        int right = left + 144, c1 = s.ColumnAt(left), c2 = s.ColumnAt(right), r1 = s.RowAt(top), r2 = s.RowAt(top + 79);
        return [c1, left - s.ColumnLeft(c1), r1, (int)(top - s.RowTop(r1)), c2, right - s.ColumnLeft(c2), r2, (int)(top + 79 - s.RowTop(r2))];
    }

    private const string Conversations = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

    /// <summary>The conversations of a sheet are one part. What is still as it was keeps its XML, but for the cell it is at now.</summary>
    private void Threads(Worksheet s)
    {
        var target = _package.PartByKind(s.Part!, "threadedComment");
        if (s.Comments.Count == 0)
        {
            if (target is not null) Drop(s.Part!, target);
            return;
        }
        string head = $"{Head}<ThreadedComments xmlns=\"{Conversations}\" xmlns:x=\"{Namespaces.X}\">", tail = "</ThreadedComments>", p = "";
        if (target is not null)
        {
            var old = _package.ReadText(target);
            var root = XmlParser.Parse(old);
            (head, tail, p) = (old[..root.ContentStart], old[root.ContentEnd..], StylesWriter.Prefix(old, root));
            if (root.ContentEnd == root.End) (head, tail) = (old[..root.Start] + StartTag.Parse(old[root.Start..root.ContentStart]).Write(false), $"</{p}ThreadedComments>" + old[root.End..]);
        }
        else
        {
            target = book.FreshPart("xl/threadedComments/threadedComment", ".xml");
            _package.SetPart(target, [], "application/vnd.ms-excel.threadedcomments+xml");
            _package.AddRel(s.Part!, "threadedComment", target);
        }
        var body = new StringBuilder();
        foreach (var c in s.Comments)
        {
            if (c.SourceXml is null) c.SetSource(Comment(c, p));
            body.Append(c.SourceXml);
        }
        _package.SetText(target, head + body + tail);
    }

    private string Comment(ThreadedComment c, string p)
    {
        var tag = new StartTag(p + "threadedComment");
        var inside = $"<{p}text>{XmlText.Content(c.Text)}</{p}text>";
        if (c.OriginXml is { } xml)
        {
            var e = XmlParser.Parse(xml);
            tag = StartTag.Parse(xml[..e.ContentStart]);
            // people named in a text are named by their place in it: they only stay when the text does
            if (e.ContentEnd > e.ContentStart && e.Children.FirstOrDefault(x => x.Local == "text")?.Text == c.Text) inside = xml[e.ContentStart..e.ContentEnd];
        }
        else tag.Set("ref", "").Set("dT", (c.Time ?? DateTime.UtcNow).ToString("yyyy-MM-dd'T'HH:mm:ss.ff", CultureInfo.InvariantCulture)).Set("personId", Person(c.Author));
        return tag.Set("ref", c.Cell.ToString()).Set("id", c.Id).Set("parentId", c.ParentId).Flag("done", c.Done).Write(false) + inside + tag.End;
    }

    /// <summary>The number of a person in the workbook's list; somebody new is added with nothing but the name.</summary>
    private string Person(string name)
    {
        var part = _package.PartByKind(book.MainPart, "person");
        var xml = part is null ? $"{Head}<personList xmlns=\"{Conversations}\" xmlns:x=\"{Namespaces.X}\"></personList>" : _package.ReadText(part);
        var root = XmlParser.Parse(xml);
        foreach (var e in root.Children)
            if (e.Local == "person" && e["displayName"] == name && e["id"] is { } known) return known;
        var p = StylesWriter.Prefix(xml, root);
        var id = Guid.NewGuid().ToString("B").ToUpperInvariant();
        var person = new StartTag(p + "person").Set("displayName", name).Set("id", id).Set("userId", name).Set("providerId", "None").Write(true);
        xml = root.ContentEnd == root.End ? xml[..root.Start] + StartTag.Parse(xml[root.Start..root.ContentStart]).Write(false) + person + $"</{p}personList>" + xml[root.End..] : xml.Insert(root.ContentEnd, person);
        part ??= book.FreshPart("xl/persons/person", ".xml");
        _package.SetText(part, xml, "application/vnd.ms-excel.person+xml");
        _package.AddRel(book.MainPart, "person", part);
        return id;
    }

    // ───────────── drawings ─────────────

    /// <summary>Writes the drawing part of a sheet; gives its relationship id, null when nothing is on the sheet.</summary>
    public string? Drawings(Worksheet s)
    {
        var part = s.Part!;
        var drawing = _package.PartByKind(part, "drawing");
        if (s.Drawings.Count == 0 && drawing is null) return null;
        var old = drawing is null ? null : _package.ReadText(drawing);
        var root = old is null ? null : XmlParser.Parse(old);
        drawing ??= book.FreshPart("xl/drawings/drawing", ".xml");
        if (old is null) _package.SetText(drawing, "", Drawing);
        var sb = new StringBuilder(root is null ? $"{Head}<xdr:wsDr xmlns:xdr=\"{Namespaces.Xdr}\" xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\">" : old![..root.ContentStart]);
        var written = new List<(SheetDrawing Item, string Xml)>();
        foreach (var d in s.Drawings)
        {
            var xml = d.Part is not null && string.Equals(d.Part, drawing, StringComparison.OrdinalIgnoreCase) && d.SourceXml is { } same ? same : Anchor(d, drawing);
            sb.Append(xml);
            written.Add((d, xml));
        }
        sb.Append(root is null ? "</xdr:wsDr>" : old![root.ContentEnd..]);
        var text = sb.ToString();
        _package.SetText(drawing, text, Drawing);
        // the items now stand in this part: read back what was made or changed
        var parsed = PartsReader.DrawingsOf(_package, drawing, text);
        if (parsed.Count == s.Drawings.Count) s.Drawings = Seq<SheetDrawing>.Of(((IEnumerable<SheetDrawing>)s.Drawings).Select((d, i) => d.SourceXml is not null && d.Part == drawing ? d : parsed[i]));
        // what nobody shows any more leaves the file (and may come back by undo)
        foreach (var r in _package.RelsOf(drawing).Where(r => !r.External && !text.Contains('"' + r.Id + '"')).ToArray()) book.Unlink(drawing, r);
        return _package.AddRel(part, "drawing", drawing);
    }

    private IReadOnlyList<Relationship> RelsOf(string part) => _package.Exists(part) ? _package.RelsOf(part) : book.Attic.TryGetValue(part, out var s) ? s.Rels : [];

    [GeneratedRegex("""\b(\w+:(?:embed|id|link|pict|dm|lo|qs|cs))="([^"]*)["]""")]
    private static partial Regex RelIds();

    private string Anchor(SheetDrawing d, string drawing)
    {
        var xml = d.OriginXml ?? "";
        if (d.Part is { } from && !string.Equals(from, drawing, StringComparison.OrdinalIgnoreCase)) xml = Adopt(xml, from, drawing);
        // everything inside the anchor but its corners
        var source = d.Part is null ? null : _package.Exists(d.Part) ? _package.ReadText(d.Part) : book.Attic.TryGetValue(d.Part, out var gone) ? Encoding.UTF8.GetString(gone.Data) : null;
        var root = source is not null ? Wrapper(source) : $"<w xmlns:xdr=\"{Namespaces.Xdr}\" xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:mc=\"{Namespaces.Mc}\">";
        var full = root + xml + "</" + root[1..root.IndexOfAny([' ', '>'])] + ">";
        var e = XmlParser.Parse(full).Children[0];
        var content = string.Concat(e.Children.Where(c => c.Name is not ("xdr:from" or "xdr:to" or "xdr:ext" or "xdr:pos")).Select(c => full[c.Start..c.End]));
        if (d.Description is not null || e.Descendant("xdr:cNvPr")?["descr"] is not null) content = CNvPr().Replace(content, m => StartTag.Parse(m.Value).Set("descr", d.Description).Write(m.Value.EndsWith("/>", StringComparison.Ordinal)), 1);
        return AnchorXml(d.Anchor, content);
    }

    /// <summary>An anchor element around an object (with its clientData).</summary>
    public static string AnchorXml(DrawingAnchor a, string content)
    {
        var name = a.Kind switch { AnchorKind.TwoCell => "xdr:twoCellAnchor", AnchorKind.OneCell => "xdr:oneCellAnchor", _ => "xdr:absoluteAnchor" };
        var tag = new StartTag(name);
        if (a.Kind == AnchorKind.TwoCell && a.EditAs != "twoCell") tag.Set("editAs", a.EditAs);
        string Point(string n, AnchorPoint p) => $"<xdr:{n}><xdr:col>{p.Column}</xdr:col><xdr:colOff>{p.X.ToString(CultureInfo.InvariantCulture)}</xdr:colOff><xdr:row>{p.Row}</xdr:row><xdr:rowOff>{p.Y.ToString(CultureInfo.InvariantCulture)}</xdr:rowOff></xdr:{n}>";
        var size = $"<xdr:ext cx=\"{a.Width}\" cy=\"{a.Height}\"/>";
        var corners = a.Kind switch { AnchorKind.TwoCell => Point("from", a.From) + Point("to", a.To), AnchorKind.OneCell => Point("from", a.From) + size, _ => $"<xdr:pos x=\"{a.From.X}\" y=\"{a.From.Y}\"/>{size}" };
        return tag.Write(false) + corners + content + tag.End;
    }

    [GeneratedRegex("<xdr:cNvPr[^>]*>")]
    private static partial Regex CNvPr();

    /// <summary>The start tag of a part's root as an element to parse pieces of it in.</summary>
    private static string Wrapper(string xml)
    {
        var root = XmlParser.Parse(xml);
        return root.ContentStart == root.End ? xml[root.Start..(root.End - 2)] + ">" : xml[root.Start..root.ContentStart];
    }

    /// <summary>An anchor of another drawing part (a copied sheet): what it links is linked here too, charts are copied.</summary>
    private string Adopt(string xml, string from, string to)
    {
        var map = new Dictionary<string, string>();
        return RelIds().Replace(xml, m =>
        {
            var id = m.Groups[2].Value;
            if (!map.TryGetValue(id, out var now))
            {
                if (RelsOf(from).FirstOrDefault(x => x.Id == id) is not { } r) return m.Value;
                now = map[id] = r.External ? _package.AddRel(to, r.Kind, r.Target, true) : _package.AddRel(to, r.Kind, Copied(r));
            }
            return $"{m.Groups[1].Value}=\"{now}\"";
        });
    }

    /// <summary>Pictures are shared by all that show them, other parts are copied.</summary>
    private string Copied(Relationship r)
    {
        if (r.Kind != "image") return CopyPart(r.Target);
        if (!_package.Exists(r.Target) && book.Attic.TryGetValue(r.Target, out var s)) _package.SetPart(r.Target, s.Data, s.ContentType);
        return r.Target;
    }

    private string CopyPart(string part)
    {
        var dot = part.LastIndexOf('.');
        var stem = part[..dot].TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
        var copy = book.FreshPart(stem, part[dot..]);
        var stashed = _package.Exists(part) ? null : book.Attic.GetValueOrDefault(part);
        _package.SetPart(copy, stashed?.Data ?? _package.ReadBytes(part), stashed?.ContentType ?? _package.ContentTypeOf(part));
        if (book.ChartOrigins.TryGetValue(part, out var origin)) book.ChartOrigins[copy] = origin;
        if (RelsOf(part).Count == 0) return copy;
        var xml = _package.ReadText(copy);
        foreach (var r in RelsOf(part).ToArray())
        {
            var id = r.External ? _package.AddRel(copy, r.Kind, r.Target, true) : _package.AddRel(copy, r.Kind, Copied(r));
            xml = xml.Replace($"\"{r.Id}\"", $"\"\u0001{id}\"");
        }
        _package.SetText(copy, xml.Replace("\u0001", ""));
        return copy;
    }

    // ───────────── charts ─────────────

    /// <summary>Formulas in charts and the sources of pivot tables follow inserted rows and renamed sheets.</summary>
    public void Charts()
    {
        foreach (var part in _package.PartNames.Where(p => Workbook.IsChart(p) || Workbook.IsPivotSource(p)).ToArray())
            if (book.ChartXml(part) is var now && now != _package.ReadText(part)) _package.SetText(part, now);
    }
}
