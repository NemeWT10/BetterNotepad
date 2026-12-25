using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet;

/// <summary>Changed objects between two savings: like new ones they stand in a drawing part of their own until the file is written.</summary>
public sealed partial class Workbook
{
    /// <summary>
    /// An object with changed XML or another place; the same one when nothing changed. <paramref name="change"/> gets the part the
    /// object will stand in, for new links, and the object. The links it has go on under their ids.
    /// </summary>
    internal SheetDrawing ChangedObject(SheetDrawing d, DrawingAnchor anchor, Func<string, ObjectEditor, ObjectEditor> change)
    {
        var (part, before) = InDrawing(d, anchor);
        var owner = FreshPart("xl/drawings/drawing", ".xml");
        Package.SetText(owner, "", "application/vnd.openxmlformats-officedocument.drawing+xml");
        _loose.Add(owner);
        foreach (var r in Package.RelsOf(part).ToArray())
            if (d.OriginXml!.Contains('"' + r.Id + '"')) Package.RestoreRel(owner, r);
        var after = change(owner, new ObjectEditor(before)).Xml;
        if (after == before && anchor == d.Anchor)
        {
            _loose.Remove(owner);
            Package.RemovePart(owner);
            return d;
        }
        var text = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + after;
        Package.SetText(owner, text);
        var made = PartsReader.DrawingsOf(Package, owner, text) is { Count: 1 } list ? list[0] : throw new ArgumentException("The XML is no drawing object.");
        // a description given since the file was read is not in its XML yet
        return made.Description == d.Description ? made : made with { Description = d.Description };
    }

    /// <summary>A picture as it would be without its crop, turning and outline, for showing all of it while it is cropped.</summary>
    internal XElem? WholePicture(SheetDrawing d) =>
        d.OriginXml is null || d.Part is null ? null : new ObjectEditor(InDrawing(d, d.Anchor).Xml).SetCrop(0, 0, 0, 0).SetRotation(0).SetLine(default(ObjectColor)).Object;

    /// <summary>An object of the sheet to look at and to try changes on; its links are in <see cref="SheetDrawing.Part"/>.</summary>
    internal ObjectEditor? ObjectOf(SheetDrawing d) => d.OriginXml is null || d.Part is null ? null : new ObjectEditor(InDrawing(d, d.Anchor).Xml);

    /// <summary>A part that stood for one object between two letters typed: nothing can come back to it.</summary>
    internal void DropLoose(string part)
    {
        if (_loose.Remove(part)) Package.RemovePart(part);
    }

    /// <summary>The workbook is being written in the background: an edit would have to wait.</summary>
    internal bool IsWriting => !_writing.IsCompleted;

    /// <summary>The XML of a drawing part that holds only this object; and the part its links are in.</summary>
    private (string Part, string Xml) InDrawing(SheetDrawing d, DrawingAnchor anchor)
    {
        if (d.OriginXml is not { } xml || d.Part is not { } part) throw new SheetEditException(EditError.NothingToDo);
        Revive(part);
        // the declarations of the part it comes from: other programs use prefixes of their own
        var source = Package.ReadText(part);
        var root = XmlParser.Parse(source);
        var open = root.ContentStart == root.End ? source[root.Start..(root.End - 2)] + ">" : source[root.Start..root.ContentStart];
        var full = open + xml + "</" + open[1..open.IndexOfAny([' ', '>', '\r', '\n', '\t'])] + ">";
        var element = XmlParser.Parse(full).Children[0];
        var content = string.Concat(element.Children.Where(static c => c.Name is not ("xdr:from" or "xdr:to" or "xdr:ext" or "xdr:pos")).Select(c => full[c.Start..c.End]));
        return (part, open + PartsWriter.AnchorXml(anchor, content) + full[element.End..]);
    }
}
