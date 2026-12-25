using System.Text.RegularExpressions;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Changing the XML of pictures and shapes: only what was asked for changes, files stay whole, undo brings everything back.</summary>
public sealed class ObjectEditTests
{
    private const string Head = "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\""
        + " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">", Tail = "</xdr:wsDr>";

    private static ObjectEditor Shape(string properties, string style = "") =>
        new(Head + "<xdr:sp macro=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"x\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>"
            + properties + "</xdr:spPr>" + style + "</xdr:sp>" + Tail);

    private const string Frame = "<a:xfrm><a:off x=\"1\" y=\"2\"/><a:ext cx=\"952500\" cy=\"476250\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";

    private static string Properties(ObjectEditor e) => Regex.Match(e.Xml, "<xdr:spPr>(.*?)</xdr:spPr>").Groups[1].Value;

    [Fact]
    public void FillAndOutlineGoWhereTheSchemaWantsThem()
    {
        var e = Shape(Frame + "<a:effectLst/>").SetFill(new ObjectColor(new Rgba(0xFFFF0000)));
        Assert.Equal(Frame + "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:effectLst/>", Properties(e));
        e = e.SetFill(new ObjectColor(Rgba.Black, "accent2", 0.4));
        Assert.Equal(Frame + "<a:solidFill><a:schemeClr val=\"accent2\"><a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/></a:schemeClr></a:solidFill><a:effectLst/>", Properties(e));
        e = e.SetFill(default).SetLine(new ObjectColor(new Rgba(0xFF00B050)), 2.25, "sysDash");
        Assert.Equal(Frame + "<a:noFill/><a:ln w=\"28575\"><a:solidFill><a:srgbClr val=\"00B050\"/></a:solidFill><a:prstDash val=\"sysDash\"/></a:ln><a:effectLst/>", Properties(e));
        // only the width: color and dash stay
        Assert.Contains("<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"00B050\"/></a:solidFill><a:prstDash val=\"sysDash\"/></a:ln>", e.SetLine(width: 1).Xml);
        // arrow heads and joins are not lost
        var arrow = Shape(Frame + "<a:ln w=\"9525\" cap=\"rnd\"><a:round/><a:tailEnd type=\"triangle\"/></a:ln>").SetLine(new ObjectColor(new Rgba(0xFF0000FF)));
        Assert.Contains("<a:ln w=\"9525\" cap=\"rnd\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill><a:round/><a:tailEnd type=\"triangle\"/></a:ln>", arrow.Xml);
        // a width on an object without a line makes one; with a style the style goes on giving the color
        Assert.Contains("<a:ln w=\"25400\"><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill></a:ln>", Shape(Frame).SetLine(width: 2).Xml);
        Assert.Contains("<a:ln w=\"25400\"></a:ln>", Shape(Frame, "<xdr:style/>").SetLine(width: 2).Xml);
    }

    [Fact]
    public void TurningAndMirroring()
    {
        var e = Shape(Frame).SetRotation(90);
        Assert.Contains("<a:xfrm rot=\"5400000\"><a:off x=\"1\" y=\"2\"/><a:ext cx=\"952500\" cy=\"476250\"/></a:xfrm>", e.Xml);
        Assert.Equal(270, e.SetRotation(e.State.Rotation + 180).State.Rotation);
        Assert.DoesNotContain("rot=", e.SetRotation(360).Xml);
        // seen from the front, a mirrored object leans to the other side
        var leaning = Shape(Frame).SetRotation(30).Flip(vertical: false);
        Assert.Equal((330.0, true, false), (leaning.State.Rotation, leaning.State.FlipH, leaning.State.FlipV));
        Assert.Equal(Shape(Frame).SetRotation(30).Xml, leaning.Flip(vertical: false).Xml);
        // a box of 50 × 100 pixels is this object of 100 × 50 lying on its side
        Assert.True(e.State.LiesIn(50, 100));
        Assert.False(e.State.LiesIn(100, 50));
        Assert.False(Shape(Frame).State.LiesIn(50, 100));
    }

    [Fact]
    public void LocksKeepTheOthers()
    {
        var e = Shape(Frame);
        Assert.False(e.State.Locked);
        Assert.Contains("<xdr:cNvSpPr><a:spLocks noChangeAspect=\"1\"/></xdr:cNvSpPr>", e.SetLock(true).Xml);
        Assert.True(e.SetLock(true).State.Locked);
        Assert.Same(e, e.SetLock(false));
        var picture = new ObjectEditor(Head + "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"x\"/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\" noChangeArrowheads=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>"
            + "<xdr:blipFill><a:blip/><a:stretch/></xdr:blipFill><xdr:spPr>"
            + Frame + "</xdr:spPr></xdr:pic>" + Tail);
        Assert.Contains("<a:picLocks noChangeArrowheads=\"1\"/>", picture.SetLock(false).Xml);
        var cropped = picture.SetCrop(0.1, 0, 0.25, 0);
        Assert.Contains("<a:blip/><a:srcRect l=\"10000\" r=\"25000\"/><a:stretch/>", cropped.Xml);
        Assert.Equal(picture.Xml, cropped.SetCrop(0, 0, 0, 0).Xml);
    }

    [Fact]
    public void AGroupIsChangedInAllItsParts()
    {
        const string one = "<xdr:sp macro=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"3\" name=\"a\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>" + Frame + "</xdr:spPr></xdr:sp>";
        var e = new ObjectEditor(Head + "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"2\" name=\"g\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>"
            + "<xdr:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"10\" cy=\"10\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"10\" cy=\"10\"/></a:xfrm></xdr:grpSpPr>"
            + one + one + "</xdr:grpSp>" + Tail).SetFill(new ObjectColor(new Rgba(0xFFFF0000)));
        Assert.Equal(2, Regex.Count(e.Xml, "srgbClr val=\"FF0000\""));
        // turned as one, and what is inside keeps its own system of places
        Assert.Contains("<xdr:grpSpPr><a:xfrm rot=\"2700000\"><a:off x=\"0\" y=\"0\"/>"
            + "<a:ext cx=\"10\" cy=\"10\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"10\" cy=\"10\"/></a:xfrm></xdr:grpSpPr>", e.SetRotation(45).Xml);
    }

    private static byte[] Saved(Workbook book)
    {
        using var ms = new MemoryStream();
        book.SaveTo(ms);
        return ms.ToArray();
    }

    [Fact]
    public void ChangedObjectsAreSavedAndUndone() => GridHarness.OnUi(() =>
    {
        if (GridHarness.Corpus is not { } corpus || Path.Combine(corpus, "xlsx", "10-pictures-shapes.xlsx") is var path && !File.Exists(path)) return;
        using var book = Workbook.Open(OfficePackage.Open(File.ReadAllBytes(path)), SheetCulture.Polish);
        book.LoadAllAsync().GetAwaiter().GetResult();
        var sheet = book.Sheets.First(s => s.Drawings.Count > 0 && s.Drawings[0].Kind == DrawingKind.Picture);
        var before = sheet.Drawings.ToArray();
        var target = before[0].Target!;

        var turned = book.Editor.ChangeObject(sheet, before[0], e => e.SetRotation(90).SetLine(new ObjectColor(new Rgba(0xFFFF0000)), 3));
        Assert.Same(turned, sheet.Drawings[0]);
        Assert.Equal((90.0, before[0].Name, before[0].Anchor, target), (ObjectEditor.StateOf(turned.Element!).Rotation, turned.Name, turned.Anchor, turned.Target));
        Assert.True(book.Package.Exists(turned.Target!));
        // nothing to change: no step for undo, the same object
        Assert.Same(turned, book.Editor.ChangeObject(sheet, turned, static e => e));

        byte[] png = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 1, 2, 3];
        var other = book.Editor.ReplacePicture(sheet, before[1], png, "png");
        Assert.Equal(png, book.Package.ReadBytes(other.Target!));

        using (var again = Workbook.Open(OfficePackage.Open(Saved(book)), SheetCulture.Polish))
        {
            again.LoadAllAsync().GetAwaiter().GetResult();
            var d = again.Sheet(sheet.Name)!.Drawings;
            Assert.Equal(before.Length, d.Count);
            Assert.Equal(90, ObjectEditor.StateOf(d[0].Element!).Rotation);
            Assert.Equal(book.Package.ReadBytes(target), again.Package.ReadBytes(d[0].Target!));
            Assert.Equal(png, again.Package.ReadBytes(d[1].Target!));
            for (var i = 2; i < before.Length; i++) Assert.Equal(before[i].OriginXml, d[i].OriginXml); // the others to the letter
        }

        while (book.Editor.CanUndo) book.Editor.Undo();
        Assert.Equal(before.Select(d => d.OriginXml), sheet.Drawings.Select(d => d.OriginXml));
        Assert.True(book.Package.Exists(sheet.Drawings[1].Target!));
        using (var again = Workbook.Open(OfficePackage.Open(Saved(book)), SheetCulture.Polish))
        {
            again.LoadAllAsync().GetAwaiter().GetResult();
            Assert.Equal(before.Select(d => d.OriginXml), again.Sheet(sheet.Name)!.Drawings.Select(d => d.OriginXml));
        }
        while (book.Editor.CanRedo) book.Editor.Redo();
        Assert.Equal(png, book.Package.ReadBytes(sheet.Drawings[1].Target!));
    });

    [Fact]
    public void OneStepInTheOrderPassesOnlyWhatOverlaps() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        for (var i = 0; i < 4; i++) h.View.InsertShape("rect");
        string Order() => string.Join(",", h.Sheet.Drawings.Select(d => d.Id));
        var ids = h.Sheet.Drawings.Select(d => d.Id).ToArray();
        // the second one does not touch the others
        h.Book.Editor.StepDrawing(h.Sheet, h.Sheet.Drawings[0], front: true, (a, b) => b.Id != ids[1]);
        Assert.Equal($"{ids[1]},{ids[2]},{ids[0]},{ids[3]}", Order());
        h.Book.Editor.StepDrawing(h.Sheet, h.Sheet.Drawings[3], front: true, (_, _) => true);
        Assert.Equal($"{ids[1]},{ids[2]},{ids[0]},{ids[3]}", Order());
    });
}
