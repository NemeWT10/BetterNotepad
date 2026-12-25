using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Writing in text boxes and shapes the way a user does it: clicks, keys, ribbon, undo, saving.</summary>
public sealed class ShapeTextTests
{
    private static void With(Action<ViewHarness, IRibbonCommands> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h, SheetCommands.Connect(h.View));
    });

    /// <summary>Typing without the keyboard focus a test window has not got.</summary>
    private static void Type(ViewHarness h, string text)
    {
        foreach (var part in text.Split('\n').Select((x, i) => (x, i)))
        {
            if (part.i > 0) h.Key(Key.Enter);
            foreach (var c in part.x) h.View.TypeLetters(c.ToString());
        }
    }

    private static SheetDrawing Shape(ViewHarness h) => h.Sheet.Drawings[^1];

    private static string Plain(SheetDrawing d) => string.Join("|", d.Element!.Descendants().Where(e => e.Name == "a:p").Select(p =>
        string.Concat(p.Children.Select(c => c.Name == "a:br" ? "/" : c.Child("a:t")?.Text ?? ""))));

    private static ViewHarness Box(ViewHarness h, IRibbonCommands r)
    {
        h.Select("C4");
        r.Execute("sheet.textbox", null);
        return h;
    }

    private static Point At(ViewHarness h, double x, double y)
    {
        h.View.UpdateLayout();
        var f = h.View.Surface.FrameOf(h.View.Info?.Drawing ?? Shape(h));
        var p = new RotateTransform(f.Angle, f.Center.X, f.Center.Y).Transform(new Point(f.Box.X + f.Box.Width * x, f.Box.Y + f.Box.Height * y));
        var l = h.View.Surface.Layout;
        return new Point(p.X + l.MainColumns.Start - l.MainColumns.Scroll, p.Y + l.MainRows.Start - l.MainRows.Scroll);
    }

    [Fact]
    public void ANewTextBoxStartsWithTheCaretInside() => With((h, r) =>
    {
        Box(h, r);
        Assert.True(h.View.IsWriting);
        Type(h, "Zażółć\ngęślą jaźń");
        h.View.CommitEdit();
        Assert.Equal("Zażółć|gęślą jaźń", Plain(Shape(h)));
        Assert.True(h.View.IsWriting);
        // Esc first goes back to the box, then to the cells
        h.Key(Key.Escape);
        Assert.False(h.View.IsWriting);
        Assert.NotNull(h.View.Info!.Drawing);
        h.Key(Key.Escape);
        Assert.Null(h.View.Info!.Drawing);
        Assert.Empty(h.Messages);
        Assert.Empty(h.Dialogs);
    });

    [Fact]
    public void ClicksPutTheCaretIntoTheTextAndTheEdgeSelectsTheBox() => With((h, r) =>
    {
        Type(Box(h, r), "abc def");
        h.View.Click(At(h, 0.5, 0)); // the upper edge
        Assert.False(h.View.IsWriting);
        Assert.NotNull(h.View.Info!.Drawing);
        h.View.Click(At(h, 1.5, 1.5));
        Assert.Null(h.View.Info!.Drawing);
        // one click inside, at the left of the first letter
        h.View.Click(At(h, 0.06, 0.2));
        Assert.True(h.View.IsWriting);
        Assert.Equal(new TextSpot(0, 0), h.View.TextEditor!.Caret);
        Type(h, "X");
        h.View.Click(At(h, 0.1, 0.2), clicks: 2);
        Assert.Equal((0, 4), (h.View.TextEditor.From.Offset, h.View.TextEditor.To.Offset)); // a word
        // dragging selects
        h.View.DragMouse(At(h, 0.05, 0.2), At(h, 0.9, 0.2));
        Assert.Equal((0, 8), (h.View.TextEditor.From.Offset, h.View.TextEditor.To.Offset));
        // over the text the mouse is a text cursor, at the edge it moves the box
        Assert.Same(Cursors.IBeam, h.View.CursorAt(At(h, 0.3, 0.5)));
        // a click beside the box: done, and what was typed is there
        h.View.Click(At(h, 1.5, 1.5));
        Assert.False(h.View.IsWriting);
        Assert.Equal("Xabc def", Plain(Shape(h)));
    });

    [Fact]
    public void ATextBoxIsMovedSizedTurnedPaintedAndDeleted() => With((h, r) =>
    {
        Type(Box(h, r), "abc");
        var f = h.View.Surface.FrameOf(Shape(h));
        // by its edge, a little inside and a little outside, also straight from writing
        h.View.DragMouse(At(h, 0.25, 0) + new Vector(0, 2), At(h, 0.25, 0) + new Vector(42, 32));
        Assert.False(h.View.IsWriting);
        var moved = h.View.Surface.FrameOf(Shape(h));
        Assert.Equal((f.Box.X + 42, f.Box.Y + 30, f.Box.Size), (moved.Box.X, moved.Box.Y, moved.Box.Size));
        Assert.Same(Cursors.SizeAll, h.View.CursorAt(At(h, 0.25, 1) + new Vector(0, 3)));
        h.View.DragMouse(At(h, 0.25, 1) + new Vector(0, 3), At(h, 0.25, 1) + new Vector(0, -17));
        Assert.Equal(moved.Box.Y - 20, h.View.Surface.FrameOf(Shape(h)).Box.Y);
        h.View.DragMouse(At(h, 1, 1), At(h, 1, 1) + new Vector(60, 40));
        Assert.Equal(new Size(f.Box.Width + 60, f.Box.Height + 40), h.View.Surface.FrameOf(Shape(h)).Box.Size);
        r.Execute("sheet.object.rotate.right", null);
        r.Execute("sheet.object.fill", new RibbonColor(new Rgba(0xFFFFFF00)));
        r.Execute("sheet.object.outline", new RibbonColor(new Rgba(0xFF0000FF)));
        r.Execute("sheet.object.outline.width", 3.0);
        // turned, it is still written in where it is
        h.View.Click(At(h, 0.01, 0.12));
        Assert.False(h.View.IsWriting);
        h.View.Click(At(h, 0.9, 0.15));
        Assert.Equal(new TextSpot(0, 3), h.View.TextEditor!.Caret);
        Type(h, "d");
        h.Key(Key.Escape);
        Assert.Equal("abcd", Plain(Shape(h)));
        Assert.Equal(h.View.ObjectSize!.Value.Width * 72 / 2.54, (double)r.State("sheet.object.width").Value!, 3); // points for the ribbon
        h.Key(Key.Right);
        h.Key(Key.Delete);
        Assert.Equal(0, h.Sheet.Drawings.Count);
        h.View.Undo();
        Assert.Equal("abcd", Plain(Shape(h)));
        Assert.Empty(h.Messages);
    });

    [Fact]
    public void AShapeIsWrittenInByKeysAndByADoubleClick() => With((h, r) =>
    {
        h.Select("D6");
        r.Execute("sheet.shape.insert", "ellipse");
        Assert.False(h.View.IsWriting);
        Type(h, "raz");
        Assert.True(h.View.IsWriting);
        h.Key(Key.Escape);
        Type(h, " dwa"); // goes on at the end
        h.Key(Key.Escape).Key(Key.F2);
        Type(h, " trzy");
        h.Key(Key.Escape).Key(Key.Enter);
        Type(h, "!");
        h.Key(Key.Escape);
        Assert.Equal("raz dwa trzy!", Plain(Shape(h)));
        // a click on the fill selects the shape, a double click writes
        h.Key(Key.Escape);
        h.View.Click(At(h, 0.5, 0.1));
        Assert.False(h.View.IsWriting);
        h.View.Click(At(h, 0.5, 0.2), clicks: 2);
        Assert.True(h.View.IsWriting);
        Assert.Empty(h.Dialogs);
    });

    [Fact]
    public void UndoGoesByWordsAndOnIntoTheSheet() => With((h, r) =>
    {
        h.Type("A1", "5");
        Type(Box(h, r), "raz dwa");
        h.Key(Key.Z, ctrl: true);
        Assert.Equal("raz ", Plain(Shape(h)));
        Assert.Equal(new TextSpot(0, 4), h.View.TextEditor!.Caret);
        h.Key(Key.Z, ctrl: true);
        Assert.Equal("", Plain(Shape(h)));
        h.Key(Key.Y, ctrl: true).Key(Key.Y, ctrl: true);
        Assert.Equal("raz dwa", Plain(Shape(h)));
        // after leaving it is one history with the sheet
        h.Key(Key.Escape).Key(Key.Escape);
        for (var i = 0; i < 3; i++) h.View.Undo();
        Assert.Equal(0, h.Sheet.Drawings.Count);
        h.View.Undo();
        Assert.Equal("", h.Text("A1"));
        for (var i = 0; i < 4; i++) h.View.Redo();
        Assert.Equal(("5", "raz dwa"), (h.Text("A1"), Plain(Shape(h))));
        // undo while the caret is inside may take the box itself away
        h.View.SelectDrawing(Shape(h));
        h.Key(Key.F2);
        for (var i = 0; i < 3; i++) h.Key(Key.Z, ctrl: true);
        Assert.False(h.View.IsWriting);
        Assert.Equal(0, h.Sheet.Drawings.Count);
    });

    [Fact]
    public void KeysMoveSelectAndDelete() => With((h, r) =>
    {
        Type(Box(h, r), "ala ma kota\ndruga");
        var e = h.View.TextEditor!;
        h.Key(Key.Home).Key(Key.Back); // joins the paragraphs
        Assert.Equal("ala ma kotadruga", e.Text.Paragraphs[0].Text);
        h.Key(Key.Enter, shift: true);
        Assert.Equal("ala ma kota\ndruga", e.Text.Paragraphs[0].Text);
        h.Key(Key.Up);
        Assert.Equal(0, e.Caret.Offset);
        h.Key(Key.Right, ctrl: true).Key(Key.Right, shift: true, ctrl: true);
        Assert.Equal((4, 7), (e.From.Offset, e.To.Offset));
        h.Key(Key.Delete);
        h.Key(Key.Back, ctrl: true);
        h.Key(Key.End).Key(Key.Tab);
        h.View.CommitEdit();
        Assert.Equal("kota\t/druga", Plain(Shape(h)));
        // letters with the right Alt key are typed, not commands
        Assert.False(h.View.HandleKey(Key.A, false, true, true));
        // letters made of two halves
        h.View.TypeLetters("\uD83D");
        h.View.TypeLetters("\uDE00");
        h.Key(Key.Left).Key(Key.Delete);
        h.View.CommitEdit();
        Assert.Equal("kota\t/druga", Plain(Shape(h)));
    });

    [Fact]
    public void TheRibbonFormatsASelectionAndTheWholeBox() => With((h, r) =>
    {
        var cell = h.Sheet.Style(3, 2);
        Type(Box(h, r), "raz dwa");
        h.Key(Key.Left, shift: true, ctrl: true);
        Assert.True(r.State("sheet.bold").Enabled);
        Assert.False(r.State("sheet.wrap").Enabled);
        r.Execute("sheet.bold", null);
        r.Execute("sheet.font.size", 20.0);
        r.Execute("sheet.font", "Arial");
        r.Execute("sheet.font.color", new RibbonColor(new Rgba(0xFFFF0000)));
        Assert.Equal((true, 20.0, "Arial"), (r.State("sheet.bold").Checked, r.State("sheet.font.size").Value, r.State("sheet.font").Value));
        h.Key(Key.Home);
        Assert.Equal((false, 11.0), (r.State("sheet.bold").Checked, r.State("sheet.font.size").Value));
        // chosen without a selection: for what is typed next
        h.Key(Key.I, ctrl: true);
        Assert.True(r.State("sheet.italic").Checked);
        Type(h, "x");
        h.Key(Key.Escape);
        var xml = Shape(h).OriginXml!;
        Assert.Contains("i=\"1\"", xml);
        Assert.Matches("<a:r><a:rPr[^>]* sz=\"2000\"[^>]*b=\"1\"[^>]*><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:latin typeface=\"Arial\"/><a:cs typeface=\"Arial\"/></a:rPr><a:t>dwa</a:t></a:r>", xml);
        // the whole box
        Assert.Null(r.State("sheet.font.size").Value); // not the same everywhere
        r.Execute("sheet.underline", null);
        r.Execute("sheet.align.center", null);
        r.Execute("sheet.valign.middle", null);
        r.Execute("sheet.font.size", 9.0);
        Assert.Equal((true, true, true, 9.0), (r.State("sheet.underline").Checked, r.State("sheet.align.center").Checked, r.State("sheet.valign.middle").Checked, r.State("sheet.font.size").Value));
        Assert.Equal("xraz dwa", Plain(Shape(h)));
        Assert.Equal(cell, h.Sheet.Style(3, 2)); // no cell was touched
    });

    [Fact]
    public void ABoxWithoutSizeOfItsOwnGrowsWithItsText() => With((h, r) =>
    {
        Type(Box(h, r), "a");
        h.Key(Key.Escape);
        h.View.ToggleTextFit();
        Assert.True(h.View.FitsText);
        double Height() => h.View.Surface.FrameOf(Shape(h)).Box.Height;
        var one = Height();
        h.Key(Key.F2);
        Type(h, "\nb\nc");
        Assert.InRange(Height(), one * 1.8, one * 3);
        var three = Height();
        h.Key(Key.Z, ctrl: true).Key(Key.Z, ctrl: true).Key(Key.Z, ctrl: true).Key(Key.Z, ctrl: true);
        Assert.True(Height() < three);
    });

    [Fact]
    public void FormattingAWholeBoxFitsItAtOnce() => With((h, r) =>
    {
        Type(Box(h, r), "jeden dwa trzy cztery");
        h.Key(Key.Escape);
        Rect Frame() => h.View.Surface.FrameOf(Shape(h)).Box;
        var fixedSize = Frame();
        r.Execute("sheet.font.size", 20.0);
        Assert.Equal(fixedSize, Frame()); // it does not follow its text
        h.View.ToggleTextFit();
        var small = Frame();
        r.Execute("sheet.font.size", 40.0);
        Assert.InRange(Frame().Height, small.Height * 1.7, small.Height * 4.5);
        Assert.Equal((small.X, small.Y, small.Width), (Frame().X, Frame().Y, Frame().Width));
        // one step for the letters and the size
        h.View.Undo();
        Assert.Equal(small, Frame());
        h.View.Redo();
        Assert.True(Frame().Height > small.Height * 1.7);
        h.View.Undo();
        // made wider it needs fewer lines, one step again; higher than its text it stays as somebody wants it
        r.Execute("sheet.font.size", 40.0);
        var narrow = Frame();
        h.View.ResizeObject(h.View.ObjectSize!.Value.Width * 3, null);
        Assert.InRange(Frame().Width, narrow.Width * 2.9, narrow.Width * 3.1);
        Assert.True(Frame().Height < narrow.Height * 0.7);
        h.View.Undo();
        Assert.Equal(narrow, Frame());
        h.View.ResizeObject(null, h.View.ObjectSize!.Value.Height * 2);
        Assert.InRange(Frame().Height, narrow.Height * 1.9, narrow.Height * 2.1);
        Assert.Empty(h.Messages);
    });

    [Theory]
    [InlineData("l", 0)]
    [InlineData("ctr", 0.5)]
    [InlineData("r", 1)]
    public void ABoxWithoutLineWrappingGetsWider(string align, double left) => With((h, r) =>
    {
        var xml = ShapeBuilder.SheetShape(NewShape.Rectangle, 0, 0, 952500, 476250, 60, "s", "abc abc");
        xml = System.Text.RegularExpressions.Regex.Replace(xml, "<a:bodyPr[^>]*?(/>|>.*?</a:bodyPr>)", "<a:bodyPr wrap=\"none\" rtlCol=\"0\" anchor=\"t\"><a:spAutoFit/></a:bodyPr>");
        h.Book.Editor.AddShape(h.Sheet, _ => xml, new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(5, 0, 5, 0), default, 952500, 476250));
        Rect Frame() => h.View.Surface.FrameOf(Shape(h)).Box;
        h.View.Click(At(h, 0.5, 0.5));
        h.Key(Key.Escape);
        h.View.AlignText(align);
        r.Execute("sheet.font.size", 14.0);
        var before = Frame();
        void Stays(Rect old) => Assert.InRange(Frame().X + Frame().Width * left, old.X + old.Width * left - 1.5, old.X + old.Width * left + 1.5);
        r.Execute("sheet.font.size", 28.0);
        Assert.InRange(Frame().Width, before.Width * 1.6, before.Width * 2);
        Stays(before);
        h.View.Undo();
        Assert.Equal(before, Frame());
        // typing: always one line, the box as wide as that, the space at the end too
        h.Key(Key.F2);
        Type(h, " def");
        h.View.CommitEdit();
        Assert.InRange(Frame().Width, before.Width * 1.2, before.Width * 1.8);
        Assert.InRange(Frame().Height, before.Height - 1.5, before.Height + 1.5);
        Stays(before);
        var word = Frame();
        Type(h, " ");
        h.View.CommitEdit();
        Assert.True(Frame().Width > word.Width + 1);
        for (var i = 0; i < 5; i++) h.Key(Key.Back);
        h.View.CommitEdit();
        Assert.InRange(Frame().Width, before.Width - 1.5, before.Width + 1.5);
        Stays(before);
    });

    [Fact]
    public void TextOnItsSideMakesItsBoxWider() => With((h, r) =>
    {
        var xml = ShapeBuilder.SheetShape(NewShape.Rectangle, 0, 0, 476250, 952500, 60, "s", "abc abc");
        xml = System.Text.RegularExpressions.Regex.Replace(xml, "<a:bodyPr[^>]*?(/>|>.*?</a:bodyPr>)", "<a:bodyPr vert=\"vert270\" wrap=\"square\" rtlCol=\"0\" anchor=\"t\"><a:spAutoFit/></a:bodyPr>");
        h.Book.Editor.AddShape(h.Sheet, _ => xml, new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(5, 0, 5, 0), default, 476250, 952500));
        h.View.Click(At(h, 0.5, 0.5));
        h.Key(Key.Escape);
        r.Execute("sheet.font.size", 11.0);
        var before = h.View.Surface.FrameOf(Shape(h)).Box;
        h.Key(Key.F2);
        Type(h, "\nd\ne");
        h.View.CommitEdit();
        var after = h.View.Surface.FrameOf(Shape(h)).Box;
        Assert.InRange(after.Width, before.Width * 1.6, before.Width * 3);
        Assert.Equal((before.X, before.Y, before.Height), (after.X, after.Y, after.Height));
    });

    [Fact]
    public void AProtectedSheetKeepsItsLockedShapes() => With((h, r) =>
    {
        var said = h.View.Labels["error.protected"];
        Type(Box(h, r), "abc");
        h.Key(Key.Escape).Key(Key.Escape);
        var locked = Shape(h);
        Assert.True(locked.Locked);
        h.Book.Editor.SetProtection(h.Sheet, new SheetProtection { Enabled = true, Objects = false });
        h.View.Click(At(h, 0.5, 0)); // it can be selected
        Assert.NotNull(h.View.Info!.Drawing);
        Assert.Empty(h.Messages);
        void Refused(Action a)
        {
            h.Messages.Clear();
            a();
            Assert.Equal(said, Assert.Single(h.Messages));
            Assert.Same(locked, Shape(h));
            Assert.Single(h.Sheet.Drawings);
        }
        var before = h.View.Surface.FrameOf(locked);
        Refused(() => h.Key(Key.Right));
        Refused(() => h.Key(Key.Delete));
        Refused(() => h.View.RotateObject(90));
        Refused(() => h.View.FlipObject(vertical: true));
        Refused(() => h.View.ResizeObject(9, null));
        Refused(() => h.View.AlignObject("left"));
        Refused(() => h.View.OrderObject(front: true));
        Refused(() => h.View.SetObjectFill(new ObjectColor(Rgba.Black)));
        Refused(() => r.Execute("sheet.bold", null));
        Refused(() => h.View.RequestDialog("altText"));
        Refused(() => h.Key(Key.F2));
        Refused(() => h.View.ToggleTextFit());
        // nothing new comes onto it either: it would be locked at once
        Refused(() => r.Execute("sheet.textbox", null));
        Refused(() => h.View.InsertPicture([1], "png", 10, 10));
        // dragging: said once, and nothing moves with the mouse
        Refused(() => h.View.DragMouse(At(h, 0.5, 0), At(h, 0.9, 0.9)));
        Assert.Equal(before, h.View.Surface.FrameOf(Shape(h)));

        // a protection that leaves objects free
        h.Messages.Clear();
        h.Book.Editor.SetProtection(h.Sheet, new SheetProtection { Enabled = true });
        h.Key(Key.Right);
        Assert.NotEqual(before, h.View.Surface.FrameOf(Shape(h)));
        h.View.Undo();

        // an object without the lock, as Excel writes it
        h.Book.Editor.SetProtection(h.Sheet, null);
        h.Book.Editor.AddShape(h.Sheet, id => ShapeBuilder.SheetShape(NewShape.Rectangle, 0, 0, 952500, 476250, id, "free", "x") + "<xdr:clientData fLocksWithSheet=\"0\"/>",
            new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(8, 0, 1, 0), default, 952500, 476250));
        h.Book.Editor.SetProtection(h.Sheet, new SheetProtection { Enabled = true, Objects = false });
        Assert.False(Shape(h).Locked);
        h.View.SelectDrawing(Shape(h));
        var free = h.View.Surface.FrameOf(Shape(h));
        h.Key(Key.Right);
        Assert.True(h.View.Surface.FrameOf(Shape(h)).Box.X > free.Box.X);
        h.View.FlipObject(vertical: false);
        Assert.False(Shape(h).Locked); // it stays free
        Assert.Empty(h.Messages);
        // its text is locked all the same: that is a lock of its own
        h.Key(Key.F2);
        Assert.False(h.View.IsWriting);
        Assert.Equal(said, Assert.Single(h.Messages));
        h.Key(Key.Delete);
        Assert.Single(h.Sheet.Drawings);
    });

    [Fact]
    public void WhatCannotBeWrittenSaysWhy() => With((h, r) =>
    {
        h.Select("C4");
        h.Book.Editor.AddShape(h.Sheet, id => ShapeBuilder.SheetShape(NewShape.TextBox, 0, 0, 1905000, 762000, id, "t", "z komórki").Replace("textlink=\"\"", "textlink=\"$B$2\""),
            new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(3, 0, 3, 0), default, 1905000, 762000));
        h.View.SelectDrawing(Shape(h));
        var before = Shape(h).OriginXml;
        h.Key(Key.F2);
        Assert.False(h.View.IsWriting);
        Assert.Contains("$B$2", Assert.Single(h.Messages));
        h.View.Click(At(h, 0.3, 0.3));
        Assert.False(h.View.IsWriting);
        Assert.Equal(before, Shape(h).OriginXml);
        h.View.IsReadOnly = true;
        h.Key(Key.F2);
        Assert.Equal(2, h.Messages.Count);
    });

    [Fact]
    public void ClipboardAndMenus() => With((h, r) =>
    {
        Type(Box(h, r), "raz dwa");
        h.Key(Key.Left, shift: true, ctrl: true).Key(Key.X, ctrl: true).Key(Key.Home).Key(Key.V, ctrl: true);
        h.View.CommitEdit();
        Assert.Equal("dwaraz ", Plain(Shape(h)));
        var data = new DataObject();
        data.SetData(DataFormats.UnicodeText, "a\r\nb");
        h.Clipboard = data;
        h.Key(Key.A, ctrl: true).Key(Key.V, ctrl: true);
        h.View.CommitEdit();
        Assert.Equal("a|b", Plain(Shape(h)));
        Assert.Contains(h.View.TextMenu().OfType<MenuItem>(), i => (string)i.Header == h.View.Labels["paste"]);
        h.Key(Key.Escape);
        Assert.Contains(h.View.ObjectMenuOf(Shape(h)).OfType<MenuItem>(), i => (string)i.Header == "Edytuj tekst");
        // cells copied after that are cells again
        h.Key(Key.Escape).Type("A1", "7").Select("A1").Key(Key.C, ctrl: true).Select("B1").Key(Key.V, ctrl: true);
        Assert.Equal("7", h.Text("B1"));
    });

    private static string Looks(SheetDrawing d) => string.Join("|", d.Element!.Descendants().Where(e => e.Name == "a:p").Select(p => string.Join(";", p.Children.Where(c => c.Name == "a:r").Select(r =>
    {
        var l = r.Child("a:rPr");
        return r.Child("a:t")!.Text + ":" + (l?["b"] == "1" ? "b" : "") + (l?["i"] == "1" ? "i" : "") + (l?["u"] == "sng" ? "u" : "") + l?["sz"] + (l?.Child("a:solidFill")?.Children[0]["val"] is { } c ? "#" + c : "") + (l?.Child("a:latin")?["typeface"] is { } f ? "@" + f : "");
    }))));

    [Fact]
    public void CopiedTextKeepsItsLookInsideAndBetweenBoxes() => With((h, r) =>
    {
        Type(Box(h, r), "raz dwa");
        // "dwa" bold, red, 20 points, another font
        h.Key(Key.Left, shift: true, ctrl: true).Key(Key.B, ctrl: true);
        h.View.FormatText(_ => new LetterChange { Color = new ObjectColor(Rgba.Parse("FF0000")!.Value), Size = 20, Font = "Consolas" });
        h.View.CommitEdit();
        Assert.Equal("raz :1100;dwa:b2000#FF0000@Consolas", Looks(Shape(h)));
        h.Key(Key.C, ctrl: true).Key(Key.Home).Key(Key.V, ctrl: true);
        h.View.CommitEdit();
        Assert.Equal("dwa:b2000#FF0000@Consolas;raz :1100;dwa:b2000#FF0000@Consolas", Looks(Shape(h)));
        Assert.True(h.View.OffersTextPaste);
        // the look of the place: bold and the color stay, font and size do not
        h.View.PasteTextAgain(WorkbookView.TextPaste.Match);
        h.View.CommitEdit();
        Assert.Equal("dwa:b1100#FF0000;raz :1100;dwa:b2000#FF0000@Consolas", Looks(Shape(h)));
        h.View.PasteTextAgain(WorkbookView.TextPaste.Plain);
        h.View.CommitEdit();
        Assert.Equal("dwaraz :1100;dwa:b2000#FF0000@Consolas", Looks(Shape(h)));
        Assert.True(h.View.OffersTextPaste);
        // one step back is the box before pasting, and the next letter takes the choice away
        h.View.Undo();
        Assert.Equal("raz :1100;dwa:b2000#FF0000@Consolas", Looks(Shape(h)));
        Assert.False(h.View.OffersTextPaste);
        h.Key(Key.End).Key(Key.V, ctrl: true);
        Assert.True(h.View.OffersTextPaste);
        Type(h, "!");
        Assert.False(h.View.OffersTextPaste);
        // another box
        h.Key(Key.Escape).Key(Key.Escape);
        h.Select("H4");
        r.Execute("sheet.textbox", null);
        h.Key(Key.V, ctrl: true);
        h.View.CommitEdit();
        Assert.Equal("dwa:b2000#FF0000@Consolas", Looks(Shape(h)));
        // only the text, in the look of the place
        h.Key(Key.A, ctrl: true);
        h.View.FormatText(_ => new LetterChange { Bold = false, Size = 9 });
        h.Key(Key.V, ctrl: true, shift: true);
        h.View.CommitEdit();
        Assert.Equal("dwa:900#FF0000@Consolas", Looks(Shape(h)));
        Assert.False(h.View.OffersTextPaste);
        // into cells as text
        h.Key(Key.Escape).Key(Key.Escape);
        h.Select("A9").Key(Key.V, ctrl: true);
        Assert.Equal("dwa", h.Text("A9"));
        Assert.Empty(h.Messages);
    });

    [Fact]
    public void OtherProgramsGetTheLookOfCopiedText() => With((h, r) =>
    {
        Type(Box(h, r), "raz <dwa>\nzażółć {x}");
        h.Key(Key.Home).Key(Key.Home, shift: true, ctrl: true).Key(Key.B, ctrl: true);
        h.View.FormatText(_ => new LetterChange { Color = new ObjectColor(Rgba.Parse("C00000")!.Value), Size = 18, Underline = "sng" });
        h.Key(Key.A, ctrl: true).Key(Key.C, ctrl: true);
        var html = (string)h.Clipboard!.GetData(DataFormats.Html)!;
        var bytes = System.Text.Encoding.UTF8.GetBytes(html);
        int Place(string name) => int.Parse(html.AsSpan(html.IndexOf(name + ":", StringComparison.Ordinal) + name.Length + 1, 10));
        Assert.StartsWith("<p", System.Text.Encoding.UTF8.GetString(bytes[Place("StartFragment")..Place("EndFragment")]));
        Assert.Equal(bytes.Length, Place("EndHTML"));
        foreach (var read in new[] { HtmlClip.Read(html), RtfClip.Read((string)h.Clipboard.GetData(DataFormats.Rtf)!) })
        {
            var p = read.Blocks.OfType<ClipParagraph>().Where(static p => p.Runs.Count > 0).ToList();
            Assert.Equal(["raz <dwa>", "zażółć {x}"], p.Select(static x => string.Concat(x.Runs.Select(static r => r.Text))));
            var first = p[0].Runs[0].Look;
            Assert.Equal((true, true, 18, "C00000"), (first.Bold, first.Underline, first.Size, first.Color?.Hex));
            Assert.Equal((false, false, 11), (p[1].Runs[0].Look.Bold, p[1].Runs[0].Look.Underline, p[1].Runs[0].Look.Size));
        }
        Assert.Equal("raz <dwa>\r\nzażółć {x}", ((string)h.Clipboard.GetData(DataFormats.UnicodeText)!).ReplaceLineEndings("\r\n"));
    });

    /// <summary>A data object as another process sees it: only through the interface of the system, everything as bytes. The clipboard itself is not touched.</summary>
    private sealed class SeenFromOutside(System.Runtime.InteropServices.ComTypes.IDataObject inner) : System.Runtime.InteropServices.ComTypes.IDataObject
    {
        public void GetData(ref System.Runtime.InteropServices.ComTypes.FORMATETC format, out System.Runtime.InteropServices.ComTypes.STGMEDIUM medium) => inner.GetData(ref format, out medium);
        public void GetDataHere(ref System.Runtime.InteropServices.ComTypes.FORMATETC format, ref System.Runtime.InteropServices.ComTypes.STGMEDIUM medium) => inner.GetDataHere(ref format, ref medium);
        public int QueryGetData(ref System.Runtime.InteropServices.ComTypes.FORMATETC format) => inner.QueryGetData(ref format);
        public int GetCanonicalFormatEtc(ref System.Runtime.InteropServices.ComTypes.FORMATETC formatIn, out System.Runtime.InteropServices.ComTypes.FORMATETC formatOut) => inner.GetCanonicalFormatEtc(ref formatIn, out formatOut);
        public void SetData(ref System.Runtime.InteropServices.ComTypes.FORMATETC formatIn, ref System.Runtime.InteropServices.ComTypes.STGMEDIUM medium, bool release) => throw new NotSupportedException();
        public System.Runtime.InteropServices.ComTypes.IEnumFORMATETC EnumFormatEtc(System.Runtime.InteropServices.ComTypes.DATADIR direction) => inner.EnumFormatEtc(direction);
        public int DAdvise(ref System.Runtime.InteropServices.ComTypes.FORMATETC format, System.Runtime.InteropServices.ComTypes.ADVF advf, System.Runtime.InteropServices.ComTypes.IAdviseSink sink, out int connection) => throw new NotSupportedException();
        public void DUnadvise(int connection) => throw new NotSupportedException();
        public int EnumDAdvise(out System.Runtime.InteropServices.ComTypes.IEnumSTATDATA enumAdvise) => throw new NotSupportedException();
    }

    [Fact]
    public void WhatIsCopiedSurvivesTheWayThroughTheSystem() => With((h, r) =>
    {
        Type(Box(h, r), "Zażółć");
        h.Key(Key.A, ctrl: true).Key(Key.B, ctrl: true).Key(Key.C, ctrl: true);
        var ours = (DataObject)h.Clipboard!;
        var outside = new DataObject(new SeenFromOutside(ours));
        Assert.NotSame(ours, outside);
        foreach (var format in new[] { DataFormats.UnicodeText, DataFormats.Html, DataFormats.Rtf, "BetterNotepad.ShapeText" }) Assert.Equal(ours.GetData(format), outside.GetData(format));
        h.Clipboard = outside;
        h.Key(Key.End).Key(Key.V, ctrl: true);
        h.View.CommitEdit();
        Assert.Equal("ZażółćZażółć:b1100", Looks(Shape(h)));
    });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FormattedTextFromOutsideGoesIntoABox(bool rtf) => With((h, r) =>
    {
        var data = new DataObject();
        if (rtf) data.SetData(DataFormats.Rtf, "{\\rtf1\\ansi{\\fonttbl{\\f0 Georgia;}}{\\colortbl;\\red0\\green112\\blue192;}\\pard\\f0\\fs32 a {\\b\\cf1 b}\\par\\pard c\\par}");
        else data.SetData(DataFormats.Html, "<html><body><!--StartFragment--><p style=\"font-family:Georgia;font-size:16pt\">a <b style=\"color:#0070C0\">b</b></p><p style=\"font-family:Georgia;font-size:16pt\">c</p><!--EndFragment--></body></html>");
        data.SetData(DataFormats.UnicodeText, "a b\r\nc\r\n");
        Type(Box(h, r), "xy");
        h.Clipboard = data;
        h.Key(Key.Left).Key(Key.V, ctrl: true);
        h.View.CommitEdit();
        Assert.Equal("xa :1100;b:b1100#0070C0|cy:1100", Looks(Shape(h)));
        Assert.Equal(new TextSpot(1, 1), h.View.TextEditor!.Caret);
        h.View.PasteTextAgain(WorkbookView.TextPaste.Keep);
        h.View.CommitEdit();
        Assert.StartsWith("x:1100;a :1600", Looks(Shape(h)));
        Assert.Contains("b:b1600#0070C0@Georgia|c:1600", Looks(Shape(h)));
        Assert.EndsWith("@Georgia;y:1100", Looks(Shape(h)));
        Assert.True(h.View.OffersTextPaste);
        h.View.PasteTextAgain(WorkbookView.TextPaste.Plain);
        h.View.CommitEdit();
        Assert.StartsWith("xa b:1100|c", Looks(Shape(h)));
        h.View.Undo();
        Assert.Equal("xy", Plain(Shape(h)));
        Assert.True(h.View.IsWriting);
    });

    [Fact]
    public void ListsAndCellsGoIntoABox() => With((h, r) =>
    {
        var data = new DataObject();
        data.SetData(DataFormats.Html, "<ul><li>raz</li><li>dwa</li></ul>");
        data.SetData(DataFormats.UnicodeText, "raz\r\ndwa");
        h.Clipboard = data;
        Box(h, r).Key(Key.V, ctrl: true);
        h.View.CommitEdit();
        Assert.Equal("raz|dwa", Plain(Shape(h)));
        Assert.Equal(2, Shape(h).Element!.Descendants().Count(e => e.Name == "a:buChar"));
        // cells of a sheet: a line for each row
        h.Key(Key.Escape).Key(Key.Escape);
        h.Type("A1", "1").Type("B1", "x").Type("A2", "2").Select("A1:B2").Key(Key.C, ctrl: true).Select("H4");
        r.Execute("sheet.textbox", null);
        h.Key(Key.V, ctrl: true);
        h.View.CommitEdit();
        Assert.StartsWith("1\tx|2", Plain(Shape(h)));
    });

    [Fact]
    public void LeavingTheSheetOrTheBoxKeepsWhatWasTyped() => With((h, r) =>
    {
        h.View.AddSheet();
        h.View.ShowSheet(h.Book.Sheets[0]);
        Type(Box(h, r), "abc");
        h.View.ShowSheet(h.Book.Sheets[1]);
        Assert.False(h.View.IsWriting);
        Assert.Equal("abc", Plain(h.Book.Sheets[0].Drawings[0]));
        h.View.ShowSheet(h.Book.Sheets[0]);
        h.View.SelectDrawing(Shape(h));
        h.Key(Key.F2);
        Type(h, "d");
        r.Execute("sheet.object.fill", new RibbonColor(new Rgba(0xFF00FF00))); // the caret stays
        Assert.True(h.View.IsWriting);
        Type(h, "e");
        h.View.BeginEdit("5");
        Assert.False(h.View.IsWriting);
        h.View.CommitEdit();
        Assert.Equal("abcde", Plain(Shape(h)));
        Assert.Contains("00FF00", Shape(h).OriginXml);
        // a moment after a key it is in the workbook without anybody asking
        h.View.SelectDrawing(Shape(h));
        h.Key(Key.F2);
        h.Book.Editor.MarkSaved();
        Type(h, "f");
        for (var until = Environment.TickCount64 + 10000; !h.Book.Editor.IsModified && Environment.TickCount64 < until;) GridHarness.Pump();
        Assert.True(h.Book.Editor.IsModified);
        Assert.Equal("abcdef", Plain(Shape(h)));
        // written meanwhile: going on typing makes the workbook unsaved again
        h.Book.Editor.MarkSaved();
        Type(h, "g");
        h.View.CommitEdit();
        Assert.True(h.Book.Editor.IsModified);
        h.View.Undo();
        Assert.False(h.Book.Editor.IsModified);
    });

    [Fact]
    public void TheTextDoesNotMoveWhenWritingBeginsAndEnds() => With((h, r) =>
    {
        foreach (var turn in new[] { 0, 90, 30 })
        {
            Type(Box(h, r), "Pierwszy wiersz i drugi\nakapit");
            h.Key(Key.Escape);
            if (turn > 0) h.View.RotateObject(turn);
            h.View.ToggleText("bold");
            var across = 0;
            byte[] Picture()
            {
                h.View.UpdateLayout();
                for (var i = 0; i < 40; i++) GridHarness.Pump();
                var b = GridHarness.Draw(h.View.Surface, 1000, 600);
                across = b.PixelWidth;
                var pixels = new byte[b.PixelWidth * b.PixelHeight * 4];
                b.CopyPixels(pixels, b.PixelWidth * 4, 0);
                return pixels;
            }
            h.View.Surface.WaitsForObjects = true;
            var before = Picture();
            h.Key(Key.F2);
            var inside = Picture();
            h.Key(Key.Escape);
            Assert.True(before.AsSpan().SequenceEqual(Picture()));
            // only the caret is new
            var other = Enumerable.Range(0, before.Length / 4).Where(i => Math.Abs(before[i * 4 + 1] - inside[i * 4 + 1]) > 40).Select(i => (X: i % across, Y: i / across)).ToArray();
            Assert.True(other.Length < 60 * ScreenScale.Value * Math.Ceiling(ScreenScale.Value), $"{turn}: {other.Length} points between {other.FirstOrDefault()} and {other.LastOrDefault()}");
            h.View.DeleteObject(Shape(h));
        }
    });

    [Fact]
    public void AShapeInAGroupIsWrittenIn() => With((h, r) =>
    {
        string One(int id, int x, string text) => ShapeBuilder.SheetShape(NewShape.Rectangle, x, 0, 952500, 952500, id, "s" + id, text);
        h.Book.Editor.AddShape(h.Sheet, id => $"<xdr:grpSp xmlns:xdr=\"{Office.Xml.Namespaces.UriOf("xdr")}\" xmlns:a=\"{Office.Xml.Namespaces.UriOf("a")}\"><xdr:nvGrpSpPr><xdr:cNvPr id=\"{id}\" name=\"g\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
            + "<a:ext cx=\"1905000\" cy=\"952500\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"1905000\" cy=\"952500\"/></a:xfrm></xdr:grpSpPr>" + One(50, 0, "lewy") + One(51, 952500, "prawy") + "</xdr:grpSp>",
            new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(2, 0, 3, 0), default, 1905000, 952500));
        var before = Shape(h).OriginXml!;
        h.View.Click(At(h, 0.75, 0.5));
        Assert.True(h.View.IsWriting);
        h.Key(Key.End);
        Type(h, "!");
        h.Key(Key.Escape);
        Assert.Equal(before.Replace("prawy", "prawy!"), Shape(h).OriginXml);
        r.Execute("sheet.italic", null);
        Assert.Equal(2, System.Text.RegularExpressions.Regex.Count(Shape(h).OriginXml!, " i=\"1\""));
    });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Pictures(bool dark) => GridHarness.OnUi(() =>
    {
        var name = dark ? "shape-text-dark" : "shape-text-light";
        using var h = new ViewHarness(Workbook.New(SheetCulture.Polish), dark: dark);
        IRibbonCommands r = SheetCommands.Connect(h.View);
        h.View.DarkSheet = dark;
        h.View.Surface.WaitsForObjects = true;
        Type(Box(h, r), "Pole tekstowe z zaznaczeniem");
        h.Key(Key.Left, shift: true, ctrl: true);
        r.Execute("sheet.bold", null);
        GridHarness.Save(GridHarness.Draw(h.View, 800, 420, 144), name + "-box");
        h.Key(Key.C, ctrl: true).Key(Key.Right).Key(Key.V, ctrl: true);
        GridHarness.Save(GridHarness.Draw(h.View, 800, 420, 144), name + "-paste");
        h.Key(Key.Escape);
        r.Execute("sheet.object.outline", new RibbonColor(new Rgba(0xFF4F46E5)));
        h.View.AlignObject("left");
        r.Execute("sheet.shape.insert", "roundRect");
        Type(h, "Kształt");
        h.Key(Key.A, ctrl: true);
        GridHarness.Save(GridHarness.Draw(h.View, 800, 420, 144), name + "-shape");
    });

    [Fact]
    public void TheSavedFileHoldsTheText() => With((h, r) =>
    {
        Type(Box(h, r), "Zażółć & <gęślą>\njaźń");
        using var ms = new MemoryStream();
        h.View.CommitEdit();
        h.Book.SaveTo(ms);
        using var again = Workbook.Open(OfficePackage.Open(ms.ToArray()), SheetCulture.Polish);
        again.LoadAllAsync().GetAwaiter().GetResult();
        Assert.Equal("Zażółć & <gęślą>|jaźń", Plain(again.Sheets[0].Drawings[0]));
        // the caret is still there after saving, and goes on
        Type(h, "!");
        h.View.CommitEdit();
        Assert.Equal("Zażółć & <gęślą>|jaźń!", Plain(Shape(h)));
    });

    [Fact]
    public void ZoomedScrolledMirroredAndFrozen() => With((h, r) =>
    {
        Type(Box(h, r), "abcdef");
        h.Key(Key.Escape);
        int Clicked(double x)
        {
            h.View.Click(At(h, x, 0.2));
            Assert.True(h.View.IsWriting);
            var at = h.View.TextEditor!.Caret.Offset;
            h.Key(Key.Escape);
            return at;
        }
        // a place in the middle of the letters
        var normal = Clicked(0.13);
        Assert.InRange(normal, 1, 5);
        h.View.Zoom = 1.75;
        Assert.Equal(normal, Clicked(0.13));
        h.View.Zoom = 0.75;
        // half of the box is scrolled away
        var f = h.View.Surface.FrameOf(Shape(h));
        h.View.Surface.Layout.MainRows.ScrollTo((long)(f.Box.Y + 4));
        h.View.Surface.ScrollMoved();
        Assert.Equal(normal, Clicked(0.13));
        h.View.Zoom = 1;
        // both parts of frozen panes show the box, and a click means the part it is in
        h.View.ScrollTo(default);
        h.Book.Editor.Freeze(h.Sheet, 14, 0, default);
        h.View.UpdateLayout();
        var top = h.View.Surface.Layout.RowTracks[0];
        f = h.View.Surface.FrameOf(Shape(h));
        Assert.True(f.Box.Y < top.Length);
        h.View.Click(new Point(f.Box.X + f.Box.Width * 0.13 + h.View.Surface.Layout.MainColumns.Start, f.Box.Y + 14 + top.Start));
        Assert.Equal(normal, h.View.TextEditor!.Caret.Offset);
        GridHarness.Save(GridHarness.Draw(h.View, 1000, 600), "shape-text-frozen");
        h.Key(Key.Escape);
        h.Book.Editor.Freeze(h.Sheet, 0, 0, default);
        h.Book.Editor.SetView(h.Sheet, h.Sheet.View with { RightToLeft = true });
        h.View.ScrollTo(default);
        h.View.UpdateLayout();
        Assert.Equal(normal, ClickedMirrored());

        int ClickedMirrored()
        {
            // the sheet is mirrored, the box is not
            f = h.View.Surface.FrameOf(Shape(h));
            h.View.Click(new Point(f.Box.X + f.Box.Width * 0.87 + h.View.Surface.Layout.MainColumns.Start - h.View.Surface.Layout.MainColumns.Scroll, f.Box.Y + f.Box.Height * 0.2 + h.View.Surface.Layout.MainRows.Start - h.View.Surface.Layout.MainRows.Scroll));
            Assert.True(h.View.IsWriting);
            return h.View.TextEditor!.Caret.Offset;
        }
    });

    [Fact]
    public void TheCaretShowsOnEveryGround() => GridHarness.OnUi(() =>
    {
        foreach (var (dark, fill, light) in new[] { (false, true, false), (false, false, false), (true, true, false), (true, false, true) })
        {
            using var h = new ViewHarness(Workbook.New(SheetCulture.Polish), dark: dark);
            IRibbonCommands r = SheetCommands.Connect(h.View);
            h.View.DarkSheet = dark;
            Type(Box(h, r), "ab");
            if (!fill) r.Execute("sheet.object.fill", RibbonColor.None);
            h.Key(Key.Home);
            h.View.UpdateLayout();
            var with = GridHarness.Draw(h.View.Surface, 1000, 600);
            h.Key(Key.End);
            h.View.UpdateLayout();
            var without = GridHarness.Draw(h.View.Surface, 1000, 600);
            var at = At(h, 0, 0);
            // down the left edge of the text: what is only there while the caret is
            var found = Enumerable.Range(0, (int)GridHarness.Px(30)).SelectMany(y => Enumerable.Range((int)GridHarness.Px(4), (int)GridHarness.Px(12)), (y, x) => (X: (int)at.X + x, Y: (int)at.Y + y)).Where(p => GridHarness.Pixel(with, p.X, p.Y) != GridHarness.Pixel(without, p.X, p.Y)).ToArray();
            Assert.InRange(found.Length, 8 * ScreenScale.Value, 40 * ScreenScale.Value * Math.Ceiling(ScreenScale.Value));
            Assert.Equal(light ? 0xFFFFFFFF : 0xFF000000, GridHarness.Pixel(with, found[found.Length / 2].X, found[found.Length / 2].Y));
        }
    });

    [Fact]
    public void TypingIsQuick() => With((h, r) =>
    {
        Box(h, r);
        Type(h, "raz ");
        var clock = System.Diagnostics.Stopwatch.StartNew();
        for (var i = 0; i < 40; i++)
        {
            Type(h, "dwa ");
            h.View.UpdateLayout();
        }
        Assert.InRange(clock.ElapsedMilliseconds / 160.0, 0, 25);
        GridHarness.Pump();
        h.View.CommitEdit();
        // no part of the file is left behind for every letter
        Assert.InRange(h.Book.Package.PartNames.Count(p => p.StartsWith("xl/drawings/", StringComparison.OrdinalIgnoreCase)), 1, 50);
        Assert.Equal("", h.View.BarText);
    });

    /// <summary>A workbook with everything that can be written and formatted, for a look with Excel itself.</summary>
    [Fact]
    public void AWorkbookForExcel() => With((h, r) =>
    {
        void Place(int column, int row)
        {
            var d = Shape(h);
            h.Book.Editor.SetAnchor(h.Sheet, d, new DrawingAnchor(AnchorKind.OneCell, new AnchorPoint(column, 0, row, 0), default, 1905000, 952500));
        }
        Type(Box(h, r), "Zażółć gęślą jaźń & <b>");
        h.Key(Key.Left, shift: true, ctrl: true).Key(Key.Left, shift: true, ctrl: true);
        r.Execute("sheet.bold", null);
        r.Execute("sheet.font", "Arial");
        r.Execute("sheet.font.color", new RibbonColor(new Rgba(0xFFC00000)));
        h.Key(Key.End, ctrl: true).Key(Key.Enter);
        r.Execute("sheet.align.right", null);
        Type(h, "po prawej");
        h.Key(Key.Enter, shift: true);
        Type(h, "nowy wiersz");
        h.Key(Key.Escape);
        Place(1, 1);
        r.Execute("sheet.shape.insert", "ellipse");
        Type(h, "Elipsa");
        h.Key(Key.Escape);
        r.Execute("sheet.font.size", 16.0);
        r.Execute("sheet.underline.style", "double");
        Place(5, 1);
        r.Execute("sheet.textbox", null);
        Type(h, "Na dole");
        r.Execute("sheet.valign.bottom", null);
        h.Key(Key.Escape);
        Place(1, 8);
        r.Execute("sheet.textbox", null);
        Type(h, "Rośnie");
        h.Key(Key.Escape);
        Place(5, 8);
        h.View.SelectDrawing(Shape(h));
        h.View.ToggleTextFit();
        h.Key(Key.F2);
        Type(h, "\nz\ntekstem\naż do\npiątego wiersza");
        h.Key(Key.Escape).Key(Key.Escape);
        h.View.Surface.WaitsForObjects = true;
        GridHarness.Save(GridHarness.Draw(h.View, 800, 420, 192), "shape-text-for-excel");
        using var f = File.Create(Path.Combine(GridHarness.Output, "shape-text.xlsx"));
        h.Book.SaveTo(f);
        Assert.Equal(4, h.Sheet.Drawings.Count);
    });
}
