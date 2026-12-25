using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

public sealed class ShapeEditTests : IDisposable
{
    private readonly OfficePackage _package = NewPresentation.Create();
    private readonly PresentationEditor _editor;

    public ShapeEditTests() => _editor = new PresentationEditor(PresentationReader.Read(_package), _package);

    public void Dispose() => _package.Dispose();

    private Slide Page => _editor.Presentation.Slides[0];

    private int Rect(long x, long y, long w = 1000000, long h = 500000) => _editor.AddShape("rect", new ShapeBox(x, y, w, h));

    [Fact]
    public void MembersOfGroupsStayWhereTheyAre()
    {
        int a = Rect(1000000, 1000000), b = Rect(3000000, 2000000);
        _editor.SelectShapes(b);
        _editor.RotateShapes(30);
        _editor.SelectShapes(a, b);
        ShapeBox was = _editor.BoxOnPage(a), other = _editor.BoxOnPage(b);
        var group = _editor.GroupShapes();
        Assert.Equal((was, other), (_editor.BoxOnPage(a), _editor.BoxOnPage(b)));
        _editor.RotateShapes(90);
        _editor.FlipShapes(false);
        var turned = _editor.BoxOnPage(b);
        // moving one member inside a turned, mirrored group moves it on the page by exactly that much
        _editor.SelectShapes(b);
        _editor.MoveShapes(500000, 100000);
        var moved = _editor.BoxOnPage(b);
        Assert.InRange(moved.X - turned.X, 499990, 500010);
        Assert.InRange(moved.Y - turned.Y, 99990, 100010);
        SlideDump.RoundTrip(_editor);
        _editor.SelectShapes(group);
        _editor.UngroupShapes();
        Assert.InRange(_editor.BoxOnPage(b).X - moved.X, -10, 10);
        Assert.InRange(_editor.BoxOnPage(b).CenterY - moved.CenterY, -10, 10);
        Assert.Equal(moved.Rotation, _editor.BoxOnPage(b).Rotation, 3);
        Assert.Null(Page.Find(group));
        SlideDump.RoundTrip(_editor);
    }

    [Theory]
    [InlineData("straightConnector1", 3, 1, "straightConnector1")]
    [InlineData("bentConnector3", 3, 1, "bentConnector3")]
    [InlineData("bentConnector3", 3, 0, "bentConnector2")]
    [InlineData("bentConnector3", 3, 3, "bentConnector3")]
    [InlineData("curvedConnector3", 1, 3, "curvedConnector5")]
    [InlineData("bentConnector3", 0, 0, "bentConnector3")]
    [InlineData("bentConnector3", 3, 2, "bentConnector4")]
    public void AConnectorEndsAtItsSites(string preset, int from, int to, string expected)
    {
        int a = Rect(1000000, 1000000), b = Rect(5000000, 3000000);
        var c = _editor.AddConnector(preset, (0, 0), (100, 100), new Glue(a, from), new Glue(b, to));
        Check();
        _editor.SelectShapes(b);
        _editor.MoveShapes(300000, 200000);
        Check();
        SlideDump.RoundTrip(_editor);
        _editor.DeleteShapes();
        Assert.Null(((ConnectorShape)Page.Find(c)!).End);
        Assert.NotNull(((ConnectorShape)Page.Find(c)!).Start);
        SlideDump.RoundTrip(_editor);

        void Check()
        {
            var shape = (ConnectorShape)Page.Find(c)!;
            Assert.Equal(expected, shape.Preset);
            var look = _editor.Resolver(Page);
            var (start, end) = Connectors.EndsOf(_editor.BoxOnPage(c));
            var (s, e) = (Connectors.SitesOf(Page, look, Page.Find(a)!)[from], Connectors.SitesOf(Page, look, Page.Find(b)!)[to]);
            // a box is at least a point thick
            Assert.InRange(Math.Abs(start.X - s.X) + Math.Abs(start.Y - s.Y), 0, 12700);
            Assert.InRange(Math.Abs(end.X - e.X) + Math.Abs(end.Y - e.Y), 0, 12700);
        }
    }

    [Fact]
    public void AFilledPlaceholderIsEmptiedFirst()
    {
        _editor.Select(new TextPosition(new TextRef(Page.Part, 2), 0, 0));
        _editor.TypeText("Title");
        _editor.SelectShapes(2);
        _editor.DeleteSelection();
        Assert.True(((AutoShape)Page.Find(2)!).Text!.IsEmpty);
        _editor.DeleteSelection();
        Assert.Null(Page.Find(2));
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void AlignDistributeAndOrder()
    {
        int a = Rect(0, 0), b = Rect(1500000, 700000), c = Rect(6000000, 200000);
        _editor.SelectShapes(a, b, c);
        _editor.DistributeShapes(false);
        Assert.Equal([0L, 3000000L, 6000000L], new[] { a, b, c }.Select(i => _editor.BoxOnPage(i).X));
        _editor.AlignShapes(AlignKind.Bottom);
        Assert.All(new[] { a, b, c }, i => Assert.Equal(1200000, _editor.BoxOnPage(i).Bottom));
        _editor.SelectShapes(a);
        _editor.AlignShapes(AlignKind.Center);
        Assert.Equal(6096000, _editor.BoxOnPage(a).CenterX);
        _editor.OrderShapes(OrderMove.ToFront);
        Assert.Equal(a, Page.Shapes[^1].Id);
        _editor.OrderShapes(OrderMove.Backward);
        Assert.Equal([b, a, c], Page.Shapes.Skip(2).Select(static s => s.Id));
        _editor.OrderShapes(OrderMove.ToBack);
        Assert.Equal(a, Page.Shapes[0].Id);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void LooksAreWrittenAsTheSchemaWants()
    {
        var a = Rect(0, 0);
        _editor.SetEffects(new EffectSpec { SoftEdge = 5, Shadow = new ShadowSpec(new ObjectColor(Rgba.Black), 0.6, 4, 3, 45), Glow = (6, new ObjectColor(null, "accent3"), 0.5), Reflection = new ReflectionSpec(0.5, 0.35, 0, 0.5) });
        _editor.SetLine(new LineSpec { Width = 3, Dash = "sysDash", Fill = FillSpec.Of(new ObjectColor(Rgba.Parse("FF0000"))) });
        _editor.SetFill(new GradientFillSpec([new GradientStop(0, new ObjectColor(null, "accent1")), new GradientStop(1, new ObjectColor(null, "bg1"), 0.3)], 45));
        _editor.SetGeometry("roundRect");
        _editor.SetAdjusts(a, new Dictionary<string, double> { ["adj"] = 30000 });
        SlideDump.RoundTrip(_editor);
        var look = _editor.Resolver(Page).LookOf(Page.Find(a)!);
        Assert.Equal(("roundRect", 30000d, 3d), (look.Preset, look.Adjusts["adj"], look.Line.Width));
        Assert.IsType<GradientFill>(look.Fill);
        Assert.NotNull(look.Shadow);
        _editor.SetEffects(EffectSpec.None);
        _editor.SetShapeStyle(new ShapeStyleSpec("accent4", 5));
        look = _editor.Resolver(Page).LookOf(Page.Find(a)!);
        Assert.IsType<GradientFill>(look.Fill); // the theme's third fill
        _editor.SetLocked(true);
        _editor.SetDescription(a, "A box");
        _editor.SetName(a, "Box \"1\"");
        Assert.Equal(("A box", "Box \"1\"", ShapeLocks.Select | ShapeLocks.Move | ShapeLocks.Resize), (Page.Find(a)!.Description, Page.Find(a)!.Name, Page.Find(a)!.Locks));
        _editor.SetDescription(a, "", decorative: true);
        Assert.True(Page.Find(a)!.Decorative);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void CopiesOfConnectedShapesStickToEachOther()
    {
        int a = Rect(0, 0), b = Rect(3000000, 0);
        var c = _editor.AddConnector("straightConnector1", (0, 0), (1, 1), new Glue(a, 3), new Glue(b, 1));
        _editor.SelectShapes(a, c);
        _editor.DuplicateShapes(100000, 100000);
        var copy = Assert.IsType<ConnectorShape>(_editor.SelectedShapes[1]);
        Assert.Equal((_editor.Selection.Shapes[0], (Glue?)null), (copy.Start!.Value.Shape, copy.End));
        SlideDump.RoundTrip(_editor);
    }
}
