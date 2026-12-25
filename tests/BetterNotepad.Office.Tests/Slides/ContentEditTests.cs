using System.Buffers.Binary;
using System.IO.Compression;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Pictures made here: a PNG of one color.</summary>
internal static class TestPicture
{
    public static ImageData Png(int width, int height, byte shade = 128)
    {
        var raw = new byte[height * (width + 1)];
        for (var y = 0; y < height; y++) raw.AsSpan(y * (width + 1) + 1, width).Fill(shade);
        using var packed = new MemoryStream();
        using (var z = new ZLibStream(packed, CompressionLevel.Optimal, true)) z.Write(raw);
        using var file = new MemoryStream();
        file.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        var head = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(head, width);
        BinaryPrimitives.WriteInt32BigEndian(head.AsSpan(4), height);
        head[8] = 8; // grayscale, 8 bits
        Chunk("IHDR", head);
        Chunk("IDAT", packed.ToArray());
        Chunk("IEND", []);
        return new ImageData(file.ToArray(), ".png") { Size = (width * 0.75, height * 0.75) };

        void Chunk(string type, byte[] data)
        {
            Span<byte> four = stackalloc byte[4];
            BinaryPrimitives.WriteInt32BigEndian(four, data.Length);
            file.Write(four);
            byte[] all = [.. System.Text.Encoding.ASCII.GetBytes(type), .. data];
            file.Write(all);
            var crc = 0xFFFFFFFFu;
            foreach (var b in all)
            {
                crc ^= b;
                for (var i = 0; i < 8; i++) crc = (crc & 1) != 0 ? 0xEDB88320u ^ (crc >> 1) : crc >> 1;
            }
            BinaryPrimitives.WriteUInt32BigEndian(four, ~crc);
            file.Write(four);
        }
    }
}

public sealed class ContentEditTests : IDisposable
{
    private readonly OfficePackage _package = NewPresentation.Create();
    private readonly PresentationEditor _editor;

    public ContentEditTests() => _editor = new PresentationEditor(PresentationReader.Read(_package), _package);

    public void Dispose() => _package.Dispose();

    private Slide Page => (Slide)_editor.Page!;

    private Table Table(int id) => ((TableShape)Page.Find(id)!).Table;

    private string Layout(string type) => _editor.Presentation.Masters[0].Layouts.First(l => l.LayoutType == type).Part;

    /// <summary>Texts of the visible cells with their spans: "a(1x2) b | c".</summary>
    private string Show(int id)
    {
        var t = Table(id);
        return string.Join(" | ", Enumerable.Range(0, t.Rows.Length).Select(r => string.Join(' ', Enumerable.Range(0, t.Columns.Length).Where(c => !t[r, c].IsCovered)
            .Select(c => (t[r, c].Text.PlainText is { Length: > 0 } s ? s.Replace('\n', '¶') : "-") + (t[r, c].RowSpan * t[r, c].ColumnSpan > 1 ? $"({t[r, c].RowSpan}x{t[r, c].ColumnSpan})" : "")))));
    }

    private int Letters(int rows, int columns)
    {
        var n = 0;
        return _editor.AddTable(new TableData([.. Enumerable.Range(0, rows).Select(_ => (IReadOnlyList<CellData?>)[.. Enumerable.Range(0, columns).Select(_ => new CellData(((char)('a' + n++)).ToString()))])]));
    }

    [Fact]
    public void RowsAndColumnsRunThroughMergedCells()
    {
        var id = Letters(3, 3);
        Assert.Equal("a b c | d e f | g h i", Show(id));
        _editor.SelectCells(id, new CellRange(0, 1, 1, 2));
        _editor.MergeCells();
        Assert.Equal("a b¶c¶e¶f(2x2) | d | g h i", Show(id));
        _editor.SelectCells(id, new CellRange(1, 0));
        _editor.InsertRows(below: false);
        Assert.Equal("a b¶c¶e¶f(3x2) | - | d | g h i", Show(id));
        _editor.InsertRows(below: true);
        Assert.Equal("a b¶c¶e¶f(4x2) | - | - | d | g h i", Show(id));
        SlideDump.RoundTrip(_editor);
        _editor.SelectCells(id, new CellRange(4, 1));
        _editor.InsertColumns(right: true, 2);
        Assert.Equal("a b¶c¶e¶f(4x4) | - | - | d | g h - - i", Show(id));
        // deleting the row a merged cell begins in moves it down
        _editor.SelectCells(id, new CellRange(0, 0));
        _editor.DeleteRows();
        Assert.Equal("- b¶c¶e¶f(3x4) | - | d | g h - - i", Show(id));
        _editor.SelectCells(id, new CellRange(3, 1));
        _editor.DeleteColumns();
        Assert.Equal("- b¶c¶e¶f(3x3) | - | d | g - - i", Show(id));
        SlideDump.RoundTrip(_editor);
        _editor.SelectCells(id, new CellRange(0, 1));
        _editor.SplitCells(3, 3);
        Assert.Equal("- b¶c¶e¶f - - | - - - - | d - - - | g - - i", Show(id));
        SlideDump.RoundTrip(_editor);
        while (_editor.Undo()) ;
        Assert.Null(Page.Find(id));
    }

    [Fact]
    public void SplittingAPlainCellWidensItsNeighbors()
    {
        var id = Letters(2, 2);
        var width = Table(id).Width;
        _editor.SelectCells(id, new CellRange(0, 0));
        _editor.SplitCells(2, 2);
        Assert.Equal("a - b(2x1) | - - | c(1x2) d", Show(id));
        Assert.Equal(width, Table(id).Width);
        Assert.Equal((Table(id).Width, Table(id).Height), (Page.Find(id)!.OwnBox!.Value.Width, Page.Find(id)!.OwnBox!.Value.Height));
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void TabGoesThroughTheTableAndAddsARow()
    {
        var id = Letters(2, 2);
        Assert.True(_editor.NextCell());
        Assert.Equal((0, 1), (_editor.Selection.Text!.Value.Text.Row, _editor.Selection.Text.Value.Text.Column));
        _editor.TypeText("new");
        _editor.NextCell();
        _editor.NextCell();
        _editor.NextCell();
        Assert.Equal("a new | c d | - -", Show(id));
        Assert.Equal((2, 0), (_editor.Selection.Text!.Value.Text.Row, _editor.Selection.Text.Value.Text.Column));
        Assert.True(_editor.NextCell(back: true));
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void ATableFromElsewhereFitsTheSlide()
    {
        var id = _editor.AddTable(new TableData([.. Enumerable.Range(0, 20).Select(r => (IReadOnlyList<CellData?>)
            [new CellData(r == 0 ? "Name of the thing" : $"Thing {r}") { Bold = r == 0, ColumnSpan = r == 5 ? 2 : 1 }, r == 5 ? null : new CellData("1 234,50") { Align = TextAlign.Right, Fill = r == 3 ? new ObjectColor(Rgba.Parse("FFFF00")) : null }, new CellData("x")])]));
        var box = Page.Find(id)!.OwnBox!.Value;
        Assert.InRange(box.Bottom, 0, _editor.Presentation.SlideSize.Height);
        Assert.Equal(10515600, box.Width);
        Assert.Equal("1 234,50", Table(id)[1, 1].Text.PlainText);
        Assert.Equal(2, Table(id)[5, 0].ColumnSpan);
        Assert.Equal(TextAlign.Right, _editor.StylesOf(new TextRef(Page.Part, id, 1, 1)).Of(Table(id)[1, 1].Text.Paragraphs[0]).Align);
        SlideDump.RoundTrip(_editor);
        // one step
        _editor.Undo();
        Assert.False(_editor.CanUndo);
    }

    [Fact]
    public void BordersAreSharedWithTheNeighbors()
    {
        var id = Letters(3, 3);
        _editor.SelectCells(id, new CellRange(1, 1));
        _editor.SetCellBorders(CellBorders.Outside, new LineSpec { Width = 3, Fill = FillSpec.Of(new ObjectColor(Rgba.Parse("FF0000"))) });
        _editor.SetCellFill(FillSpec.Of(new ObjectColor(null, "accent2")));
        var look = _editor.Resolver(Page).LookOf(Table(id));
        foreach (var line in new[] { look.Vertical(1, 1), look.Vertical(1, 2), look.Horizontal(1, 1), look.Horizontal(2, 1) }) Assert.Equal((3d, "FF0000"), (line!.Width, ((SolidFill)line.Fill).Color.Hex));
        Assert.NotEqual(3, look.Vertical(0, 1)?.Width);
        Assert.NotNull(Table(id)[1, 0].Properties!.Child("a:lnR"));
        _editor.SetCellBorders(CellBorders.All, LineSpec.None);
        Assert.Null(_editor.Resolver(Page).LookOf(Table(id)).Vertical(1, 1));
        _editor.SetTableStyle("{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}");
        _editor.SetTableOptions(new TableOptions(FirstColumn: true, LastRow: true));
        _editor.SetColumnWidth(id, 0, 1000000);
        _editor.DistributeColumns();
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor));
        Assert.Contains("{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}", saved.ReadText("ppt/tableStyles.xml"));
    }

    [Fact]
    public void PicturesFillPlaceholdersAndLieWholeInOthers()
    {
        _editor.AddSlide(1, Layout("picTx"));
        _editor.SelectShapes(3);
        var id = _editor.AddPicture(TestPicture.Png(400, 100));
        Assert.Equal(3, id);
        var picture = (PictureShape)Page.Find(id)!;
        Assert.Null(picture.OwnBox);
        Assert.Equal(picture.Crop.Left, picture.Crop.Right);
        Assert.InRange(picture.Crop.Left, 0.3, 0.4); // the frame is 1.27 wide for 1 high, the picture 4
        SlideDump.RoundTrip(_editor);
        _editor.AddSlide(2, Layout("obj"));
        _editor.SelectShapes(3);
        id = _editor.AddPicture(TestPicture.Png(400, 100));
        var box = Page.Find(id)!.OwnBox!.Value;
        Assert.Equal(4, box.Width / (double)box.Height, 3);
        Assert.Equal(10515600, box.Width);
        SlideDump.RoundTrip(_editor);
        // free: its own size
        _editor.SelectPage(Page.Part);
        id = _editor.AddPicture(TestPicture.Png(400, 100));
        Assert.Equal((3810000, 952500), (Page.Find(id)!.OwnBox!.Value.Width, Page.Find(id)!.OwnBox!.Value.Height));
    }

    [Fact]
    public void AReplacedPictureKeepsItsFrameAndIsNotStretched()
    {
        var id = _editor.AddPicture(TestPicture.Png(200, 200));
        var frame = Page.Find(id)!.OwnBox;
        _editor.AdjustPicture(id, brightness: 0.2, recolor: "grayscale", transparency: 0.3);
        _editor.ReplacePicture(id, TestPicture.Png(400, 200, 40));
        var picture = (PictureShape)Page.Find(id)!;
        Assert.Equal(frame, picture.OwnBox);
        Assert.Equal((0.25, 0d, 0.25, 0d), picture.Crop);
        Assert.Contains("<a:grayscl/>", picture.Xml);
        using (var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor))) Assert.Single(saved.PartNames, static n => n.StartsWith("ppt/media/", StringComparison.Ordinal));
        _editor.ResetPicture(id, size: true);
        picture = (PictureShape)Page.Find(id)!;
        Assert.Equal((0d, 0d, 0d, 0d), picture.Crop);
        Assert.Equal((400 * 9525, 200 * 9525), (picture.OwnBox!.Value.Width, picture.OwnBox.Value.Height));
        Assert.DoesNotContain("a:lum", picture.Xml);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void StoredPicturesAreListedAndMadeSmaller()
    {
        var a = _editor.AddPicture(TestPicture.Png(1000, 500));
        _editor.CropPicture(a, 0.25, 0, 0.25, 0, new ShapeBox(0, 0, 1000000, 1000000));
        _editor.AddSlide(1, Layout("blank"));
        _editor.AddPicture(TestPicture.Png(1000, 500), new ShapeBox(0, 0, 500000, 250000));
        var use = Assert.Single(PresentationEditor.Pictures(_editor.Presentation, _package));
        Assert.Equal(((1000, 500), (2000000L, 1000000L), 2), (use.Pixels, use.Shown, use.Places.Count));
        _editor.StoreSmaller(new Dictionary<string, ImageData> { [use.Part] = TestPicture.Png(300, 150) });
        using (var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor)))
            Assert.Equal((300, 150), PresentationEditor.Pictures(PresentationReader.Read(saved), saved).Single().Pixels);
        _editor.Undo();
        Assert.Equal((1000, 500), PresentationEditor.Pictures(_editor.Presentation, _package).Single().Pixels);
    }

    [Fact]
    public void MediaIsStoredInTheFile()
    {
        var id = _editor.AddMedia(new MediaData([1, 2, 3, 4], ".mp4", true, TestPicture.Png(160, 90)));
        var m = Assert.Single(PresentationEditor.Media(_editor.Presentation, _package));
        Assert.Equal((id, true, false, "ppt/media/media1.mp4"), (m.Shape, m.IsVideo, m.IsLinked, m.Target));
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor));
        Assert.Equal("video/mp4", saved.ContentTypeOf("ppt/media/media1.mp4"));
    }

    [Theory, InlineData(ChartKind.Column), InlineData(ChartKind.Bar), InlineData(ChartKind.Line), InlineData(ChartKind.Area), InlineData(ChartKind.Pie), InlineData(ChartKind.Doughnut), InlineData(ChartKind.Scatter), InlineData(ChartKind.Radar), InlineData(ChartKind.Bubble)]
    public void ChartsKeepTheirDataInAWorkbook(ChartKind kind)
    {
        var id = _editor.AddChart(new ChartSpec { Kind = kind });
        var cells = _editor.ChartCells(id);
        SlideDump.RoundTrip(_editor);
        cells[1, 1] = 99.5;
        cells[0, 1] = "Renamed <1>";
        _editor.SetChartCells(id, cells);
        Assert.Equal(99.5, _editor.ChartCells(id)[1, 1]);
        _editor.ChangeChart(id, static c => c.SetTitle("Title"));
        Handout.Give($"chart-{kind}", SlideDump.RoundTrip(_editor));
        using (var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor)))
        {
            // the parts of earlier versions are gone, the workbook says the same as the chart
            Assert.Single(saved.PartNames, static n => n.StartsWith("ppt/charts/chart", StringComparison.Ordinal));
            var book = Assert.Single(saved.PartNames, static n => n.StartsWith("ppt/embeddings/", StringComparison.Ordinal));
            using var inner = OfficePackage.Open(saved.ReadBytes(book));
            var sheet = inner.ReadXml("xl/worksheets/sheet1.xml")!;
            Assert.Contains(sheet.Descendants(), static c => c.Name == "x:c" && c["r"] == "B2" && c.Child("x:v")?.Text == "99.5");
        }
        _editor.Undo();
        _editor.Undo();
        Assert.NotEqual(99.5, _editor.ChartCells(id)[1, 1]);
        SlideDump.RoundTrip(_editor);
    }

    /// <summary>The charts of the corpus come with workbooks of their own: only the chart's cells may change in them.</summary>
    [Fact]
    public void TheWorkbookThatIsThereKeepsTheRest()
    {
        if (SlideSamples.CorpusFiles().FirstOrDefault(static f => f.Contains("02-company", StringComparison.Ordinal)) is not { } path) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            var editor = new PresentationEditor(p, package);
            var changed = 0;
            foreach (var slide in p.Slides)
                foreach (var chart in slide.AllShapes().OfType<ChartShape>())
                {
                    editor.SelectPage(slide.Part);
                    if (editor.ChartPart(chart.Id) is null) continue;
                    var cells = editor.ChartCells(chart.Id);
                    var more = new object?[cells.GetLength(0) + 1, cells.GetLength(1)];
                    Array.Copy(cells, more, cells.Length);
                    more[cells.GetLength(0), 0] = cells[1, 0] is double ? 7.0 : "One more";
                    for (var c = 1; c < cells.GetLength(1); c++) more[cells.GetLength(0), c] = 12.0 + c;
                    editor.SetChartCells(chart.Id, more);
                    Assert.Equal(13.0, editor.ChartCells(chart.Id)[cells.GetLength(0), 1]);
                    changed++;
                }
            Assert.True(changed > 5);
            Handout.Give("charts-longer", SlideDump.RoundTrip(editor));
        }
    }
}
