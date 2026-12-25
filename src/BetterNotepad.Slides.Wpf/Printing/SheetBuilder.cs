using System.Windows;
using BetterNotepad.Office;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>Puts chosen slides on pages as the options say. Only where a text decides how many pages there are (notes, outline, comments) is anything laid out.</summary>
internal sealed class SheetBuilder
{
    /// <summary>Room at the edges: what most printers need, and PowerPoint's.</summary>
    private const double Narrow = 18, Wide = 54, StripHeight = 18, StripText = 9;

    private readonly PrintSource _source;
    private readonly SlidesPrintOptions _options;
    private readonly IReadOnlyList<int> _slides;
    private readonly CancellationToken _ct;
    private readonly Size _paper;
    private readonly double _aspect;

    /// <param name="slides">Places in the presentation, in the order they are printed.</param>
    /// <param name="ownSize">Whole slides on pages of just their size, for a PDF.</param>
    public SheetBuilder(PrintSource source, SlidesPrintOptions options, IReadOnlyList<int> slides, bool ownSize = false, CancellationToken ct = default)
    {
        (_source, _options, _slides, _ct) = (source, options, slides, ct);
        _aspect = source.SlideSize.Width / source.SlideSize.Height;
        _paper = ownSize ? source.SlideSize : Turned(options, IsLandscape(options, source));
        OwnSize = ownSize;
    }

    private bool OwnSize { get; }

    private double Margin => _options.Fill ? Narrow : Wide;

    private static Size Turned(SlidesPrintOptions o, bool landscape)
    {
        var p = PrintPaper.Of(o.Paper);
        return landscape ? new Size(p.Height, p.Width) : new Size(p.Width, p.Height);
    }

    /// <summary>The way the paper lies: as asked for, else the one that suits the pages.</summary>
    public static bool IsLandscape(SlidesPrintOptions o, PrintSource source) => o.Layout switch
    {
        PrintedLayout.Notes => source.NotesSize.Width > source.NotesSize.Height,
        PrintedLayout.Outline => o.Landscape == true,
        _ => o.Landscape ?? SlideWidth(o, source, true) > SlideWidth(o, source, false) * 1.001,
    };

    /// <summary>How wide slides come out on the paper lying one way or the other.</summary>
    public static double SlideWidth(SlidesPrintOptions o, PrintSource source, bool landscape)
    {
        var b = new SheetBuilder(source, o with { Landscape = landscape }, [0]);
        return o.Layout == PrintedLayout.Notes ? 0 : b.Cells(b.Area()).Slide.Width;
    }

    public List<SlideSheet> Build()
    {
        var sheets = _options.Layout switch
        {
            PrintedLayout.Notes => Notes(),
            PrintedLayout.Outline => Outline(),
            _ => Slides(),
        };
        if (_options.Comments && _slides.Any(i => _source.Presentation.Slides[i].Comments.Length > 0)) sheets.AddRange(Comments());
        if (_options.Layout != PrintedLayout.Slides)
            for (var i = 0; i < sheets.Count; i++) Strips(sheets[i], i + 1);
        return sheets;
    }

    private SlideSheet Sheet() => new(_source, _options, _paper.Width, _paper.Height);

    // ───────────── slides, one or several ─────────────

    /// <summary>Where slides may be: inside the edges, without the strips of header and footer.</summary>
    private Rect Area()
    {
        if (OwnSize) return new Rect(_paper);
        var m = Margin;
        if (_options.Layout == PrintedLayout.Slides) return new Rect(m, m, _paper.Width - 2 * m, _paper.Height - 2 * m);
        double top = Above ? Math.Max(m, Narrow + StripHeight) : m, bottom = Below ? Math.Max(m, Narrow + StripHeight) : m;
        return new Rect(m, top, _paper.Width - 2 * m, _paper.Height - top - bottom);
    }

    private bool Above => _options.Layout != PrintedLayout.Slides && (_options.Header.Length > 0 || _options.Date);
    private bool Below => _options.Layout != PrintedLayout.Slides && (_options.Footer.Length > 0 || _options.PageNumbers);

    private double Caption => _options is { Layout: PrintedLayout.Handouts, SlideNumbers: true } ? 13 : 0;

    private readonly record struct Grid(int Columns, int Rows, Size Slide, Size Cell);

    private Grid Cells(Rect area)
    {
        var gap = Gap;
        if (_options.Layout != PrintedLayout.Handouts) return Try(1, 1);
        switch (_options.PerPage)
        {
            case 1: return Try(1, 1);
            case 3:
                // the right part is for writing
                var three = Try(1, 3);
                var width = Math.Min(three.Slide.Width, area.Width * 0.56);
                return three with { Slide = new Size(width, width / _aspect) };
            case 9: return Try(3, 3);
            case var n when !_options.Fill: return n == 6 && _paper.Width > _paper.Height ? Try(3, 2) : n == 2 && _paper.Width > _paper.Height ? Try(2, 1) : Try(n == 2 ? 1 : 2, n == 6 ? 3 : 2);
            case var n:
                // whichever arrangement makes them largest; nearly as large in a square one is better to look at
                Grid best = default;
                for (var columns = 1; columns <= n; columns++)
                {
                    if (n % columns != 0) continue;
                    var g = Try(columns, n / columns);
                    var better = g.Slide.Width / Math.Max(best.Slide.Width, 0.001);
                    if (best.Columns == 0 || better > 1.06 || better > 0.94 && Math.Abs(g.Columns - g.Rows) < Math.Abs(best.Columns - best.Rows)) best = g;
                }
                return best;
        }

        Grid Try(int columns, int rows)
        {
            double w = (area.Width - (columns - 1) * gap) / columns, h = (area.Height - (rows - 1) * gap) / rows, room = Math.Max(10, h - Caption), slide = Math.Min(w, room * _aspect);
            // without filling the paper a single slide keeps its size
            if (!_options.Fill && columns * rows == 1 && !OwnSize) slide = Math.Min(slide, _source.SlideSize.Width);
            return new Grid(columns, rows, new Size(slide, slide / _aspect), new Size(w, h));
        }
    }

    private double Gap => _options.Fill ? 12 : 24;

    private List<SlideSheet> Slides()
    {
        var area = Area();
        var grid = Cells(area);
        int per = grid.Columns * grid.Rows, count = (_slides.Count + per - 1) / per;
        var lined = _options is { Layout: PrintedLayout.Handouts, PerPage: 3 };
        var sheets = new List<SlideSheet>(count);
        for (var s = 0; s < count; s++)
        {
            var sheet = Sheet();
            for (var i = 0; i < per && s * per + i < _slides.Count; i++)
            {
                var (column, row) = _options.Down ? (i / grid.Rows, i % grid.Rows) : (i % grid.Columns, i / grid.Columns);
                double x = area.X + column * (grid.Cell.Width + Gap), y = area.Y + row * (grid.Cell.Height + Gap);
                var at = new Rect(lined ? x : x + (grid.Cell.Width - grid.Slide.Width) / 2, y + (grid.Cell.Height - Caption - grid.Slide.Height) / 2, grid.Slide.Width, grid.Slide.Height);
                var index = _slides[s * per + i];
                sheet.Slides.Add(new PlacedSlide(index, at));
                if (Caption > 0) sheet.Texts.Add(Line(_source.NumberOf(index), StripText, "ctr", at.X, at.Bottom + 2.5, at.Width));
                if (!lined) continue;
                double left = at.Right + 20, step = Math.Max(16, at.Height / Math.Floor(Math.Max(1, at.Height / 21)));
                for (var line = at.Y + step; line <= at.Bottom + 0.5; line += step) sheet.Rules.Add((new Point(left, line), new Point(area.Right, line)));
            }
            sheets.Add(sheet);
        }
        return sheets;
    }

    // ───────────── notes ─────────────

    private List<SlideSheet> Notes()
    {
        var sheets = new List<SlideSheet>();
        var size = _source.NotesSize;
        double top = Above ? Narrow + StripHeight : Narrow, bottom = Below ? Narrow + StripHeight : Narrow;
        // the notes page has room of its own at its edges: header and footer stand in it
        var k = Math.Min(_paper.Width / size.Width, _paper.Height / size.Height);
        if (!_options.Fill) k = Math.Min(k, 1);
        double x = (_paper.Width - size.Width * k) / 2, y = (_paper.Height - size.Height * k) / 2;
        var toPage = new System.Windows.Media.Matrix(k, 0, 0, k, x, y);
        double limit = (_paper.Height - bottom - y) / k, start = Math.Max((top - y) / k, 36);
        foreach (var index in _slides)
        {
            _ct.ThrowIfCancellationRequested();
            var slide = _source.Presentation.Slides[index];
            var sheet = Sheet();
            sheets.Add(sheet);
            var box = PictureBox(slide.Notes, size);
            box = Rect.Transform(box, toPage);
            // never stretched, also when the slide's size was changed after the notes were made
            var w = Math.Min(box.Width, box.Height * _aspect);
            sheet.Slides.Add(new PlacedSlide(index, new Rect(box.X + (box.Width - w) / 2, box.Y + (box.Height - w / _aspect) / 2, w, w / _aspect)));
            if (slide.Notes is not { } notes) continue;
            sheet.Notes = new PlacedNotes(notes, toPage, null, 0, true);
            if (_source.Scene(notes).Shapes.FirstOrDefault(static s => s.Shape.Placeholder?.Type == "body" && s.Text is not null) is not { Text: { } text } body) continue;
            var down = body.TextToShape * body.ToPage;
            if (Math.Abs(down.M12) > 1e-6 || Math.Abs(down.M21) > 1e-6) continue;
            var lines = text.Lines.Select(l => Rect.Transform(l.Box, down)).ToList();
            if (lines.Count == 0 || lines[^1].Bottom <= limit) continue;
            // more than fits below the slide: it goes on on pages of its own
            for (int first = 0, part = 0; first < lines.Count; part++)
            {
                double up = part == 0 ? 0 : lines[first].Top - start;
                var last = first + 1;
                while (last < lines.Count && lines[last].Bottom - up <= limit) last++;
                var piece = new PlacedNotes(notes, toPage, (lines[first].Top, lines[last - 1].Bottom), up, part == 0);
                if (part == 0) sheet.Notes = piece;
                else sheets.Add(new SlideSheet(_source, _options, _paper.Width, _paper.Height) { Notes = piece, Continues = true });
                first = last;
            }
        }
        return sheets;
    }

    /// <summary>Where the slide stands on its notes page: as the page or its master says, else in PowerPoint's usual place.</summary>
    private Rect PictureBox(NotesPage? notes, Size size)
    {
        var p = _source.Presentation;
        foreach (var page in new SlidePage?[] { notes, p.NotesMaster })
            if (page?.FindPlaceholder("sldImg") is { } shape && PageResolver.Of(p, page).BoxOf(shape) is { Width: > 0, Height: > 0 } b)
                return new Rect(b.X / Units.EmuPerPoint, b.Y / Units.EmuPerPoint, b.Width / Units.EmuPerPoint, b.Height / Units.EmuPerPoint);
        return new Rect(size.Width * 0.1, size.Height * 0.125, size.Width * 0.8, size.Height * 0.34);
    }

    // ───────────── words ─────────────

    private TextColumn Column()
    {
        var m = _options.Fill ? 36 : Wide;
        return new TextColumn(Math.Max(m, Above ? Narrow + StripHeight + 6 : 0), _paper.Height - Math.Max(m, Below ? Narrow + StripHeight + 6 : 0));
    }

    private List<SlideSheet> Outline()
    {
        var m = _options.Fill ? 36.0 : Wide;
        var column = Column();
        var sheets = new List<SlideSheet>();
        foreach (var index in _slides)
        {
            _ct.ThrowIfCancellationRequested();
            var before = column.Placed.Count;
            column.Add(OutlinePages.Write(_source, index, _paper.Width - 2 * m), m, 11, 1);
            Take(sheets, column, before, index);
        }
        return sheets;
    }

    private List<SlideSheet> Comments()
    {
        var m = _options.Fill ? 36.0 : Wide;
        var column = Column();
        var sheets = new List<SlideSheet>();
        CommentPages.Write(_source, _slides, column, m, _paper.Width - 2 * m);
        Take(sheets, column, 0, null);
        foreach (var s in sheets) s.Continues = true;
        return sheets;
    }

    private void Take(List<SlideSheet> sheets, TextColumn column, int from, int? index)
    {
        for (var i = from; i < column.Placed.Count; i++)
        {
            var (page, lines, begins) = column.Placed[i];
            while (sheets.Count <= page) sheets.Add(Sheet());
            sheets[page].Texts.Add(lines);
            if (begins && index is { } slide) sheets[page].Words.Add((slide, lines.At.Y + lines.From));
        }
    }

    // ───────────── header and footer ─────────────

    private void Strips(SlideSheet sheet, int number)
    {
        double left = Math.Max(Margin, 24), width = _paper.Width - 2 * left, half = width / 2 - 6, up = Narrow, down = _paper.Height - Narrow - 11;
        if (_options.Header.Length > 0) sheet.Texts.Add(Line(_options.Header, StripText, "l", left, up, _options.Date ? half : width));
        if (_options.Date) sheet.Texts.Add(Line(_source.Now.ToString("d", _source.Labels.Culture), StripText, "r", left + width - half, up, half));
        if (_options.Footer.Length > 0) sheet.Texts.Add(Line(_options.Footer, StripText, "l", left, down, _options.PageNumbers ? half : width));
        if (_options.PageNumbers) sheet.Texts.Add(Line(number.ToString(_source.Labels.Culture), StripText, "r", left + width - half, down, half));
    }

    /// <summary>One line; what does not fit is cut off.</summary>
    private PlacedLines Line(string text, double size, string align, double x, double y, double width)
    {
        var flow = _source.Write(PrintSource.Paragraph(PrintSource.Run(text, size), align), width);
        return new PlacedLines(flow, new Point(x, y), 0, flow.Lines[0].Box.Bottom);
    }
}
