using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>
/// The footnotes at the end of a page: how much room they need while the text is filled in, and their final places. Since Word 2013
/// all notes of a page share one area, spread evenly over the columns of the section with the first note; before, every column had
/// its own (an area with one column).
/// </summary>
internal sealed class NoteArea(LayoutContext x, FlowFiller filler, NoteRest? rest) : INoteRoom
{
    private readonly Dictionary<(int Id, double Width), FillResult> _whole = [];
    private readonly Dictionary<(string Notes, bool Least), double> _spread = [];
    private readonly List<int> _notes = [];
    private IReadOnlyList<(double Left, double Width)> _columns = [];
    private double _reserved, _slack, _cap = double.PositiveInfinity;
    private FillResult? _separator;

    /// <summary>A note, or the part of one in a column: its left edge on the page, its top from that of the area.</summary>
    public readonly record struct Piece(StoryId Story, FillResult Content, double Left, double Top);

    /// <summary>The columns the notes stand in, with their left edges on the page. They stay as they are once there is a note.</summary>
    public IReadOnlyList<(double Left, double Width)> Columns
    {
        get => _columns;
        set
        {
            if (_columns.Count == 0 || !Used) (_columns, _separator) = (value, null);
        }
    }

    /// <summary>The notes taken in so far.</summary>
    public IReadOnlyList<int> Notes => _notes;

    /// <summary>Notes that would push their own line off the page: they go to the next one with it.</summary>
    public HashSet<int> Away { get; } = [];

    /// <summary>Notes stand here already.</summary>
    public bool Used => rest is not null || _notes.Count > 0;

    /// <summary>How many notes were taken in so far.</summary>
    public int Count => _notes.Count;

    public bool Continued => rest is not null;

    /// <summary>Begins to fill columns of text: back to the first notes, with a height that is needed at least.</summary>
    /// <param name="slack">How far the text has to end above the page's end anyway: notes may use that room.</param>
    public void Begin(int notes, double reserved, double slack)
    {
        _notes.RemoveRange(notes, _notes.Count - notes);
        (_reserved, _slack, _cap) = (reserved, slack, double.PositiveInfinity);
    }

    /// <summary>Takes in the notes of a column of text that is filled.</summary>
    /// <param name="room">What the column leaves free: notes that need more go on on the next page.</param>
    public void Add(IReadOnlyList<int> notes, double room)
    {
        _notes.AddRange(notes);
        if (notes.Count > 0 && Needed(_notes, false) > room + 0.01) _cap = Math.Max(0, room);
    }

    /// <summary>The height of all notes taken in.</summary>
    public double Height => Math.Min(_cap, Needed(_notes, false));

    public double HeightWith(IReadOnlyList<int> notes, bool least)
    {
        var h = notes.Count == 0 ? Height : double.IsPositiveInfinity(_cap) && !(Away.Count > 0 && notes.Any(Away.Contains)) ? Needed(_notes.Count == 0 ? notes : [.. _notes, .. notes], least) : double.PositiveInfinity;
        return Math.Max(0, Math.Max(h, _reserved) - _slack);
    }

    /// <summary>Places the notes into a height; what does not fit goes on on the next page.</summary>
    public (List<Piece> Pieces, double Height, NoteRest? Left) Place(double room)
    {
        if (!Used) return ([], 0, null);
        var separator = Separator();
        var needed = Needed(_notes, false);
        var (pieces, height, left) = Flow(_notes, false, (needed <= room + 0.01 ? needed : room) - separator.Height);
        for (var i = 0; i < pieces.Count; i++) pieces[i] = pieces[i] with { Top = pieces[i].Top + separator.Height };
        pieces.Insert(0, new Piece(SeparatorStory()?.Id ?? default, separator, Columns[0].Left, 0));
        return (pieces, height + separator.Height, left);
    }

    /// <param name="least">Of the last note only the first line has to stand here.</param>
    private double Needed(IReadOnlyList<int> notes, bool least)
    {
        if (rest is null && notes.Count == 0) return 0;
        var h = Separator().Height;
        if (Columns.Count == 1) return h + Flow(notes, least, double.PositiveInfinity).Height;
        var key = (string.Join(',', notes), least);
        if (_spread.TryGetValue(key, out var known)) return h + known;
        // the lowest height all of them fit into
        double low = 0, high = Flow(notes, least, double.PositiveInfinity).Height, best = high;
        while (high - low > 0.05)
        {
            var middle = (low + high) / 2;
            var trial = Flow(notes, least, middle);
            if (trial.Left is null) (high, best) = (middle, trial.Height);
            else low = middle;
        }
        return h + (_spread[key] = best);
    }

    /// <summary>Lets the notes flow through the columns, each of them so high.</summary>
    private (List<Piece> Pieces, double Height, NoteRest? Left) Flow(IReadOnlyList<int> notes, bool least, double height)
    {
        var pieces = new List<Piece>();
        var all = new List<(int Id, FlowPos Pos)>();
        for (var n = rest; n is not null; n = n.More) all.Add((n.Id, n.Pos));
        foreach (var n in notes) all.Add((n, FlowPos.Start));
        double y = 0, lowest = 0;
        var c = 0;
        ParaFormat? above = null;
        for (var i = 0; i < all.Count; i++)
        {
            var (id, pos) = all[i];
            var first = least && i == all.Count - 1;
            while (true)
            {
                var (left, width) = Columns[c];
                var r = pos.Equals(FlowPos.Start) ? Whole(id, width) : Fill(id, pos, width, double.PositiveInfinity);
                double gap = Gap(above, r), needed = first ? FirstLine(r) : r.Height;
                if (y + gap + needed <= height + 0.01)
                {
                    pieces.Add(new Piece(StoryId.Footnote(id), r, left, y + gap));
                    y += gap + needed;
                    lowest = Math.Max(lowest, y);
                    above = r.Last;
                    break;
                }
                if (!first && height - y - gap > 1 && Fill(id, pos, width, height - y - gap) is { IsEmpty: false, Next: { } go } part)
                {
                    pieces.Add(new Piece(StoryId.Footnote(id), part, left, y + gap));
                    lowest = Math.Max(lowest, y + gap + part.Height);
                    pos = go;
                }
                if (++c < Columns.Count)
                {
                    (y, above) = (0, null);
                    continue;
                }
                NoteRest? more = null;
                for (var k = all.Count - 1; k > i; k--) more = new NoteRest(all[k].Id, all[k].Pos, more);
                return (pieces, lowest, new NoteRest(id, pos, more));
            }
        }
        return (pieces, lowest, null);
    }

    private double Gap(ParaFormat? above, FillResult r) => above is null || r.Items.Count == 0 || r.Items[0] is not PlacedParagraph p ? 0 : ParagraphSpacing.Between(x, above, p.Text.Format);

    private static double FirstLine(FillResult r) => r.Items.Count > 0 && r.Items[0] is PlacedParagraph { Lines.Count: > 0 } p ? p.Lines[0].Top + p.Lines[0].Line.Height : r.Height;

    private FillResult Whole(int id, double width) => _whole.TryGetValue((id, width), out var r) ? r : _whole[(id, width)] = Fill(id, FlowPos.Start, width, double.PositiveInfinity);

    private FillResult Fill(int id, FlowPos pos, double width, double height)
    {
        if (x.Document.Get(StoryId.Footnote(id)) is not { } story) return new FillResult { Width = width };
        var before = x.Story;
        x.Story = story;
        try
        {
            return filler.Fill(story.Blocks, pos, new FillArea { Width = width, Height = height, Below = true, KeepTopSpace = pos.AtBlockStart });
        }
        finally
        {
            x.Story = before;
        }
    }

    private Story? SeparatorStory()
    {
        var type = rest is null ? "separator" : "continuationSeparator";
        foreach (var s in x.Document.Stories.Values)
            if (s.Id.Kind == StoryKind.Footnote && s.NoteType == type) return s;
        return null;
    }

    /// <summary>The line above the notes stands in a paragraph of its own, which the document may format.</summary>
    private FillResult Separator()
    {
        if (_separator is not null) return _separator;
        var story = SeparatorStory();
        IReadOnlyList<Block> blocks = story is null ? [new Paragraph { Text = "", Runs = [] }] : story.Blocks;
        var r = filler.Fill(blocks, FlowPos.Start, new FillArea { Width = Columns[0].Width, KeepTopSpace = true });
        r.Height += r.SpaceBelow;
        return _separator = r;
    }
}
