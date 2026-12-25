using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Parts;
using Grid = System.Windows.Controls.Grid;

namespace BetterNotepad.Word.Wpf.View;

// What Word leaves to its users to puzzle out: numbers from a certain page on, one page sideways, empty pages that will not go, stale
// fields, what an automatic correction did, what a click on a list number could do.
public sealed partial class WordView
{
    // ───────────── places of pages ─────────────

    /// <summary>The first caret place of the text on a page; for a page without any the first one behind it, null = the end.</summary>
    private DocPosition? TopOf(DocumentLayout l, int page)
    {
        for (var i = page; i < l.Pages.Count; i++)
            foreach (var line in l.Pages[i].Lines)
                if (line.Paragraph is { Repeated: false } p && p.Story.Kind == StoryKind.Body) return p.Path.InTable ? Document.FirstIn(p.Story, BlockPath.Of(p.Path.Top).CellOf(p.Path[1], 0)) : p.At(line.Start);
        return null;
    }

    private int CaretPage => _page < _host.Pages.Count && CaretPlace is { } c ? c.Page : CurrentPage;

    // ───────────── page numbers from a page on, one page sideways ─────────────

    private static readonly NumberPlace[] NumberPlaces = [NumberPlace.BottomCenter, NumberPlace.BottomRight, NumberPlace.BottomLeft, NumberPlace.TopCenter, NumberPlace.TopRight, NumberPlace.TopLeft];

    private void OpenNumberFromForm()
    {
        _host.WaitForPages();
        if (Layout is not { } l) return;
        var now = Editor.PageNumbers();
        OpenForm(new FormSpec(Labels["numberfrom.title"],
            [
                Number("page", "numberfrom.page", CaretPage + 1, 1, Math.Max(1, _host.Pages.Count)), Number("first", "numberfrom.first", now?.FirstNumber ?? 1, 0, 9999), new FormChoice("format", Labels["number.format"], NumberSamples[..5], Math.Max(0, Array.IndexOf(NumberFormats, now?.Format ?? "decimal"))),
                Choice("place", "numberfrom.place", ["place.bottom.center", "place.bottom.right", "place.bottom.left", "place.top.center", "place.top.right", "place.top.left"], Array.IndexOf(NumberPlaces, now?.Place ?? NumberPlace.BottomCenter)),
                new FormCheck("title", Labels["numberfrom.title.off"], now is null || !now.AlsoOnTitlePage), new FormNote(Labels["numberfrom.note"]),
            ], Labels["ok"], v =>
            {
                if (TopOf(l, (int)(double)v["page"] - 1) is not { } from) return;
                LeaveHeader();
                Edit(() => Editor.NumberPagesFrom(new PageNumbering(from) { FirstNumber = (int)(double)v["first"], Format = NumberFormats[(int)v["format"]], Place = NumberPlaces[(int)v["place"]], AlsoOnTitlePage = !(bool)v["title"] }));
            }));
    }

    /// <summary>The page with the caret gets the other orientation; the pages around stay.</summary>
    private void TurnPage()
    {
        LeaveHeader();
        _host.WaitForPages();
        if (Layout is not { Complete: true } l || CaretPage is var page && page >= l.Pages.Count || TopOf(l, page) is not { } top) return;
        var sideways = l.Pages[page].Width <= l.Pages[page].Height;
        int first = page, last = page;
        // text of an upright page fills more than one turned one: they stand up again together
        bool Differs(int i) => i >= 0 && i < l.Pages.Count && l.Pages[i].Width > l.Pages[i].Height == sideways;
        while (first > 0 && l.Pages[first - 1].SectionIndex == l.Pages[page].SectionIndex) first--;
        while (last + 1 < l.Pages.Count && l.Pages[last + 1].SectionIndex == l.Pages[page].SectionIndex) last++;
        if (!Differs(first - 1) && !Differs(last + 1)) first = last = page;
        else if (TopOf(l, first) is { } start) top = start;
        Edit(() => Editor.TurnPages(new DocRange(top, last + 1 < l.Pages.Count ? TopOf(l, last + 1) ?? Document.End(StoryId.Body) : Document.End(StoryId.Body)), sideways));
    }

    // ───────────── fields before saving and printing ─────────────

    /// <summary>
    /// Brings contents, captions, references and page numbers up to date with the pages as they are now. The app calls it before saving,
    /// printing and PDF. An unedited document stays unedited; the scroll place and caret stay; it belongs to the last undo step.
    /// </summary>
    public async Task RefreshFieldsAsync()
    {
        CloseMath(true);
        if (!Editor.IsModified || !CanEdit || _released || _disposed) return;
        // a longer table of contents moves pages: then the numbers are looked up once more
        for (var round = 0; round < 3; round++)
        {
            await _host.WhenComplete();
            if (_disposed || _released) return;
            if (!Editor.UpdateFields(PageTextOf, _host.Pages.Count).Changed) return;
        }
    }

    private HashSet<string>? _bookmarks;
    private WordDocument? _bookmarksOf;

    /// <summary>References on a page whose target is gone: the stretch of the paragraph that shows them.</summary>
    private IEnumerable<(ParagraphBox Box, int From, int To)> BrokenReferences(PageLayout page)
    {
        foreach (var box in page.AllParagraphs)
        {
            var marks = box.Paragraph.Marks;
            if (box.Repeated || marks.Length == 0) continue;
            foreach (var m in marks)
            {
                if (m.Mark.Kind != MarkKind.FieldStart || m.Mark.FieldType is not ("REF" or "PAGEREF" or "NOTEREF")) continue;
                if (_bookmarksOf != Document)
                {
                    _bookmarks = Editor.Bookmarks(hidden: true).Select(static b => b.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
                    _bookmarksOf = Document;
                }
                var words = m.Mark.Value!.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                if (words.Length < 2 || _bookmarks!.Contains(words[1])) continue;
                var end = marks.FirstOrDefault(x => x.Mark.Kind == MarkKind.FieldEnd && x.Mark.Id == m.Mark.Id);
                if (end.Mark is not null && end.Offset > m.Offset) yield return (box, m.Offset, end.Offset);
            }
        }
    }

    private void PaintBroken(DrawingContext dc, PageLayout page, Skin skin)
    {
        Pen? dots = null;
        foreach (var (box, from, to) in BrokenReferences(page))
        {
            if (dots is null)
            {
                dots = new Pen(_surface.Paper.IsDark ? skin.Warning : Handles.Amber, 1.1) { DashStyle = new DashStyle([0.1, 2], 0), DashCap = PenLineCap.Round };
                dots.Freeze();
            }
            var pen = dots;
            In(dc, box, () =>
            {
                foreach (var line in box.Lines)
                    foreach (var r in line.Cover(from, to))
                        if (r.Width > 1) dc.DrawLine(pen, new Point(r.Left, line.Baseline + 2.4), new Point(r.Right, line.Baseline + 2.4));
            });
        }
    }

    // ───────────── short words at line ends ─────────────

    /// <summary>"i", "w", "z" no longer stay alone at the end of a line; a toast tells how many and takes it back.</summary>
    private void BindShortWords()
    {
        var n = 0;
        Edit(() => n = Editor.BindShortWords(LanguageAt(Editor.Caret) ?? (Labels.Polish ? "pl" : "en"), Editor.Selection.IsEmpty ? null : Editor.Selection));
        if (n == 0)
        {
            _services.Notify(Labels["shortwords.none"], false);
            return;
        }
        var made = Document;
        if (_services.Offer is { } offer) offer(Labels.Count("shortwords.done", n), Labels["undo"], () =>
        {
            if (Document == made) RunCommand("word.undo");
        });
        else _services.Notify(Labels.Count("shortwords.done", n), false);
    }

    // ───────────── empty pages ─────────────

    private readonly Dictionary<int, (Border Card, BlankPageCause Cause)> _blankCards = [];

    internal IReadOnlyDictionary<int, (Border Card, BlankPageCause Cause)> BlankPages => _blankCards;

    /// <summary>The page the user is just writing on: a card there would answer a question nobody asked.</summary>
    private int _busyPage = -1;

    /// <summary>What makes a page empty; null = there is something on it.</summary>
    private BlankPageCause? BlankCause(DocumentLayout l, int page)
    {
        var p = l.Pages[page];
        if (p.Tables.Count > 0 || p.Floats.Any(static f => !f.InHeaderOrFooter) || p.Lines.Any(static x => x.Paragraph.Story.Kind is StoryKind.Body or StoryKind.Footnote or StoryKind.Endnote && (x.Paragraph.Label is { Length: > 0 } || x.ToString().AsSpan().Trim().Length > 0))) return null;
        var next = page + 1 < l.Pages.Count ? TopOf(l, page + 1) : null;
        return (TopOf(l, page) ?? next) is { } first ? Editor.FindBlankPageCause(first, next) : null;
    }

    private void UpdateBlankCards(bool rebuild)
    {
        if (rebuild)
        {
            foreach (var (card, _) in _blankCards.Values) _overlay.Children.Remove(card);
            _blankCards.Clear();
        }
        if (!CanEdit || _options.Compact || _drag is not null || _preview is not null || Layout is not { Complete: true } l || l.Document != Document || l.Pages.Count < 2) return;
        var (first, last) = _surface.Visible;
        foreach (var i in _blankCards.Keys.Where(i => i < first || i > last || i == _busyPage).ToList())
        {
            _overlay.Children.Remove(_blankCards[i].Card);
            _blankCards.Remove(i);
        }
        for (var i = first; i <= last && i < l.Pages.Count; i++)
        {
            if (i == _busyPage) continue;
            if (!_blankCards.TryGetValue(i, out var have))
            {
                if (BlankCause(l, i) is not { } cause) continue;
                have = (BlankCard(cause), cause);
                _blankCards[i] = have;
                _overlay.Children.Insert(0, have.Card);
            }
            have.Card.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            var r = _surface.RectOf(i);
            Canvas.SetLeft(have.Card, Math.Round(r.X + (r.Width - have.Card.DesiredSize.Width) / 2));
            Canvas.SetTop(have.Card, Math.Round(r.Y + (r.Height - have.Card.DesiredSize.Height) / 2));
        }
    }

    private Border BlankCard(BlankPageCause cause)
    {
        var why = cause.Kind switch
        {
            BlankPageKind.PageBreak => Labels["blank.break"], BlankPageKind.SectionBreak => Labels["blank.section"], BlankPageKind.PageBreakBefore => Labels["blank.before"], BlankPageKind.ParagraphAfterTable => Labels["blank.table"], _ => Labels.Count("blank.paragraphs", Math.Max(1, cause.Paragraphs)),
        };
        var text = new StackPanel { Margin = new Thickness(6, 2, 14, 3) };
        text.Children.Add(Look.Text(Labels["blank.title"], 12.5, semi: true));
        text.Children.Add(Look.Text(why, Txt.Label, "Brush.TextDim"));
        var remove = Look.Button(Labels["blank.remove"], () => RemoveBlank(cause));
        remove.VerticalAlignment = VerticalAlignment.Center;
        remove.Focusable = false;
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        row.Children.Add(text);
        row.Children.Add(remove);
        var card = Look.Panel(row, 8, 11);
        card.Opacity = 0.94;
        return card;
    }

    private void RemoveBlank(BlankPageCause cause)
    {
        if (!Writable()) return;
        ForgetPaste();
        // the view stays where it is: the page simply closes up
        Editor.RemoveBlankPage(cause);
        FocusDocument();
    }

    /// <summary>The command: the empty page with the caret, else the first one there is.</summary>
    private void RemoveBlankPage()
    {
        _host.WaitForPages();
        if (Layout is not { Complete: true } l) return;
        var page = CaretPage;
        var cause = page < l.Pages.Count ? BlankCause(l, page) : null;
        for (var i = 0; cause is null && i < l.Pages.Count; i++) cause = BlankCause(l, i);
        if (cause is null) _services.Notify(Labels["blank.none"], false);
        else Editor.RemoveBlankPage(cause);
    }

    // ───────────── list numbers ─────────────

    /// <summary>The list level whose numbers are lit because one of them was clicked.</summary>
    private (int NumId, int Level)? _litLevel;

    private bool PressNumber(int page, Point p)
    {
        if (!CanEdit || Layout is not { } l) return false;
        foreach (var box in l.Pages[page].AllParagraphs)
        {
            if (box.Repeated || box.Label is not { Length: > 0 } || box.LabelBounds.IsEmpty || box.Format.NumId <= 0) continue;
            var area = box.LabelBounds;
            area.Inflate(2, 1);
            if (!area.Contains(box.FromPage(p))) continue;
            Select(new DocRange(box.At(0)));
            _litLevel = (box.Format.NumId, box.Format.NumLevel);
            _surface.RedrawOver();
            var bullet = box.Format.List?.Format == "bullet";
            var menu = new RibbonPopup(bullet ? Rows(E("word.list.dialog", "bullets"), E("word.bullets", "eraser"))
                : Rows(E("word.numbering.restart", "numbering"), E("word.numbering.continue", "numbering"), E("word.numbering.value", "page.number"), RibbonEntry.Line, E("word.list.dialog", "numbering")));
            void Unlit()
            {
                _menu.Popups.AllClosed -= Unlit;
                _litLevel = null;
                _surface.RedrawOver();
            }
            if (!HasWindow) return true;
            _menu.Popups.AllClosed += Unlit;
            OpenPopup(menu, _surface, _surface.ToSurface(page, box.OnPage(area)));
            return true;
        }
        return false;
    }

    private void PaintLitNumbers(DrawingContext dc, PageLayout page, Skin skin)
    {
        if (_litLevel is not { } lit) return;
        foreach (var box in page.AllParagraphs)
        {
            if (box.LabelBounds.IsEmpty || box.Format.NumId != lit.NumId || box.Format.NumLevel != lit.Level) continue;
            var r = box.LabelBounds;
            r.Inflate(2, -0.5);
            In(dc, box, () => dc.DrawRoundedRectangle(skin.AccentSoft, null, r, 2, 2));
        }
    }

    // ───────────── automatic corrections ─────────────

    private enum CorrectionKind { Quotes, Dash, Capital, Link, List }

    /// <summary>The last automatic correction: what stands there now and what was typed.</summary>
    private sealed record Correction(CorrectionKind Kind, DocPosition At, string Shown, string Typed);

    private Correction? _correction;
    private Border? _correctionCard;

    private void Corrected(CorrectionKind kind, DocPosition at, string shown, string typed)
    {
        _correction = new Correction(kind, at, shown, typed);
        HideCorrectionCard();
    }

    /// <summary>Is the correction still there, at its place?</summary>
    private bool HasCorrection => _correction is { } c && CanEdit && Document.IsValid(c.At) && Document.ParagraphAt(c.At).Text.AsSpan(c.At.Offset).StartsWith(c.Shown, StringComparison.Ordinal)
        && (c.Kind != CorrectionKind.List || Document.Styles.Resolve(Document.ParagraphAt(c.At).Props).NumId > 0);

    private Rect? CorrectionArea(DocumentLayout l, out int page)
    {
        page = -1;
        if (_correction is not { } c || !HasCorrection || l.Document != Document || l.Find(c.At, false, _page) is not { } line) return null;
        page = line.Page;
        if (c.Kind == CorrectionKind.List) return line.Line.Paragraph.LabelBounds is { IsEmpty: false } label ? line.Line.Paragraph.OnPage(label) : null;
        var r = line.Line.Cover(c.At.Offset, c.At.Offset + c.Shown.Length).FirstOrDefault();
        return r.Width > 0 ? line.Line.Paragraph.OnPage(r) : null;
    }

    private void PaintCorrection(DrawingContext dc, PageLayout page, Skin skin)
    {
        if (_correction is null || Layout is not { } l || CorrectionArea(l, out var at) is not { } r || at != page.Index) return;
        var a = Skin.ColorOf(skin.Accent);
        dc.DrawRoundedRectangle(Skin.Solid(Color.FromArgb(0x9A, a.R, a.G, a.B)), null, new Rect(r.X, r.Bottom - 1.2, Math.Clamp(r.Width, 4, 12), 1.5), 0.7, 0.7);
    }

    /// <summary>The pointer is over the small line: what was done, and two ways out.</summary>
    private void HoverCorrection(int page, Point p)
    {
        if (_correction is not { } c || Layout is not { } l || CorrectionArea(l, out var at) is not { } r || at != page)
        {
            HideCorrectionCard();
            return;
        }
        r.Inflate(3, 3);
        if (!r.Contains(p))
        {
            if (_correctionCard is { IsMouseOver: false }) HideCorrectionCard();
            return;
        }
        if (_correctionCard is not null) return;
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        row.Children.Add(Look.Row(Look.Text(Labels["correction.undo"]), RevertCorrection));
        row.Children.Add(Look.Line(true));
        row.Children.Add(Look.Row(Look.Text(Labels["correction.never"]), () =>
        {
            RevertCorrection();
            Change(c.Kind switch
            {
                CorrectionKind.Quotes => _options with { SmartQuotes = false }, CorrectionKind.Dash => _options with { SmartDashes = false }, CorrectionKind.Capital => _options with { CapitalizeSentences = false },
                CorrectionKind.Link => _options with { SmartLinks = false }, _ => _options with { SmartLists = false },
            });
        }));
        _correctionCard = Look.Panel(row, 3, 9);
        _correctionCard.MouseLeave += (_, _) => HideCorrectionCard();
        var s = _surface.ToSurface(page, r);
        Canvas.SetLeft(_correctionCard, Math.Round(Math.Max(4, s.X - 4)));
        Canvas.SetTop(_correctionCard, Math.Round(s.Bottom + 1));
        _overlay.Children.Add(_correctionCard);
        ViewMotion.Appear(_correctionCard, rise: 3, ms: 140);
    }

    private void HideCorrectionCard()
    {
        if (_correctionCard is null) return;
        _overlay.Children.Remove(_correctionCard);
        _correctionCard = null;
    }

    /// <summary>Puts back what was typed, also after more was written behind it.</summary>
    internal void RevertCorrection()
    {
        HideCorrectionCard();
        if (_correction is not { } c || !HasCorrection || !Writable()) return;
        _correction = null;
        var caret = Editor.Selection;
        Editor.Group(EditKind.Replace, () =>
        {
            switch (c.Kind)
            {
                case CorrectionKind.Link:
                    Editor.Select(new DocRange(c.At.At(c.At.Offset + 1)));
                    Editor.RemoveLink();
                    break;
                case CorrectionKind.List:
                    Editor.Select(c.At);
                    Editor.RemoveList();
                    Editor.Select(c.At.At(0));
                    Editor.InsertPlainText(c.Typed, EditKind.Replace);
                    break;
                default:
                    Editor.Select(new DocRange(c.At, c.At.At(c.At.Offset + c.Shown.Length)));
                    Editor.InsertPlainText(c.Typed, EditKind.Replace);
                    break;
            }
            var by = c.Kind == CorrectionKind.Link ? 0 : c.Typed.Length - c.Shown.Length;
            DocPosition Back(DocPosition p) => p.Path == c.At.Path && p.Offset > c.At.Offset - (c.Kind == CorrectionKind.List ? 1 : 0) ? p.At(Math.Max(c.At.Offset, p.Offset + by)) : p;
            Editor.Select(new DocRange(Document.Nearest(Back(caret.Anchor)), Document.Nearest(Back(caret.Focus))));
        });
        FocusDocument();
    }

    private void ConnectComfort()
    {
        Open("word.pagenumber.from", OpenNumberFromForm);
        Open("word.page.turn", TurnPage);
        Open("word.shortwords", BindShortWords);
        Open("word.blankpage.remove", RemoveBlankPage);
        Open("word.numbering.value", () => Form("numbervalue.title", v => Editor.RestartNumbering((int)(double)v["start"]), Number("start", "numbervalue.start", 1, 0, 9999)), () => Format.List is { Format: not "bullet" });
    }
}
