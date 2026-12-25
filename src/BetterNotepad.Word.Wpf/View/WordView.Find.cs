using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.View.Parts;

namespace BetterNotepad.Word.Wpf.View;

// Find and replace, and the navigation pane that lists headings or results.
public sealed partial class WordView
{
    private const int MostRows = 1000;

    private FindBar? _find;

    internal FindBar? Finder => _find;

    private IReadOnlyList<DocRange> _found = [];
    private WordDocument? _foundIn;
    private int _at = -1;
    private string _lastPattern = "", _lastWith = "";
    private IReadOnlyList<HeadingInfo>? _headings;
    private WordDocument? _headingsOf;

    public void OpenFind(bool replace)
    {
        if (_find is null)
        {
            _find = new FindBar(Labels, StepFind, ReplaceFound, () =>
            {
                CloseFind();
                FocusDocument();
            }, CanEdit) { Pattern = _lastPattern, With = _lastWith };
            _find.Changed += () => SearchAgain(true);
            _overlay.Children.Add(_find);
            PlaceForms();
            ViewMotion.Appear(_find);
        }
        var s = Editor.Selection;
        if (!s.IsEmpty && s.Start.Path == s.End.Path && SelectedObject is null && s.End.Offset - s.Start.Offset < 200) _find.Pattern = Document.ParagraphAt(s.Start).Text[s.Start.Offset..s.End.Offset];
        _find.Open(replace && CanEdit);
        PlaceForms();
        SearchAgain(false);
    }

    private void CloseFind()
    {
        if (_find is null) return;
        _find.Stop();
        _lastPattern = _find.Pattern;
        _lastWith = _find.With;
        _overlay.Children.Remove(_find);
        _find = null;
        _found = [];
        _at = -1;
        _surface.RedrawOver();
        UpdateNavigation();
    }

    private FindOptions? Question()
    {
        var pattern = _find?.Pattern ?? _lastPattern;
        return pattern.Length == 0 ? null : new FindOptions(pattern) { MatchCase = _find?.MatchCase ?? false, WholeWords = _find?.WholeWords ?? false, Regex = _find?.Regex ?? false };
    }

    private void SearchAgain(bool jump)
    {
        var bad = false;
        _found = [];
        _at = -1;
        _foundIn = Document;
        if (Question() is { } q)
            try
            {
                _found = Editor.Find(q);
            }
            catch (RegexParseException)
            {
                bad = true;
            }
        if (jump && _found.Count > 0)
        {
            // the first result from the caret on
            var from = Editor.Selection.Start;
            GoToFound(Math.Max(0, NextFound(from)));
        }
        else if (Editor.Selection is { IsEmpty: false } s) _at = _found.ToList().FindIndex(r => r.Start == s.Start && r.End == s.End);
        ShowFound(bad);
    }

    private void ShowFound(bool bad = false)
    {
        _find?.ShowCount(bad ? Labels["find.bad"] : _find.Pattern.Length == 0 ? "" : _found.Count == 0 ? Labels["find.none"] : _at < 0 ? _found.Count.ToString(Labels.Culture) : $"{_at + 1} / {_found.Count}", bad || _find.Pattern.Length > 0 && _found.Count == 0);
        _surface.RedrawOver();
        UpdateNavigation();
    }

    private void GoToFound(int i)
    {
        _at = i;
        GoTo(_found[i]);
    }

    /// <summary>To the next (+1) or previous result; works with the bar closed too (F3).</summary>
    public void StepFind(int by)
    {
        if (_foundIn != Document || _found.Count == 0) SearchAgain(false);
        if (_found.Count == 0) return;
        var s = Editor.Selection;
        if (_at < 0 || s.Start != _found[_at].Start || s.End != _found[_at].End)
        {
            var i = by > 0 ? NextFound(s.End) : NextFound(s.Start) is >= 0 and var n ? n - 1 : _found.Count - 1;
            GoToFound(i >= 0 ? i : by > 0 ? 0 : _found.Count - 1);
        }
        else GoToFound((_at + by + _found.Count) % _found.Count);
        ShowFound();
    }

    /// <summary>The first result from a place on; when its text has no more, the first one of a later text. -1 = none.</summary>
    private int NextFound(DocPosition from)
    {
        var order = new Dictionary<StoryId, int>();
        foreach (var s in Document.AllStories()) order.TryAdd(s.Id, order.Count);
        var here = order.GetValueOrDefault(from.Story);
        for (var i = 0; i < _found.Count; i++)
            if (order.GetValueOrDefault(_found[i].Story) is var there && (there > here || there == here && _found[i].Start >= from)) return i;
        return -1;
    }

    private void ReplaceFound(bool all)
    {
        if (_find is null || Question() is not { } q || !Writable()) return;
        if (all)
        {
            var n = Editor.ReplaceAll(q, _find.With);
            _services.Notify(Labels.Count("find.replaced", n), n == 0);
            SearchAgain(false);
            return;
        }
        // the selected result is replaced, then the next one is selected
        _follow = true;
        Editor.Replace(q, _find.With);
        SearchAgain(true);
    }

    private void PaintFinds(DrawingContext dc, PageLayout page, Skin skin)
    {
        if (_found.Count == 0 || _foundIn != Document || Layout is not { } l || l.Document != Document) return;
        var c = Skin.ColorOf(skin.Warning);
        Brush some = Skin.Solid(Color.FromArgb(0x55, c.R, c.G, c.B));
        foreach (var r in _found)
        {
            // the current one is selected: two colors over each other would only be muddy
            if (r.Start == Editor.Selection.Start && r.End == Editor.Selection.End) continue;
            // results are in document order: outside of the page there is nothing to measure
            if (r.Story.Kind == StoryKind.Body && (r.End.Path.Top < page.FirstBlock || r.Start.Path.Top > page.EndBlock)) continue;
            foreach (var s in l.Cover(r.Start, r.End, page.Index, page.Index)) In(dc, s.Line.Paragraph, () => dc.DrawRoundedRectangle(some, null, s.Bounds, 1.5, 1.5));
        }
    }

    // ───────────── navigation pane ─────────────

    private IReadOnlyList<HeadingInfo> Headings
    {
        get
        {
            if (_headings is null || _headingsOf != Document)
            {
                _headings = Editor.Headings();
                _headingsOf = Document;
            }
            return _headings;
        }
    }

    private void UpdateNavigation()
    {
        if (_navigation is null) return;
        if (_find is { Pattern.Length: > 0 })
        {
            var rows = _foundIn == Document ? _found.Take(MostRows).Select(ResultRow).ToList() : [];
            _navigation.Show(_found.Count == 0 ? Labels["find.none"] : Labels.Count("find.results", _found.Count), "", rows, _at < rows.Count ? _at : -1);
            return;
        }
        var list = Headings;
        var least = list.Count > 0 ? list.Min(static h => h.Level) : 0;
        var here = -1;
        var caret = Document.Outside(Editor.Caret);
        if (caret.Story.Kind == StoryKind.Body)
            for (var i = 0; i < list.Count; i++)
                if (list[i].Position.Path.CompareTo(caret.Path) <= 0) here = i;
        _navigation.Show(Labels["navigation"], Labels["navigation.empty"], list.Select(h => new NavigationPane.Row(h.Text, h.Level - least, new DocRange(h.Position), h.Number)).ToList(), here);
    }

    private NavigationPane.Row ResultRow(DocRange r)
    {
        var text = Document.ParagraphAt(r.Start).Text;
        int a = r.Start.Offset, b = r.Start.Path == r.End.Path ? r.End.Offset : text.Length, from = Math.Max(0, a - 28), to = Math.Min(text.Length, b + 46);
        string Clean(string s) => s.Replace(Paragraph.Object, ' ').Replace('\n', ' ').Replace('\t', ' ').Replace('\f', ' ');
        var before = (from > 0 ? "…" : "") + Clean(text[from..a]);
        return new NavigationPane.Row(before + Clean(text[a..b]) + Clean(text[b..to]) + (to < text.Length ? "…" : ""), 0, r, Match: (before.Length, b - a));
    }

    private string? HeadingAt(int page)
    {
        if (Layout is not { } l || page >= l.Pages.Count) return null;
        string? found = null;
        foreach (var h in Headings)
        {
            if (h.Position.Path.Top >= Math.Max(l.Pages[page].EndBlock, l.Pages[page].FirstBlock + 1)) break;
            found = h.Text;
        }
        return found;
    }
}
