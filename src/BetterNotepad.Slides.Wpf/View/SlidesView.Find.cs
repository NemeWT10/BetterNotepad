using System.Text.RegularExpressions;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Find and replace through the whole presentation, notes included.
public sealed partial class SlidesView
{
    private FindBar? _find;
    private IReadOnlyList<TextRange> _found = [];
    private Presentation? _foundIn;
    private int _foundAt = -1;
    private string _lastPattern = "", _lastWith = "";

    internal FindBar? Finder => _find;

    public void OpenFind(bool replace)
    {
        if (_mode == SlidesViewMode.Sorter) Mode = SlidesViewMode.Normal;
        if (_find is null)
        {
            _find = new FindBar(Labels, StepFind, ReplaceFound, () =>
            {
                CloseFind();
                FocusDocument();
            }, CanEdit) { Pattern = _lastPattern, With = _lastWith };
            _find.Changed += () => SearchAgain(true);
            _overlay.Children.Add(_find);
            PlaceFind();
            ViewMotion.Appear(_find);
        }
        if (Editor.Selection.Text is { IsEmpty: false } t && t.Start.Paragraph == t.End.Paragraph && t.End.Offset - t.Start.Offset < 200 && Editor.TextOf(t.Text) is { } body) _find.Pattern = body.Paragraphs[t.Start.Paragraph].Text[t.Start.Offset..t.End.Offset];
        _find.Open(replace && CanEdit);
        PlaceFind();
        SearchAgain(false);
    }

    private void PlaceFind()
    {
        if (_find is not null) PlaceCard(_find, double.MaxValue, 8);
    }

    private void CloseFind()
    {
        if (_find is null) return;
        _find.Stop();
        (_lastPattern, _lastWith) = (_find.Pattern, _find.With);
        _overlay.Children.Remove(_find);
        _find = null;
        _found = [];
        _foundAt = -1;
        _surface.RedrawOver();
    }

    private FindOptions? Question()
    {
        var pattern = _find?.Pattern ?? _lastPattern;
        return pattern.Length == 0 ? null : new FindOptions(pattern) { MatchCase = _find?.MatchCase ?? false, WholeWords = _find?.WholeWords ?? false, Regex = _find?.Regex ?? false, Masters = _mode == SlidesViewMode.Master };
    }

    private void SearchAgain(bool jump)
    {
        var bad = false;
        _found = [];
        _foundAt = -1;
        _foundIn = Document;
        if (Question() is { } q && PresentationEditor.Has(nameof(PresentationEditor.Find)))
            try
            {
                _found = Editor.Find(q);
            }
            catch (RegexParseException)
            {
                bad = true;
            }
        if (jump && _found.Count > 0) GoToFound(Math.Max(0, NextFound(false)));
        else if (Editor.Selection.Text is { IsEmpty: false } t) _foundAt = _found.ToList().FindIndex(r => r.Start == t.Start && r.End == t.End);
        ShowFound(bad);
    }

    private void ShowFound(bool bad = false)
    {
        _find?.ShowCount(bad ? Labels["find.bad"] : _find.Pattern.Length == 0 ? "" : _found.Count == 0 ? Labels["find.none"] : _foundAt < 0 ? _found.Count.ToString(Labels.Culture) : $"{_foundAt + 1} / {_found.Count}", bad || _found.Count == 0 && _find.Pattern.Length > 0);
        _surface.RedrawOver();
    }

    /// <summary>The place of a page in the order results come in: a slide, then its notes.</summary>
    private int OrderOf(string page)
    {
        for (var i = 0; i < Document.Slides.Length; i++)
        {
            var s = Document.Slides[i];
            if (s.Part == page) return 2 * i;
            if (s.IsLoaded && s.Notes?.Part == page) return 2 * i + 1;
        }
        return int.MaxValue;
    }

    /// <summary>The first result behind the caret (or on the slide in front); −1 = there is none behind it.</summary>
    private int NextFound(bool behind)
    {
        var here = OrderOf(Editor.Selection.Page);
        var at = Editor.Selection.Text;
        for (var i = 0; i < _found.Count; i++)
        {
            var r = _found[i];
            var page = OrderOf(r.Text.Page);
            if (page < here) continue;
            if (page > here || at is not { } t) return i;
            if (r.Text == t.Text ? r.Start >= (behind ? t.End : t.Start) : IsAfter(r.Text, t.Text)) return i;
        }
        return -1;
    }

    private bool IsAfter(TextRef a, TextRef b)
    {
        if (Document.Page(a.Page) is not { } page) return false;
        var all = PresentationEditor.TextsOf(page).Select(static t => t.Ref).ToList();
        return all.IndexOf(a) > all.IndexOf(b);
    }

    private void GoToFound(int i)
    {
        _foundAt = i;
        ShowText(_found[i]);
    }

    /// <summary>Selects a text wherever it stands, in notes too, and brings it into sight.</summary>
    private void ShowText(TextRange r)
    {
        if (Document.Page(r.Text.Page) is NotesPage && Document.OwnerOfNotes(r.Text.Page) is { } owner)
        {
            if (_mode == SlidesViewMode.Normal && !_options.Notes) Change(_options with { Notes = true });
            Editor.SelectPage(owner.Part);
        }
        Select(r);
        UpdateNotes();
        FollowCaret();
    }

    /// <summary>To the next (+1) or previous result; works with the bar closed too.</summary>
    public void StepFind(int by)
    {
        if (_foundIn != Document || _found.Count == 0) SearchAgain(false);
        if (_found.Count == 0) return;
        if (_foundAt >= 0 && Editor.Selection.Text is { } t && t.Start == _found[_foundAt].Start && t.End == _found[_foundAt].End) GoToFound((_foundAt + by + _found.Count) % _found.Count);
        else
        {
            var next = NextFound(true);
            GoToFound(by > 0 ? Math.Max(0, next) : next > 0 ? next - 1 : _found.Count - 1);
        }
        ShowFound();
    }

    internal void ReplaceFound(bool all)
    {
        if (_find is null || Question() is not { } q || !Writable()) return;
        if (all)
        {
            var count = 0;
            Do(() => count = Editor.ReplaceAll(q, _find.With));
            _services.Notify(Labels.Count("find.replaced", count), false);
        }
        else Do(() => Editor.Replace(q, _find.With));
        SearchAgain(!all);
    }

    private void PaintFinds(DrawingContext dc, Skin skin)
    {
        if (_find is null || _found.Count == 0 || _foundIn != Document || Front is not { } page) return;
        var brush = Skin.Solid(Color.FromArgb(0x66, 0xFF, 0xC8, 0x2E));
        foreach (var r in _found)
            if (r.Text.Page == page.Part && PlaceOf(r.Text) is { } place) PaintBoxes(dc, place, r, brush);
    }
}
