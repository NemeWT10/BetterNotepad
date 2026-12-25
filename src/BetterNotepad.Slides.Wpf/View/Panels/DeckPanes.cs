using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>A panel about the whole file: it is made again when the presentation is another one.</summary>
internal abstract class DeckPart(SlidesView view) : SidePart
{
    private readonly StackPanel _rows = new() { Margin = new Thickness(14, 0, 14, 18) };
    private Presentation? _of;

    protected SlidesView View { get; } = view;

    public override void Refresh()
    {
        if (Children.Count == 0) Children.Add(_rows);
        if (ReferenceEquals(_of, View.Editor.Presentation)) return;
        _of = View.Editor.Presentation;
        _rows.Children.Clear();
        Build(_of);
    }

    protected abstract void Build(Presentation p);

    protected void Add(FrameworkElement el, double top = 6)
    {
        el.Margin = new Thickness(el.Margin.Left, top, el.Margin.Right, 0);
        _rows.Children.Add(el);
    }

    protected void Note(string text, double top = 2)
    {
        var t = Look.Text(text, Txt.Label, "Brush.TextDim");
        t.TextWrapping = TextWrapping.Wrap;
        Add(t, top);
    }

    /// <summary>A name with something quiet under it; a click goes there.</summary>
    protected DockPanel Row(string name, string detail, FontFamily? font, Action? run, FrameworkElement? right)
    {
        var words = new StackPanel();
        var top = Look.Text(name, 13);
        if (font is not null) top.FontFamily = font;
        top.TextTrimming = TextTrimming.CharacterEllipsis;
        top.HorizontalAlignment = HorizontalAlignment.Left;
        words.Children.Add(top);
        var below = Look.Text(detail, Txt.Small, "Brush.TextDim");
        below.TextTrimming = TextTrimming.CharacterEllipsis;
        words.Children.Add(below);
        var row = new DockPanel();
        if (right is not null)
        {
            DockPanel.SetDock(right, Dock.Right);
            row.Children.Add(right);
        }
        // as far in as the rows that can be clicked
        words.Margin = new Thickness(run is null ? 8 : 0, 0, 0, 0);
        row.Children.Add(run is null ? words : Look.Row(words, run));
        return row;
    }

    /// <summary>"Slides 2, 5, 7".</summary>
    protected string PlacesOf(IEnumerable<string?> pages)
    {
        var p = View.Editor.Presentation;
        var numbers = pages.OfType<string>().Select(x => p.IndexOf(x) is >= 0 and var i ? i : p.OwnerOfNotes(x) is { } owner ? p.IndexOf(owner.Part) : -1).Where(static i => i >= 0).Distinct().Order().Select(p.NumberOf).ToList();
        return numbers.Count == 0 ? View.Labels["places.master"] : View.Labels.Format("places.slides", string.Join(", ", numbers.Take(8)) + (numbers.Count > 8 ? "…" : ""));
    }
}

/// <summary>All fonts of the presentation: which are not on this computer, where each is used, and another one for all of its places.</summary>
internal sealed class FontsPane(SlidesView view) : DeckPart(view)
{
    public override string Title => View.Labels["fonts.title"];

    internal List<(string Name, bool Missing)> Shown { get; } = [];

    /// <summary>A font of signs (Wingdings) cannot even write its own name.</summary>
    private static bool IsSymbols(string name) => new Typeface(new FontFamily(name), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal).TryGetGlyphTypeface(out var g) && g.Symbol;

    /// <summary>A font this computer has not: Windows gives another one in its place, and that has another name.</summary>
    internal static bool Has(string name) => new Typeface(new FontFamily(name), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal).TryGetGlyphTypeface(out var g)
        && g.Win32FamilyNames.Values.Concat(g.FamilyNames.Values).Contains(name, StringComparer.OrdinalIgnoreCase);

    protected override void Build(Presentation p)
    {
        Shown.Clear();
        var uses = PresentationEditor.Fonts(p, View.Editor.Package).OrderBy(static u => Has(u.Name)).ThenByDescending(static u => u.Places.Count).ToList();
        var missing = uses.Count(static u => !Has(u.Name));
        Note(missing > 0 ? View.Labels["fonts.missing.note"] : View.Labels["fonts.fine"]);
        foreach (var u in uses)
        {
            var there = Has(u.Name);
            Shown.Add((u.Name, !there));
            var detail = (there ? "" : View.Labels["fonts.missing"] + " · ") + (u.ThemeSlots.Count > 0 ? View.Labels["fonts.theme"] : PlacesOf(u.Places.Select(static x => x.Page)));
            var first = u.Places.FirstOrDefault(static x => x.Page is not null && x.Shape > 0);
            Button? replace = null;
            replace = Look.Button(View.Labels["fonts.replace"], () => View.PickFont(replace!, u.Name));
            replace.IsEnabled = View.IsEditable;
            replace.VerticalAlignment = VerticalAlignment.Center;
            Add(Row(u.Name, detail, there && !IsSymbols(u.Name) ? new FontFamily(u.Name) : null, first is null ? null : () => View.ShowShape(first.Page!, first.Shape), replace), 10);
        }
    }
}

/// <summary>How large the file is and what makes it large.</summary>
internal sealed class SizePane(SlidesView view) : DeckPart(view)
{
    private const int Most = 25;

    public override string Title => View.Labels["filesize.title"];

    internal int Shown { get; private set; }

    protected override void Build(Presentation p)
    {
        if (View.SavedSize is { } size)
        {
            Add(Look.Text(View.SizeText(size), 22, semi: true), 0);
            Note(View.Labels["filesize.saved"]);
        }
        var pictures = PresentationEditor.Pictures(p, View.Editor.Package).OrderByDescending(static u => u.Bytes).ToList();
        Shown = Math.Min(Most, pictures.Count);
        if (pictures.Count == 0)
        {
            Note(View.Labels["filesize.none"], 10);
            return;
        }
        var b = Look.Button(View.Labels["filesize.compress"], () => View.RunCommand("slides.picture.compress"));
        b.HorizontalAlignment = HorizontalAlignment.Stretch;
        b.IsEnabled = View.IsEditable;
        Add(b, 12);
        Note(View.Labels.Format("filesize.pictures", pictures.Count, View.SizeText(pictures.Sum(static u => u.Bytes))), 14);
        foreach (var u in pictures.Take(Most))
        {
            var first = u.Places.FirstOrDefault();
            var name = first.Page is not null && p.Page(first.Page)?.Find(first.Shape) is { } s ? s.Name : System.IO.Path.GetFileName(u.Part);
            Add(Row(name, PlacesOf(u.Places.Select(static x => x.Page)) + (u.Pixels is { } px ? $" · {px.Width} × {px.Height}" : ""), null, first.Page is null || first.Shape == 0 ? null : () => View.ShowShape(first.Page, first.Shape), Look.Text(View.SizeText(u.Bytes), Txt.Label)), 8);
        }
    }
}
