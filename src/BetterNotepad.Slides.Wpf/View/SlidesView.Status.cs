using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows.Threading;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Slide, language and zoom for the status bar; the place in the presentation that is saved with the tab.
public sealed partial class SlidesView
{
    private bool _statusPending;
    private SlidesViewStatus? _status;

    public SlidesViewStatus Status => _status ??= new SlidesViewStatus(FrontIndex + 1, Document.Slides.Length, Editor.Selection.Slides.Length, LanguageHere, Zoom, _mode, FrontSlide is { } s ? Document.LayoutOf(s)?.Name : Front?.Name,
        _options.SmallTextMark && CanEdit && _scene is { } scene ? SmallTexts(scene).Count : 0);

    /// <summary>The spelling language at the caret, or that of the presentation.</summary>
    private string? LanguageHere => Editor.Selection.Text is { } t && Editor.TextOf(t.Text) is { } body && t.Focus.Paragraph < body.Paragraphs.Length && body.Paragraphs[t.Focus.Paragraph] is var p
        ? Editor.StylesOf(t.Text).Of(p, p.TypingProps(t.Focus.Offset)).Language : Editor.Language ?? Document.DefaultTextStyle?.Child("a:lvl1pPr")?.Child("a:defRPr")?["lang"];

    private void RaiseStatus()
    {
        _status = null;
        if (_statusPending) return;
        _statusPending = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            _statusPending = false;
            if (!_disposed) StatusChanged?.Invoke();
        });
    }

    // ───────────── the place that is saved ─────────────

    /// <summary>Slide, zoom, scroll place and arrangement as saved with the tab.</summary>
    private sealed record SavedPlace
    {
        [JsonPropertyName("s")] public int Slide { get; init; }
        /// <summary>0 = fitted to the window.</summary>
        [JsonPropertyName("z")] public double Zoom { get; init; }
        [JsonPropertyName("x")] public double X { get; init; }
        [JsonPropertyName("y")] public double Y { get; init; }
        [JsonPropertyName("m")] public SlidesViewMode Mode { get; init; }
        [JsonPropertyName("p")] public SidePane Side { get; init; }
        /// <summary>Closed sections.</summary>
        [JsonPropertyName("c")] public string[]? Closed { get; init; }
        /// <summary>Guides: upright and lying ones, points.</summary>
        [JsonPropertyName("gx")] public double[]? Upright { get; init; }
        [JsonPropertyName("gy")] public double[]? Lying { get; init; }
    }

    /// <summary>Where the user is, as a short text for the app's session.</summary>
    public string CaptureState()
    {
        var g = _surface.Geometry;
        return JsonSerializer.Serialize(new SavedPlace
        {
            Slide = FrontIndex, Zoom = _fits ? 0 : g.Zoom, X = Math.Round(g.X), Y = Math.Round(g.Y), Mode = _mode, Side = _side, Closed = _panel?.Collapsed is { Count: > 0 } c ? [.. c] : null,
            Upright = [.. _guideLines.Where(static l => l.Vertical).Select(static l => Math.Round(l.At, 2))], Lying = [.. _guideLines.Where(static l => !l.Vertical).Select(static l => Math.Round(l.At, 2))],
        });
    }

    /// <summary>Goes back to a captured state; what no longer fits is ignored.</summary>
    public void RestoreState(string state)
    {
        SavedPlace? p;
        try
        {
            p = JsonSerializer.Deserialize<SavedPlace>(state);
        }
        catch (JsonException)
        {
            // written by another version: the presentation opens at its first slide
            return;
        }
        if (p is null) return;
        if (p.Slide >= 0 && p.Slide < Document.Slides.Length) Editor.SelectPage(Document.Slides[p.Slide].Part);
        if (p.Upright is not null && p.Lying is not null) _guideLines = [.. p.Upright.Where(double.IsFinite).Select(static x => (true, x)), .. p.Lying.Where(double.IsFinite).Select(static y => (false, y))];
        foreach (var c in p.Closed ?? []) _panel?.Collapse(c, true);
        // (the notes page may have to be made first: that is for the user to do)
        if (p.Mode is SlidesViewMode.Sorter or SlidesViewMode.Master) Mode = p.Mode;
        if (p.Side != SidePane.None && Enum.IsDefined(p.Side)) ShowSide(p.Side);
        if (p.Zoom <= 0 || !double.IsFinite(p.Zoom)) return;
        _fits = false;
        Place(_surface.Geometry.Zoomed(p.Zoom).Scrolled(double.IsFinite(p.X) ? p.X : 0, double.IsFinite(p.Y) ? p.Y : 0));
        AfterZoom();
    }
}
