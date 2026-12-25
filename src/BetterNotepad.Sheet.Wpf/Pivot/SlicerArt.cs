using System.Windows;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

/// <summary>Finds what a drawing of the kind slicer or timeline shows and makes it drawable: for the screen with its state, for paper without.</summary>
internal static class SlicerArt
{
    public static bool Is(SheetDrawing d) => d.Kind is DrawingKind.Slicer or DrawingKind.Timeline;

    public static SheetSlicer? SlicerOf(Worksheet sheet, string name) => sheet.Slicers.IndexOf(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) is >= 0 and var i ? sheet.Slicers[i] : null;

    public static SheetTimeline? TimelineOf(Worksheet sheet, string name) => sheet.Timelines.IndexOf(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) is >= 0 and var i ? sheet.Timelines[i] : null;

    public static SlicerFilter? FilterOf(Workbook book, SheetSlicer s) => book.SlicerFilters.IndexOf(f => string.Equals(f.Name, s.Filter, StringComparison.OrdinalIgnoreCase)) is >= 0 and var i ? book.SlicerFilters[i] : null;

    public static TimelineFilter? FilterOf(Workbook book, SheetTimeline t) => book.TimelineFilters.IndexOf(f => string.Equals(f.Name, t.Filter, StringComparison.OrdinalIgnoreCase)) is >= 0 and var i ? book.TimelineFilters[i] : null;

    /// <param name="size">Points.</param>
    /// <returns>null = its description is missing: the box stays empty.</returns>
    public static IPiece? Make(Worksheet sheet, SheetDrawing d, Size size, SheetLabels? labels = null, SlicerState? state = null)
    {
        var book = sheet.Workbook;
        var font = book.Theme.MinorLatin is { Length: > 0 } f ? f : "Calibri";
        state ??= new SlicerState();
        if (d.Kind == DrawingKind.Slicer)
        {
            if (SlicerOf(sheet, d.Name) is not { } s) return null;
            return new SlicerPiece(s, book.SlicerButtons(s), s.Caption ?? FilterOf(book, s)?.FieldName ?? s.Name, SlicerColors.Of(s.StyleName, book.Palette), font, size, state);
        }
        if (TimelineOf(sheet, d.Name) is not { } t || FilterOf(book, t) is not { } filter) return null;
        return new TimelinePiece(t, filter, t.Caption ?? filter.FieldName, SlicerColors.Of(t.StyleName, book.Palette), font, Words(labels ?? SheetLabels.In(book.Culture.PolishTerms)), size, state);
    }

    public static TimelineWords Words(SheetLabels l) => new(l.Culture, l["pivot.timeline.all"], [l["pivot.timeline.years"], l["pivot.timeline.quarters"], l["pivot.timeline.months"], l["pivot.timeline.days"]], l["pivot.timeline.quarter"]);
}
