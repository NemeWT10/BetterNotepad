using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>The commands of pivot tables, slicers and timelines.</summary>
public static partial class SheetCommands
{
    private static void ConnectPivots(RibbonCommands r, WorkbookView v, Func<bool> can, Func<bool> cells)
    {
        PivotTable? T() => v.ActivePivot;
        bool In() => can() && T() is not null;
        void Form(string id, string form, Func<bool> when) => r.Add(id, () => v.RequestDialog(form), when);
        void Change(Func<PivotTable, PivotTable> change, string action) => v.ChangePivot(change, action);
        bool HasField() => In() && v.ActivePivotField >= 0;

        // ── insert ──
        Form("sheet.pivot.new", "pivot.create", cells);
        Form("sheet.pivot.recommended", "pivot.suggest", cells);
        Form("sheet.pivot.chart", "pivot.chart", () => cells() || v.PanePivot is not null);
        Form("sheet.pivot.slicer", "pivot.slicer", In);
        Form("sheet.pivot.timeline", "pivot.timeline", In);

        // ── analyze ──
        r.Add<string>("sheet.pivot.name", v.RenamePivot, () => new RibbonState(In(), false, T()?.Name));
        Form("sheet.pivot.options", "pivot.options", In);
        Form("sheet.pivot.pages", "pivot.pages", () => In() && T()!.PageFields.Count > 0);
        r.Add<string>("sheet.pivot.field", v.RenamePivotField, () => new RibbonState(In() && v.ActivePivotFieldName is not null, false, In() ? v.ActivePivotFieldName : null));
        Form("sheet.pivot.field.settings", "pivot.field", () => HasField() || In() && v.ActivePivotValue >= 0);
        r.Add("sheet.pivot.expand", () => v.ExpandField(true), HasField).Add("sheet.pivot.collapse", () => v.ExpandField(false), HasField);
        r.Add("sheet.pivot.group", v.GroupPivot, HasField).Add("sheet.pivot.ungroup", v.UngroupPivot, () => HasField() && T()!.Cache.Fields[v.ActivePivotField].Group is not null);
        Form("sheet.pivot.connections", "pivot.connections", () => In() && v.Book!.SlicerFilters.Count + v.Book.TimelineFilters.Count > 0);
        r.Add("sheet.pivot.refresh", v.RefreshPivot, In).Add("sheet.pivot.refresh.all", v.RefreshAllPivots, () => can() && v.Book!.PivotTables.Any());
        Form("sheet.pivot.source", "pivot.source", In);
        r.Add("sheet.pivot.clear.filters", v.ClearPivotFilters, () => In() && T() is { } t && Enumerable.Range(0, t.Fields.Count).Any(t.IsFiltered)).Add("sheet.pivot.clear.all", v.ClearPivot, In).Add("sheet.pivot.delete", v.DeletePivot, In);
        r.Add<string>("sheet.pivot.select.set", v.SelectPivot, () => new RibbonState(In()));
        Form("sheet.pivot.move", "pivot.move", In);
        Form("sheet.pivot.calc.field", "pivot.calc.field", In);
        Form("sheet.pivot.calc.item", "pivot.calc.item", HasField);
        r.Toggle("sheet.pivot.list", () => v.ShowsPivotPane = !v.ShowsPivotPane, () => v.ShowsPivotPane, () => T() is not null);
        r.Toggle("sheet.pivot.buttons", () => Change(static t => t with { Options = t.Options with { ShowButtons = !t.Options.ShowButtons } }, "Edit.PivotOptions"), () => T()?.Options.ShowButtons, In);
        r.Toggle("sheet.pivot.headers", () => Change(static t => t with { Options = t.Options with { ShowHeaders = !t.Options.ShowHeaders } }, "Edit.PivotOptions"), () => T()?.Options.ShowHeaders, In);
        r.Toggle("sheet.pivot.chartbuttons", () => v.ShowsChartButtons = !v.ShowsChartButtons, () => v.ShowsChartButtons, () => can() && v.IsPivotChart);

        // ── design ──
        r.Add<string>("sheet.pivot.subtotals.set", k => Change(t => t.SetSubtotals(k != "none", k != "bottom"), "Edit.PivotLayout"), () => new RibbonState(In(), false, T() is { RowFields.Count: > 0 } t && t.RowFields.IndexOf(static f => f >= 0) is >= 0 and var i
            ? t.Fields[t.RowFields[i]] is var f && f.Subtotals == PivotSubtotals.None ? "none" : f.SubtotalOnTop && f.Outline ? "top" : "bottom" : null));
        r.Add<string>("sheet.pivot.totals.set", k => Change(t => t with { Options = t.Options with { RowGrandTotals = k is "both" or "rows", ColumnGrandTotals = k is "both" or "columns" } }, "Edit.PivotLayout"),
            () => new RibbonState(In(), false, T()?.Options switch { null => null, { RowGrandTotals: true, ColumnGrandTotals: true } => "both", { RowGrandTotals: true } => "rows", { ColumnGrandTotals: true } => "columns", _ => "none" }));
        r.Add<string>("sheet.pivot.form.set", k => Change(t => t.SetForm(k switch { "outline" => PivotForm.Outline, "tabular" => PivotForm.Tabular, _ => PivotForm.Compact }), "Edit.PivotLayout"),
            () => new RibbonState(In(), false, T() is { } t ? (t.RowFields.IndexOf(static f => f >= 0) is >= 0 and var i ? t.Fields[t.RowFields[i]] : t.Fields.Count > 0 ? t.Fields[0] : new PivotField()).Form.ToString().ToLowerInvariant() : null));
        r.Add("sheet.pivot.repeat", () => Change(static t => t.RepeatLabels(true), "Edit.PivotLayout"), In).Add("sheet.pivot.norepeat", () => Change(static t => t.RepeatLabels(false), "Edit.PivotLayout"), In);
        r.Add("sheet.pivot.blank.add", () => Change(static t => t.BlankLines(true), "Edit.PivotLayout"), In).Add("sheet.pivot.blank.remove", () => Change(static t => t.BlankLines(false), "Edit.PivotLayout"), In);
        void Style(string id, Func<PivotStyle, bool> get, Func<PivotStyle, bool, PivotStyle> set) => r.Toggle(id, () => Change(t => t with { Style = set(t.Style, !get(t.Style)) }, "Edit.PivotStyle"), () => T() is { } t ? get(t.Style) : false, In);
        Style("sheet.pivot.rowheads", static s => s.RowHeaders, static (s, on) => s with { RowHeaders = on });
        Style("sheet.pivot.columnheads", static s => s.ColumnHeaders, static (s, on) => s with { ColumnHeaders = on });
        Style("sheet.pivot.rowbands", static s => s.RowStripes, static (s, on) => s with { RowStripes = on });
        Style("sheet.pivot.columnbands", static s => s.ColumnStripes, static (s, on) => s with { ColumnStripes = on });
        r.Choices("sheet.pivot.style", () => PivotStyles(v)).Add<string>("sheet.pivot.style", name => Change(t => t with { Style = t.Style with { Name = name } }, "Edit.PivotStyle"), () => new RibbonState(In(), false, T()?.Style.Name));
        r.Add("sheet.pivot.style.clear", () => Change(static t => t with { Style = t.Style with { Name = null } }, "Edit.PivotStyle"), In);

        // ── slicers and timelines ──
        const double points = 72 / 2.54;
        bool Slicer() => can() && v.SelectedSlicer is not null;
        bool Line() => can() && v.SelectedTimeline is not null;
        r.Add<string>("sheet.slicer.caption", s => v.ChangeSlicer(x => x with { Caption = s.Trim().Length == 0 ? null : s.Trim() }), () => new RibbonState(Slicer(), false, v.SelectedCaption));
        Form("sheet.slicer.settings", "slicer.settings", Slicer);
        Form("sheet.slicer.connections", "slicer.connections", () => Slicer() || Line());
        r.Choices("sheet.slicer.style", () => SlicerStyles(v, SlicerColors.SlicerNames)).Add<string>("sheet.slicer.style", s => v.ChangeSlicer(x => x with { StyleName = s }), () => new RibbonState(Slicer(), false, v.SelectedSlicer is { } x ? x.StyleName ?? "SlicerStyleLight1" : null));
        r.Add<double>("sheet.slicer.columns", n => v.ChangeSlicer(x => x with { Columns = (int)Math.Clamp(Math.Round(n), 1, 20000) }), () => new RibbonState(Slicer(), false, (double?)v.SelectedSlicer?.Columns));
        r.Add<double>("sheet.slicer.height", pt => v.ChangeSlicer(x => x with { RowHeight = (long)Math.Clamp(pt * Office.Units.EmuPerPoint, 0.2 * points * Office.Units.EmuPerPoint, 1e8) }), () => new RibbonState(Slicer(), false, v.SelectedSlicer is { } x ? x.RowHeight / (double)Office.Units.EmuPerPoint : null));
        r.Toggle("sheet.slicer.multi", v.ToggleSeveral, () => v.ChoosesSeveral, Slicer);
        r.Add<string>("sheet.timeline.caption", s => v.ChangeTimeline(x => x with { Caption = s.Trim().Length == 0 ? null : s.Trim() }), () => new RibbonState(Line(), false, v.SelectedCaption));
        r.Choices("sheet.timeline.style", () => SlicerStyles(v, SlicerColors.TimelineNames)).Add<string>("sheet.timeline.style", s => v.ChangeTimeline(x => x with { StyleName = s }), () => new RibbonState(Line(), false, v.SelectedTimeline is { } x ? x.StyleName ?? "TimeSlicerStyleLight1" : null));
        r.Add<string>("sheet.timeline.level.set", k =>
        {
            if (v.SelectedTimeline is { } t) v.SetLevel(t, Enum.Parse<TimelineLevel>(k, ignoreCase: true));
        }, () => new RibbonState(Line(), false, v.SelectedTimeline?.Level.ToString().ToLowerInvariant()));
        r.Toggle("sheet.timeline.header", () => v.ChangeTimeline(static x => x with { ShowCaption = !x.ShowCaption }), () => v.SelectedTimeline?.ShowCaption, Line);
        r.Toggle("sheet.timeline.label", () => v.ChangeTimeline(static x => x with { ShowSelection = !x.ShowSelection }), () => v.SelectedTimeline?.ShowSelection, Line);
        r.Toggle("sheet.timeline.scroll", () => v.ChangeTimeline(static x => x with { ShowScrollBar = !x.ShowScrollBar }), () => v.SelectedTimeline?.ShowScrollBar, Line);
        r.Toggle("sheet.timeline.levels", () => v.ChangeTimeline(static x => x with { ShowLevel = !x.ShowLevel }), () => v.SelectedTimeline?.ShowLevel, Line);
    }

    /// <summary>All pivot table styles, drawn from their real definitions with the parts that are switched on.</summary>
    private static IReadOnlyList<RibbonChoice> PivotStyles(WorkbookView v)
    {
        if (v.Book is not { } b) return [];
        var on = v.ActivePivot?.Style ?? new PivotStyle(null);
        RibbonChoice One(TableStyle s) => new(s.Name, s.Name, PivotLook.Of(s, on, b.Palette))
        {
            Heading = v.Labels[s.Name.StartsWith("PivotStyleLight", StringComparison.Ordinal) ? "styles.light" : s.Name.StartsWith("PivotStyleMedium", StringComparison.Ordinal) ? "styles.medium" : s.Name.StartsWith("PivotStyleDark", StringComparison.Ordinal) ? "styles.dark" : "styles.own"],
        };
        return [.. ((IEnumerable<TableStyle>)b.Styles.TableStyles).Where(static s => s.ForPivots && !s.ForTables).Select(One),
            .. new[] { "Light", "Medium", "Dark" }.SelectMany(static k => Enumerable.Range(1, 28).Select(i => "PivotStyle" + k + i)).Select(BuiltInPivotStyles.Get).OfType<TableStyle>().Select(One)];
    }

    private static IReadOnlyList<RibbonChoice> SlicerStyles(WorkbookView v, string[] names) => v.Book is not { } b ? [] : [.. names.Select(n => new RibbonChoice(n, n, new SlicerLook(SlicerColors.Of(n, b.Palette), n.StartsWith("Time", StringComparison.Ordinal)))
    {
        Heading = v.Labels[n.Contains("Dark", StringComparison.Ordinal) ? "styles.dark" : "styles.light"],
    })];
}
