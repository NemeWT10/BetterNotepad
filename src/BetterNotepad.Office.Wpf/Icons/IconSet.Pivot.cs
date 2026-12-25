namespace BetterNotepad.Office.Wpf.Icons;

internal static partial class IconSet
{
    /// <summary>Pivot tables, slicers and timelines.</summary>
    private static void AddPivot(Dictionary<string, string> d)
    {
        const string frame = "R3 4 18 16 2", cut = "M11 20 H5 A2 2 0 0 1 3 18 V6 A2 2 0 0 1 5 4 H19 A2 2 0 0 1 21 6 V10.5", lines = "M3 9 H21 M9 4 V20", cutLines = "M3 9 H21 M9 4 V20",
            top = "M5 4 H19 A2 2 0 0 1 21 6 V9 H3 V6 A2 2 0 0 1 5 4 Z", left = "M5 4 H9 V20 H5 A2 2 0 0 1 3 18 V6 A2 2 0 0 1 5 4 Z";
        d["pivot"] = "s:" + frame + " " + lines + "|b:" + left + "|a:M12 16.5 H17.5 V12 M13.75 14.75 L12 16.5 L13.75 18.25 M15.75 13.75 L17.5 12 L19.25 13.75";
        d["pivot.recommended"] = "s:" + cut + " " + cutLines + "|b:" + left + "|a:M17 12.5 L18.4 15.6 L21.5 17 L18.4 18.4 L17 21.5 L15.6 18.4 L12.5 17 L15.6 15.6 Z";
        d["pivot.chart"] = "s:R3 4 18 16 2|a:R6.5 11 2.75 5.5 0.6 R10.75 7.5 2.75 9 0.6 R15 9.5 2.75 7 0.6|b:R6.5 11 2.75 5.5 0.6 R10.75 7.5 2.75 9 0.6 R15 9.5 2.75 7 0.6";
        d["pivot.fields"] = "s:R3 4 18 16 2 M13.5 4 V20|a:M15.75 8 H18.75 M15.75 12 H18.75 M15.75 16 H18.75|d:M3 9 H13.5 M8 9 V20";
        d["pivot.columns"] = "s:" + frame + "|a:M3 9 H21|b:" + top + "|d:M9 9 V20 M15 9 V20";
        d["pivot.rows"] = "s:" + frame + "|a:M9 4 V20|b:" + left + "|d:M9 9.33 H21 M9 14.67 H21";
        d["pivot.settings"] = "s:M4 7 H12 M16.5 7 H20 M4 17 H7.5 M12 17 H20|a:O14.25 7 2.25 O9.75 17 2.25";
        d["pivot.source"] = "s:" + cut + " " + cutLines + "|a:M14 15 H21 M19 13 L21 15 L19 17 M21 19 H14 M16 17 L14 19 L16 21";
        d["pivot.move"] = "s:" + cut + " " + cutLines + "|a:M13 17 H21 M17 13 V21 M15.25 14.75 L17 13 L18.75 14.75 M15.25 19.25 L17 21 L18.75 19.25 M14.75 15.25 L13 17 L14.75 18.75 M19.25 15.25 L21 17 L19.25 18.75";
        d["pivot.clear"] = "s:" + cut + " " + cutLines + "|a:" + Cross;
        d["pivot.refresh"] = "s:" + cut + " " + cutLines + "|a:" + Refresh;
        d["pivot.select"] = "s:" + cut + " " + cutLines + "|a:M13 12 L20.5 16 L17 17.25 L15.25 20.75 Z";
        d["pivot.calculated"] = "s:" + cut + " " + cutLines + "|a:M19.5 12.2 C17.9 11 16.8 11.9 16.5 13.6 L15.5 19 C15.2 20.8 14.2 21.6 12.8 21 M14 15.5 H19";
        d["pivot.relations"] = "s:R3 4 7 5 1 R14 9.5 7 5 1 R3 15 7 5 1|a:M10 6.5 H12 V17.5 H10 M12 12 H14";
        d["pivot.subtotals"] = "s:" + frame + " M3 9 H21 M9 4 V20|a:M3 14.5 H21|b:R3 12 18 5 0";
        d["pivot.totals"] = "s:" + frame + " M3 9 H21 M9 4 V20|a:M3 15.5 H21|b:M3 15.5 H21 V18 A2 2 0 0 1 19 20 H5 A2 2 0 0 1 3 18 Z";
        d["pivot.layout"] = "s:" + frame + " M3 9 H21|a:M6 12.25 H11 M8.5 16.25 H13.5|d:M16 9 V20";
        d["pivot.blank"] = "s:R3 3.5 18 5 1.2 R3 15.5 18 5 1.2|a:M3 12 H7 M10 12 H14 M17 12 H21";
        d["pivot.buttons"] = "s:M12 6.5 H20.5 M12 17.5 H20.5|a:R3.5 3.5 6 6 1 M5 6.5 H8 M6.5 5 V8 R3.5 14.5 6 6 1 M5 17.5 H8";
        d["pivot.headers"] = "s:" + frame + " M3 9 H21 M12 9 V20|b:" + top + "|a:M15.5 5.75 L17.25 7.5 L19 5.75";
        d["slicer"] = "s:R3.5 3.5 17 17 2 M3.5 8 H20.5|a:R6 10.25 12 3 0.8 R6 15 12 3 0.8|b:R6 10.25 12 3 0.8";
        d["timeline"] = "s:R3 5 18 14 2 M3 9.5 H21|a:R9 12.25 7 3.75 0.8|b:R9 12.25 7 3.75 0.8|d:M5.5 14.1 H9 M16 14.1 H18.5";
        d["slicer.multi"] = "s:M11.5 6 H20.5 M11.5 12 H20.5 M11.5 18 H20.5|a:M3.5 6 L5.25 7.75 L8.5 4.25 M3.5 12 L5.25 13.75 L8.5 10.25 M3.5 18 L5.25 19.75 L8.5 16.25";
    }
}
