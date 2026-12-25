using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>How the sheets were last looked at: settings.xml as LibreOffice fills it (Excel writes none).</summary>
internal sealed class OdsViews
{
    private readonly Dictionary<string, Dictionary<string, string>> _tables = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _view = new(StringComparer.Ordinal);

    public OdsViews(OdfDocument document)
    {
        var settings = document.SettingsRoot.Child("office:settings");
        var set = settings?.ChildrenNamed("config:config-item-set").FirstOrDefault(static s => s["config:name"] == "ooo:view-settings");
        var view = set?.ChildrenNamed("config:config-item-map-indexed").FirstOrDefault(static s => s["config:name"] == "Views")?.Child("config:config-item-map-entry");
        if (view is null) return;
        Items(view, _view);
        foreach (var t in view.ChildrenNamed("config:config-item-map-named").FirstOrDefault(static s => s["config:name"] == "Tables")?.ChildrenNamed("config:config-item-map-entry") ?? [])
            if (t["config:name"] is { } name) Items(t, _tables[name] = new Dictionary<string, string>(StringComparer.Ordinal));
    }

    private static void Items(XElem holder, Dictionary<string, string> to)
    {
        foreach (var i in holder.ChildrenNamed("config:config-item"))
            if (i["config:name"] is { } name) to[name] = i.Text;
    }

    public string? Active => _view.GetValueOrDefault("ActiveTable");

    public bool HasTabs => _view.GetValueOrDefault("HasSheetTabs") != "false";

    /// <summary>The sheetView element of a sheet.</summary>
    /// <param name="name">Its name in the old file.</param>
    public string Of(string name, bool selected, bool rightToLeft)
    {
        var own = _tables.GetValueOrDefault(name);
        string? S(string item) => own?.GetValueOrDefault(item) ?? _view.GetValueOrDefault(item);
        int I(string item) => int.TryParse(own?.GetValueOrDefault(item), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var n) ? Math.Max(0, n) : 0;
        static string At(int row, int column) => OdsReference.Area(Math.Min(row, OdsReference.Rows - 1), Math.Min(column, OdsReference.Columns - 1), Math.Min(row, OdsReference.Rows - 1), Math.Min(column, OdsReference.Columns - 1));

        var attributes = (S("ShowGrid") == "false" ? " showGridLines=\"0\"" : "") + (S("HasColumnRowHeaders") == "false" ? " showRowColHeaders=\"0\"" : "") + (S("ShowZeroValues") == "false" ? " showZeros=\"0\"" : "")
            + (S("ShowFormulas") == "true" ? " showFormulas=\"1\"" : "") + (rightToLeft ? " rightToLeft=\"1\"" : "") + (selected ? " tabSelected=\"1\"" : "") + (S("IsOutlineSymbolsSet") == "false" ? " showOutlineSymbols=\"0\"" : "");
        if (S("ShowPageBreakPreview") == "true") attributes += " view=\"pageBreakPreview\"";
        if (int.TryParse(S("ZoomValue"), NumberStyles.None, CultureInfo.InvariantCulture, out var zoom) && zoom is >= 10 and <= 400 and not 100 && S("ZoomType") is null or "0") attributes += $" zoomScale=\"{zoom}\" zoomScaleNormal=\"{zoom}\"";

        int acrossMode = I("HorizontalSplitMode"), downMode = I("VerticalSplitMode"), left = I("PositionLeft"), top = I("PositionTop"), right = I("PositionRight"), bottom = I("PositionBottom");
        var cursor = At(I("CursorPositionY"), I("CursorPositionX"));
        var selection = $"activeCell=\"{cursor}\" sqref=\"{cursor}\"";
        if (acrossMode == 0 && downMode == 0)
        {
            // one pane: it counts as the lower one
            if (bottom + left > 0) attributes += $" topLeftCell=\"{At(bottom, left)}\"";
            return $"<sheetView{attributes} workbookViewId=\"0\"><selection {selection}/></sheetView>";
        }
        var frozen = acrossMode == 2 || downMode == 2;
        double x = I("HorizontalSplitPosition"), y = I("VerticalSplitPosition");
        // frozen: the first row and column that moves; split: pixels
        if (acrossMode == 0) x = 0;
        else x = frozen ? Math.Max(0, x - left) : x * 15;
        if (downMode == 0) y = 0;
        else y = frozen ? Math.Max(0, y - top) : y * 15;
        if (x == 0 && y == 0) return $"<sheetView{attributes} workbookViewId=\"0\"><selection {selection}/></sheetView>";
        if (x == 0) right = left;
        if (y == 0) top = bottom;
        var pane = x > 0 && y > 0 ? "bottomRight" : x > 0 ? "topRight" : "bottomLeft";
        if (left + top > 0) attributes += $" topLeftCell=\"{At(top, left)}\"";
        int scrolledRow = y > 0 ? bottom : top, scrolledColumn = x > 0 ? right : left;
        if (frozen) (scrolledRow, scrolledColumn) = (y > 0 ? Math.Max(bottom, top + (int)y) : top, x > 0 ? Math.Max(right, left + (int)x) : left);
        var split = (x > 0 ? $" xSplit=\"{x.ToString(CultureInfo.InvariantCulture)}\"" : "") + (y > 0 ? $" ySplit=\"{y.ToString(CultureInfo.InvariantCulture)}\"" : "");
        return $"<sheetView{attributes} workbookViewId=\"0\"><pane{split} topLeftCell=\"{At(scrolledRow, scrolledColumn)}\" activePane=\"{pane}\"{(frozen ? " state=\"frozen\"" : "")}/><selection pane=\"{pane}\" {selection}/></sheetView>";
    }
}
