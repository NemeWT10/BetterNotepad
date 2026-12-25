using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>How the sheets are looked at, in the settings LibreOffice reads.</summary>
internal static class OdsViewWriter
{
    private static string Item(string name, string type, string value) => $"<config:config-item config:name=\"{name}\" config:type=\"{type}\">{XmlText.Content(value)}</config:config-item>";

    public static string Write(Workbook book, OfficePackage from)
    {
        var sb = new StringBuilder();
        foreach (var s in book.Sheets)
        {
            if (s.Kind != SheetKind.Worksheet) continue;
            var v = s.View;
            void Int(string name, int value) => sb.Append(Item(name, "int", value.ToString(CultureInfo.InvariantCulture)));
            void Short(string name, int value) => sb.Append(Item(name, "short", value.ToString(CultureInfo.InvariantCulture)));
            void Flag(string name, bool value) => sb.Append(Item(name, "boolean", value ? "true" : "false"));
            sb.Append($"<config:config-item-map-entry config:name=\"{XmlText.Attr(s.Name)}\">");
            Int("CursorPositionX", v.Selection.Active.Column);
            Int("CursorPositionY", v.Selection.Active.Row);
            var pane = v.Pane is { State: not PaneState.None } p ? p : null;
            var mode = pane?.State == PaneState.Frozen ? 2 : 1;
            int left = v.TopLeft.Column, top = v.TopLeft.Row;
            double x = pane?.SplitX ?? 0, y = pane?.SplitY ?? 0;
            Short("HorizontalSplitMode", x > 0 ? mode : 0);
            Short("VerticalSplitMode", y > 0 ? mode : 0);
            // frozen: the first column that moves; split: pixels
            Int("HorizontalSplitPosition", x <= 0 ? 0 : mode == 2 ? left + (int)x : (int)(x / 15));
            Int("VerticalSplitPosition", y <= 0 ? 0 : mode == 2 ? top + (int)y : (int)(y / 15));
            Short("ActiveSplitRange", pane is null ? 2 : (x > 0, y > 0) switch { (true, true) => 3, (true, false) => 1, _ => 2 });
            Int("PositionLeft", left);
            Int("PositionRight", x > 0 ? pane!.TopLeft.Column : 0);
            Int("PositionTop", y > 0 ? top : 0);
            Int("PositionBottom", y > 0 ? pane!.TopLeft.Row : top);
            Short("ZoomType", 0);
            Int("ZoomValue", v.Zoom);
            Flag("ShowPageBreakPreview", v.Kind == SheetViewKind.PageBreaks);
            Flag("ShowZeroValues", v.Zeros);
            Flag("ShowFormulas", v.Formulas);
            Flag("ShowGrid", v.GridLines);
            Flag("HasColumnRowHeaders", v.Headings);
            Flag("IsOutlineSymbolsSet", v.OutlineSymbols);
            sb.Append("</config:config-item-map-entry>");
        }
        return "<office:settings><config:config-item-set config:name=\"ooo:view-settings\"><config:config-item-map-indexed config:name=\"Views\"><config:config-item-map-entry>" + Item("ViewId", "string", "view1")
            + $"<config:config-item-map-named config:name=\"Tables\">{sb}</config:config-item-map-named>{Item("ActiveTable", "string", book.Active.Name)}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>{Kept(from)}</office:settings>";
    }

    /// <summary>The other settings LibreOffice had in the file.</summary>
    private static string Kept(OfficePackage from)
    {
        const string part = ForeignFormats.KeepFolder + "opendocument.zip";
        if (!from.Exists(part)) return "";
        try
        {
            var zip = new ZipInput(new ZipSource(from.ReadBytes(part)));
            if (zip.Items.FirstOrDefault(static i => i.Name == "settings.xml") is not { } item) return "";
            var xml = OdfXml.Parse(zip.ReadAll(item));
            // only what uses the prefixes everybody uses can be copied as it stands
            return string.Concat((xml.Root.Child("office:settings")?.Children ?? []).Where(static s => s["config:name"] == "ooo:configuration-settings").Select(xml.Raw).Where(static s => s.StartsWith("<config:", StringComparison.Ordinal)));
        }
        catch (InvalidDataException)
        {
            return "";
        }
    }
}
