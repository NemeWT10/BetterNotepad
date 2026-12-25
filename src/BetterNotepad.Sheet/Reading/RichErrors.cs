using BetterNotepad.Office.Package;

namespace BetterNotepad.Sheet.Reading;

/// <summary>
/// Errors the file format has no word for (#SPILL!, #CALC!): a cell says #VALUE! there and points with "vm" at what it really is, over
/// four tables in two parts.
/// </summary>
internal static class RichErrors
{
    /// <summary>"vm" of a cell → its error.</summary>
    public static Dictionary<int, CellError> Read(OfficePackage package, string mainPart)
    {
        var result = new Dictionary<int, CellError>();
        try
        {
            if (package.PartByKind(mainPart, "sheetMetadata") is not { } meta || package.ReadXml(meta) is not { } root || root.Child("x:valueMetadata") is not { } values) return result;
            if (package.PartByKind(mainPart, "rdRichValue") is not { } richPart || package.ReadXml(richPart) is not { } rich || package.PartByKind(mainPart, "rdRichValueStructure") is not { } structurePart || package.ReadXml(structurePart) is not { } structures) return result;
            var blocks = root.ChildrenNamed("x:futureMetadata").FirstOrDefault(f => f["name"] == "XLRICHVALUE")?.Children.Where(c => c.Local == "bk").ToArray() ?? [];
            for (var i = 0; i < values.Children.Count; i++)
            {
                if (values.Children[i].Child("x:rc")?.Int("v") is not { } v || (uint)v >= (uint)blocks.Length || blocks[v].Descendants().FirstOrDefault(e => e.Local == "rvb")?.Int("i") is not { } r || (uint)r >= (uint)rich.Children.Count) continue;
                var value = rich.Children[r];
                if (value.Int("s") is not { } s || (uint)s >= (uint)structures.Children.Count || structures.Children[s]["t"] != "_error") continue;
                var at = structures.Children[s].Children.ToList().FindIndex(k => k["n"] == "errorType");
                if (at < 0 || at >= value.Children.Count) continue;
                CellError? error = value.Children[at].Text switch { "8" => CellError.Spill, "13" => CellError.Calc, _ => null };
                if (error is { } e) result[i + 1] = e;
            }
        }
        catch (InvalidDataException) { }
        return result;
    }
}
