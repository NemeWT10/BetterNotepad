using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>What cells can say besides their value: that a formula spills, that an error is one of the newer kinds.</summary>
internal static class XlsbMetadata
{
    private static readonly string[] Actions =
    [
        "ghostRow", "ghostCol", "edit", "delete", "copy", "pasteAll", "pasteFormulas", "pasteValues", "pasteFormats", "pasteComments", "pasteDataValidation", "pasteBorders", "pasteColWidths",
        "pasteNumberFormats", "merge", "splitFirst", "splitAll", "rowColShift", "clearAll", "clearFormats", "clearContents", "clearComments", "assign", "", "", "", "", "", "coerce", "adjust", "cellMeta",
    ];

    /// <summary>Null: it holds members of OLAP cubes, which are left behind, and with them all marks of cells.</summary>
    public static string? ToXml(byte[] data)
    {
        var r = new BrtReader(data);
        List<string> types = [], future = [], blocks = [], cells = [], values = [];
        var (name, ofCells, block) = ("", false, "");
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.BeginEsmdx: return null;
                case Brt.Mdtinfo:
                    uint flags = r.U32(), version = r.U32();
                    types.Add($"<metadataType name=\"{XlsXml.Attr(r.Text())}\" minSupportedVersion=\"{version}\"{string.Concat(Actions.Select((a, i) => a.Length > 0 && (flags >> i & 1) != 0 ? $" {a}=\"1\"" : ""))}/>");
                    break;
                case Brt.BeginEsfmd:
                    r.Skip(4);
                    name = r.Text();
                    blocks.Clear();
                    break;
                case Brt.BeginFmd: block = ""; break;
                case Brt.EndDynamicArrayPr:
                    var array = r.U16();
                    block = $"<ext uri=\"{{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}}\"><xda:dynamicArrayProperties fDynamic=\"{array & 1}\" fCollapsed=\"{array >> 1 & 1}\"/></ext>";
                    break;
                case Brt.EndRichValueBlock:
                    r.Skip(4);
                    block = $"<ext uri=\"{{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}}\"><xlrd:rvb i=\"{r.I32()}\"/></ext>";
                    break;
                case Brt.EndFmd: blocks.Add(block.Length == 0 ? "<bk/>" : $"<bk><extLst>{block}</extLst></bk>"); break;
                case Brt.EndEsfmd: future.Add($"<futureMetadata name=\"{XlsXml.Attr(name)}\" count=\"{blocks.Count}\">{string.Concat(blocks)}</futureMetadata>"); break;
                case Brt.BeginEsmdb:
                    r.Skip(4);
                    ofCells = r.I32() != 0;
                    break;
                case Brt.Mdb:
                    var sb = new StringBuilder("<bk>");
                    for (var n = r.I32(); n > 0; n--) sb.Append($"<rc t=\"{r.I32()}\" v=\"{r.I32()}\"/>");
                    (ofCells ? cells : values).Add(sb.Append("</bk>").ToString());
                    break;
            }
        }
        return $"{Utf8Xml.Head}<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:xlrd=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\" xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\">"
            + $"<metadataTypes count=\"{types.Count}\">{string.Concat(types)}</metadataTypes>{string.Concat(future)}"
            + (cells.Count > 0 ? $"<cellMetadata count=\"{cells.Count}\">{string.Concat(cells)}</cellMetadata>" : "") + (values.Count > 0 ? $"<valueMetadata count=\"{values.Count}\">{string.Concat(values)}</valueMetadata>" : "") + "</metadata>";
    }
}
