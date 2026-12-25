using System.Globalization;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Modules.Word;

/// <summary>A new, empty Word document: Word's usual styles and spacing, A4 (Letter where inches are used), text in the chosen font. The author is what the user set, nothing else is known about them.</summary>
internal static class BlankWordFile
{
    private const string UsualFonts = "<w:rFonts w:asciiTheme=\"minorHAnsi\" w:eastAsiaTheme=\"minorHAnsi\" w:hAnsiTheme=\"minorHAnsi\" w:cstheme=\"minorBidi\"/><w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/>";

    public static byte[] Create(OfficeNewOptions o)
    {
        using var p = NewDocument.Create(o.Polish ? "pl-PL" : "en-US", o.Author);
        if (o is not { FontName: "Calibri", FontSize: 11 })
        {
            var font = XmlText.Attr(o.FontName);
            var half = (int)Math.Round(o.FontSize * 2); // sizes are in half points
            p.SetText("word/styles.xml", p.ReadText("word/styles.xml").Replace(UsualFonts,
                $"<w:rFonts w:ascii=\"{font}\" w:eastAsia=\"{font}\" w:hAnsi=\"{font}\" w:cs=\"{font}\"/><w:sz w:val=\"{half}\"/><w:szCs w:val=\"{half}\"/>", StringComparison.Ordinal));
        }
        if (!RegionInfo.CurrentRegion.IsMetric)
            p.SetText("word/document.xml", p.ReadText("word/document.xml").Replace("<w:pgSz w:w=\"11906\" w:h=\"16838\"/>", "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>", StringComparison.Ordinal));
        return p.ToBytes();
    }
}
