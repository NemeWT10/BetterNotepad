using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Formats;

/// <summary>
/// Pictures of what a format cannot say, such as a chart in Rich Text Format. Converters have no graphics of their own: the program sets
/// <see cref="Paint"/> when it starts as a converter; without it such things are left out.
/// </summary>
public static class ForeignPictures
{
    /// <summary>A drawing (w:drawing) from a part of the package, as PNG; the size is in points. Null when it cannot be drawn.</summary>
    public static Func<OfficePackage, string, XElem, double, double, byte[]?>? Paint { get; set; }
}
