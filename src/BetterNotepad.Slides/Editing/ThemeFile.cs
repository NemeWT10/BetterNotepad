using BetterNotepad.Office.Package;

namespace BetterNotepad.Slides.Editing;

/// <summary>The theme in a file: a theme of its own (.thmx), or that of the first master of a presentation or template.</summary>
public static class ThemeFile
{
    /// <summary>What <see cref="PresentationEditor.SetTheme(OfficePackage, string)"/> takes; null = there is no theme in it, or it is no such file at all.</summary>
    public static (OfficePackage Package, string Part)? Open(byte[] bytes)
    {
        OfficePackage package;
        try
        {
            package = OfficePackage.Open(bytes);
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or NotSupportedException or ArgumentException)
        {
            return null; // damaged, protected with a password, something else
        }
        try
        {
            var main = package.MainPart;
            var part = package.PartByKind(main, "slideMaster") is { } master ? package.PartByKind(master, "theme") : package.PartByKind(main, "theme");
            if (part is not null && package.ReadXml(part)?.Path("a:themeElements", "a:fmtScheme") is not null) return (package, part);
        }
        catch (Exception ex) when (ex is InvalidDataException or System.Xml.XmlException or FormatException or KeyNotFoundException)
        {
            // the theme itself cannot be read
        }
        package.Dispose();
        return null;
    }
}
