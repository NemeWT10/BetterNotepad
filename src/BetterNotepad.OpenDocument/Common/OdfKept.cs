using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// Parts of a file that Office packages have no place for (macros, settings of the program that wrote it, its toolbars): they travel in the
/// package as one zip and are put back when the file is written again.
/// </summary>
public static class OdfKept
{
    private const string Part = ForeignFormats.KeepFolder + "opendocument.zip";

    /// <summary>One of the parts we carry along. A name that leads out of its folder is none: whoever unpacks our file would write it there.</summary>
    private static bool IsKept(string name)
    {
        if (name is "settings.xml" or "manifest.rdf") return true;
        return name.IndexOf('/') is > 0 and var at && name[..at] is "Basic" or "Scripts" or "Dialogs" or "Configurations2"
            && name.AsSpan().IndexOfAny('\\', ':') < 0 && !name.Split('/').Any(p => p is "." or "..");
    }

    public static void Read(OdfPackage from, OfficePackage to)
    {
        var parts = new Dictionary<string, (byte[] Data, string Type)>(StringComparer.Ordinal);
        if (from.IsFlat)
        {
            // only the settings: scripts of a flat file stand in the XML
            if (from.Document.SettingsRoot.Child("office:settings") is { } settings)
                parts["settings.xml"] = (System.Text.Encoding.UTF8.GetBytes($"<office:document-settings{OdfXml.AllNamespaces} office:version=\"1.3\">{from.Document.SettingsPart.Raw(settings)}</office:document-settings>"), "text/xml");
        }
        else
            foreach (var name in from.PartNames.Where(IsKept)) parts[name] = (from.Read(name), from.TypeOf(name));
        if (parts.Count == 0) return;
        var zip = new MemoryStream();
        var output = new ZipOutput(zip);
        // the media type is the first line of its own entry
        foreach (var (name, (data, type)) in parts)
        {
            output.Add(name, data);
            output.Add(name + "?type", System.Text.Encoding.UTF8.GetBytes(type.Length == 0 ? "-" : type), compress: false);
        }
        output.Finish();
        to.SetPart(Part, zip.ToArray(), "application/zip");
    }

    /// <summary>A setting of the program that wrote the file, among the kept parts; null when there is none.</summary>
    public static string? Setting(OfficePackage from, string name)
    {
        if (!from.Exists(Part)) return null;
        try
        {
            var zip = new ZipInput(new ZipSource(from.ReadBytes(Part)));
            return zip.Items.FirstOrDefault(i => i.Name == "settings.xml") is { } settings
                ? OdfXml.Parse(zip.ReadAll(settings)).Root.Descendants().FirstOrDefault(i => i.Name == "config:config-item" && i["config:name"] == name)?.Text : null;
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>Puts the kept parts into the file; false when there are none. What was written already stays.</summary>
    public static bool Write(OfficePackage from, OdfPackageWriter to)
    {
        if (!from.Exists(Part)) return false;
        var zip = new ZipInput(new ZipSource(from.ReadBytes(Part)));
        foreach (var item in zip.Items)
        {
            if (item.Name.EndsWith("?type", StringComparison.Ordinal) || !IsKept(item.Name)) continue;
            var type = zip.Items.FirstOrDefault(i => i.Name == item.Name + "?type") is { } t ? System.Text.Encoding.UTF8.GetString(zip.ReadAll(t)) : "";
            to.Add(item.Name, zip.ReadAll(item), type == "-" ? "" : type);
        }
        return true;
    }

    /// <summary>The parts that hold macros.</summary>
    public static bool HasMacros(OdfPackage package) => package.PartNames.Any(n => n.StartsWith("Basic/", StringComparison.Ordinal) && !n.EndsWith("script-lc.xml", StringComparison.Ordinal) || n.StartsWith("Scripts/", StringComparison.Ordinal));
}
