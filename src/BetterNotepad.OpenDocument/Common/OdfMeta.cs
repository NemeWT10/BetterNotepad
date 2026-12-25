using System.Globalization;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Title, author, dates, keywords and own properties: meta.xml ↔ docProps/core.xml, app.xml and custom.xml.</summary>
public static class OdfMeta
{
    private const string Core = "docProps/core.xml", App = "docProps/app.xml", Custom = "docProps/custom.xml", Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
    private const string CoreKind = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
    private const string PropsNames = "http://schemas.openxmlformats.org/officeDocument/2006/";

    /// <summary>What Office keeps among its own properties and OpenDocument has no element for.</summary>
    private static readonly string[] AppNames = ["Company", "Manager"];
    private static readonly string[] CoreNames = ["category", "contentStatus"];

    /// <summary>Writes the properties of the document into a package made from it.</summary>
    public static void Read(OdfDocument document, OfficePackage to)
    {
        if (document.MetaRoot.Child("office:meta") is not { } meta) return;
        string? Text(string name) => meta.Child(name)?.Text is { Length: > 0 } t ? t : null;
        var own = meta.ChildrenNamed("meta:user-defined").Where(u => u["meta:name"] is { Length: > 0 } && u.Text.Length > 0).ToList();
        string? Take(string name)
        {
            if (own.Find(u => u["meta:name"] == name) is not { } u) return null;
            own.Remove(u);
            return u.Text;
        }

        var sb = new StringBuilder(Head).Append("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" "
            + "xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">");
        var keywords = string.Join(", ", meta.ChildrenNamed("meta:keyword").Select(k => k.Text).Where(k => k.Length > 0));
        foreach (var (name, value) in new[]
        {
            ("dc:title", Text("dc:title")), ("dc:subject", Text("dc:subject")), ("dc:creator", Text("meta:initial-creator") ?? Text("dc:creator")), ("cp:keywords", keywords.Length > 0 ? keywords : null),
            ("dc:description", Text("dc:description")), ("cp:lastModifiedBy", Text("dc:creator")), ("cp:revision", int.TryParse(Text("meta:editing-cycles"), out var n) && n > 0 ? Text("meta:editing-cycles") : null),
            ("dc:language", Text("dc:language")), ("cp:category", Take("category")), ("cp:contentStatus", Take("contentStatus")),
        })
            if (value is not null) sb.Append($"<{name}>{XmlText.Content(value)}</{name}>");
        foreach (var (name, value) in new[] { ("dcterms:created", Text("meta:creation-date")), ("dcterms:modified", Text("dc:date")) })
            if (OdfUnits.Date(value) is { } date) sb.Append($"<{name} xsi:type=\"dcterms:W3CDTF\">{date.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture)}Z</{name}>");
        to.SetText(Core, sb.Append("</cp:coreProperties>").ToString(), "application/vnd.openxmlformats-package.core-properties+xml");
        to.AddRel("", CoreKind, Core);

        sb.Clear().Append(Head).Append($"<Properties xmlns=\"{PropsNames}extended-properties\">");
        if (OdfUnits.Duration(Text("meta:editing-duration")) is { TotalMinutes: >= 1 } time) sb.Append(CultureInfo.InvariantCulture, $"<TotalTime>{(long)time.TotalMinutes}</TotalTime>");
        foreach (var name in AppNames)
            if (Take(name) is { } value) sb.Append($"<{name}>{XmlText.Content(value)}</{name}>");
        to.SetText(App, sb.Append("</Properties>").ToString(), "application/vnd.openxmlformats-officedocument.extended-properties+xml");
        to.AddRel("", "extended-properties", App);

        if (own.Count == 0) return;
        sb.Clear().Append(Head).Append($"<Properties xmlns=\"{PropsNames}custom-properties\" xmlns:vt=\"{PropsNames}docPropsVTypes\">");
        var pid = 2;
        foreach (var u in own.DistinctBy(u => u["meta:name"], StringComparer.OrdinalIgnoreCase))
        {
            var (type, value) = u["meta:value-type"] switch
            {
                "float" when OdfUnits.Number(u.Text) is { } v => ("r8", v.ToString("R", CultureInfo.InvariantCulture)),
                "boolean" => ("bool", u.Text == "true" ? "true" : "false"),
                "date" when OdfUnits.Date(u.Text) is { } d => ("filetime", d.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) + "Z"),
                _ => ("lpwstr", u.Text),
            };
            sb.Append($"<property fmtid=\"{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}\" pid=\"{pid++}\" name=\"{XmlText.Attr(u["meta:name"]!)}\"><vt:{type}>{XmlText.Content(value)}</vt:{type}></property>");
        }
        to.SetText(Custom, sb.Append("</Properties>").ToString(), "application/vnd.openxmlformats-officedocument.custom-properties+xml");
        to.AddRel("", "custom-properties", Custom);
    }

    /// <summary>The inside of meta.xml from the properties of a package.</summary>
    public static string Write(OfficePackage from)
    {
        var sb = new StringBuilder("<office:meta><meta:generator>").Append(OdfPackageWriter.Generator).Append("</meta:generator>");
        XElem? Root(string kind) => from.PartByKind("", kind) is { } part ? Parse(part) : null;
        XElem? Parse(string part)
        {
            try
            {
                return from.ReadXml(part);
            }
            catch (InvalidDataException)
            {
                return null;
            }
        }
        var core = Root("core-properties");
        var app = Root("extended-properties");
        string? Value(string name) => core?.Child(name)?.Text is { Length: > 0 } t ? t : null;
        void Put(string name, string? value)
        {
            if (value is { Length: > 0 }) sb.Append($"<{name}>{XmlText.Content(value)}</{name}>");
        }
        void Own(string name, string? value, string type = "string")
        {
            if (value is { Length: > 0 }) sb.Append($"<meta:user-defined meta:name=\"{XmlText.Attr(name)}\"{(type == "string" ? "" : $" meta:value-type=\"{type}\"")}>{XmlText.Content(value)}</meta:user-defined>");
        }
        Put("dc:title", Value("dc:title"));
        Put("dc:description", Value("dc:description"));
        Put("dc:subject", Value("dc:subject"));
        foreach (var k in (Value("cp:keywords") ?? "").Split([',', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)) Put("meta:keyword", k);
        Put("meta:initial-creator", Value("dc:creator"));
        Put("dc:creator", Value("cp:lastModifiedBy") ?? Value("dc:creator"));
        Put("meta:creation-date", Value("dcterms:created")?.TrimEnd('Z'));
        Put("dc:date", Value("dcterms:modified")?.TrimEnd('Z'));
        Put("meta:editing-cycles", Value("cp:revision"));
        if (app?.Children.FirstOrDefault(c => c.Local == "TotalTime")?.Text is { } minutes && int.TryParse(minutes, out var m) && m > 0) Put("meta:editing-duration", $"PT{m / 60}H{m % 60}M0S");
        Put("dc:language", Value("dc:language"));
        foreach (var name in CoreNames) Own(name, Value("cp:" + name));
        foreach (var name in AppNames) Own(name, app?.Children.FirstOrDefault(c => c.Local == name)?.Text);
        foreach (var p in Root("custom-properties")?.Children ?? [])
        {
            if (p["name"] is not { Length: > 0 } name || p.Children.FirstOrDefault() is not { } v) continue;
            Own(name, v.Local is "bool" ? v.Text is "1" or "true" ? "true" : "false" : v.Local == "filetime" ? v.Text.TrimEnd('Z') : v.Text,
                v.Local switch { "bool" => "boolean", "filetime" or "date" => "date", "r4" or "r8" or "decimal" or "i1" or "i2" or "i4" or "i8" or "int" or "ui1" or "ui2" or "ui4" or "ui8" or "uint" => "float", _ => "string" });
        }
        return sb.Append("</office:meta>").ToString();
    }
}
