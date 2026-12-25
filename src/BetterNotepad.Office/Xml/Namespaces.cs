namespace BetterNotepad.Office.Xml;

/// <summary>
/// The namespaces this app reads, each with one fixed prefix used in <see cref="XElem.Name"/>. Strict files (ISO) use other
/// addresses for the same things: they get the same prefixes. Unknown namespaces keep the prefix the file gives them, marked
/// with "?" when it would collide with a known one.
/// </summary>
public static class Namespaces
{
    public const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public const string X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    public const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public const string M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    public const string C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public const string Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    public const string Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    public const string Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    public const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";

    private static readonly (string Prefix, string Uri)[] Known =
    [
        ("w", W), ("x", X), ("r", R), ("a", A), ("m", M), ("c", C), ("mc", Mc), ("wp", Wp), ("xdr", Xdr), ("pic", Pic), ("p", P),
        ("w", "http://purl.oclc.org/ooxml/wordprocessingml/main"),
        ("x", "http://purl.oclc.org/ooxml/spreadsheetml/main"),
        ("r", "http://purl.oclc.org/ooxml/officeDocument/relationships"),
        ("a", "http://purl.oclc.org/ooxml/drawingml/main"),
        ("m", "http://purl.oclc.org/ooxml/officeDocument/math"),
        ("c", "http://purl.oclc.org/ooxml/drawingml/chart"),
        ("wp", "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing"),
        ("xdr", "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"),
        ("pic", "http://purl.oclc.org/ooxml/drawingml/picture"),
        ("p", "http://purl.oclc.org/ooxml/presentationml/main"),
        ("cdr", "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"),
        ("v", "urn:schemas-microsoft-com:vml"),
        ("o", "urn:schemas-microsoft-com:office:office"),
        ("w10", "urn:schemas-microsoft-com:office:word"),
        ("xvml", "urn:schemas-microsoft-com:office:excel"),
        ("w14", "http://schemas.microsoft.com/office/word/2010/wordml"),
        ("w15", "http://schemas.microsoft.com/office/word/2012/wordml"),
        ("w16cid", "http://schemas.microsoft.com/office/word/2016/wordml/cid"),
        ("w16cex", "http://schemas.microsoft.com/office/word/2018/wordml/cex"),
        ("w16", "http://schemas.microsoft.com/office/word/2018/wordml"),
        ("w16du", "http://schemas.microsoft.com/office/word/2023/wordml/word16du"),
        ("w16sdtdh", "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash"),
        ("w16sdtfl", "http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock"),
        ("wne", "http://schemas.microsoft.com/office/word/2006/wordml"),
        ("w16se", "http://schemas.microsoft.com/office/word/2015/wordml/symex"),
        ("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"),
        ("wpg", "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"),
        ("wpc", "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"),
        ("wpi", "http://schemas.microsoft.com/office/word/2010/wordprocessingInk"),
        ("wp14", "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"),
        ("a14", "http://schemas.microsoft.com/office/drawing/2010/main"),
        ("a16", "http://schemas.microsoft.com/office/drawing/2014/main"),
        ("asvg", "http://schemas.microsoft.com/office/drawing/2016/SVG/main"),
        ("dgm", "http://schemas.openxmlformats.org/drawingml/2006/diagram"),
        ("dsp", "http://schemas.microsoft.com/office/drawing/2008/diagram"),
        ("c14", "http://schemas.microsoft.com/office/drawing/2007/8/2/chart"),
        ("c15", "http://schemas.microsoft.com/office/drawing/2012/chart"),
        ("c16", "http://schemas.microsoft.com/office/drawing/2014/chart"),
        ("cx", "http://schemas.microsoft.com/office/drawing/2014/chartex"),
        ("cs", "http://schemas.microsoft.com/office/drawing/2012/chartStyle"),
        ("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"),
        ("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"),
        ("x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"),
        ("xm", "http://schemas.microsoft.com/office/excel/2006/main"),
        ("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"),
        ("x18tc", "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"),
        ("p14", "http://schemas.microsoft.com/office/powerpoint/2010/main"),
        ("p15", "http://schemas.microsoft.com/office/powerpoint/2012/main"),
        ("p159", "http://schemas.microsoft.com/office/powerpoint/2015/09/main"),
        ("p1510", "http://schemas.microsoft.com/office/powerpoint/2015/10/main"),
        ("p16", "http://schemas.microsoft.com/office/powerpoint/2014/main"),
        ("p188", "http://schemas.microsoft.com/office/powerpoint/2018/8/main"),
        ("p223", "http://schemas.microsoft.com/office/powerpoint/2022/03/main"),
        ("ahyp", "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor"),
        ("adec", "http://schemas.microsoft.com/office/drawing/2017/decorative"),
        ("aink", "http://schemas.microsoft.com/office/drawing/2016/ink"),
        ("am3d", "http://schemas.microsoft.com/office/drawing/2017/model3d"),
        ("cx1", "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex"),
        ("cx2", "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex"),
        ("thm15", "http://schemas.microsoft.com/office/thememl/2012/main"),
        ("ac", "http://schemas.microsoft.com/office/drawing/2013/main/command"),
        ("pc", "http://schemas.microsoft.com/office/powerpoint/2013/main/command"),
        ("rel", "http://schemas.openxmlformats.org/package/2006/relationships"),
        ("ct", "http://schemas.openxmlformats.org/package/2006/content-types"),
        ("cp", "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"),
        ("dc", "http://purl.org/dc/elements/1.1/"),
        ("dcterms", "http://purl.org/dc/terms/"),
        ("vt", "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"),
        ("ep", "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"),
        ("b", "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"),
        ("sl", "http://schemas.openxmlformats.org/schemaLibrary/2006/main"),
        ("xml", "http://www.w3.org/XML/1998/namespace"),
        // after the usual ones: the first address of a prefix is the one we write
        ("dgm", "http://purl.oclc.org/ooxml/drawingml/diagram"),
        ("cdr", "http://purl.oclc.org/ooxml/drawingml/chartDrawing"),
    ];

    /// <summary>
    /// The namespaces of OpenDocument with the prefixes everybody writes, and those of LibreOffice's extensions. They stand apart: they are not
    /// declared in what is written for Office, and a prefix of an Office file is never taken for one of them.
    /// </summary>
    public static readonly IReadOnlyDictionary<string, string> OpenDocument = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["office"] = "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
        ["style"] = "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
        ["text"] = "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
        ["table"] = "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
        ["draw"] = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
        ["fo"] = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
        ["xlink"] = "http://www.w3.org/1999/xlink",
        ["dc"] = "http://purl.org/dc/elements/1.1/",
        ["meta"] = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
        ["number"] = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
        ["svg"] = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
        ["chart"] = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
        ["dr3d"] = "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0",
        ["math"] = "http://www.w3.org/1998/Math/MathML",
        ["form"] = "urn:oasis:names:tc:opendocument:xmlns:form:1.0",
        ["script"] = "urn:oasis:names:tc:opendocument:xmlns:script:1.0",
        ["config"] = "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
        ["presentation"] = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
        ["anim"] = "urn:oasis:names:tc:opendocument:xmlns:animation:1.0",
        ["smil"] = "urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0",
        ["db"] = "urn:oasis:names:tc:opendocument:xmlns:database:1.0",
        ["manifest"] = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
        ["of"] = "urn:oasis:names:tc:opendocument:xmlns:of:1.2",
        ["ooo"] = "http://openoffice.org/2004/office",
        ["ooow"] = "http://openoffice.org/2004/writer",
        ["oooc"] = "http://openoffice.org/2004/calc",
        ["officeooo"] = "http://openoffice.org/2009/office",
        ["tableooo"] = "http://openoffice.org/2009/table",
        ["drawooo"] = "http://openoffice.org/2010/draw",
        ["rpt"] = "http://openoffice.org/2005/report",
        ["loext"] = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
        ["calcext"] = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0",
        ["field"] = "urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0",
        ["formx"] = "urn:openoffice:names:experimental:ooxml-odf-interop:xmlns:form:1.0",
        ["css3t"] = "http://www.w3.org/TR/css3-text/",
        ["xforms"] = "http://www.w3.org/2002/xforms",
        ["grddl"] = "http://www.w3.org/2003/g/data-view#",
        ["xhtml"] = "http://www.w3.org/1999/xhtml",
    };

    private static readonly Dictionary<string, string> PrefixByOpenDocumentUri = OpenDocument.ToDictionary(k => k.Value, k => k.Key, StringComparer.Ordinal);

    private static readonly Dictionary<string, string> PrefixByUri = Known.GroupBy(k => k.Uri).ToDictionary(g => g.Key, g => g.First().Prefix, StringComparer.Ordinal);

    private static readonly Dictionary<string, string> UriByPrefix = Known.GroupBy(k => k.Prefix).ToDictionary(g => g.Key, g => g.First().Uri, StringComparer.Ordinal);

    private static readonly Dictionary<string, string> StrictByPrefix = Known.Where(k => k.Uri.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal))
        .ToDictionary(k => k.Prefix, k => k.Uri, StringComparer.Ordinal);

    /// <summary>The fixed prefix of a namespace; an unknown one keeps the file's prefix.</summary>
    public static string PrefixOf(string uri, string filePrefix) =>
        uri.Length == 0 ? "" : PrefixByUri.TryGetValue(uri, out var p) || PrefixByOpenDocumentUri.TryGetValue(uri, out p) ? p : filePrefix.Length == 0 || UriByPrefix.ContainsKey(filePrefix) ? "?" + filePrefix : filePrefix;

    /// <summary>Every fixed prefix with its usual (transitional) address.</summary>
    public static IEnumerable<KeyValuePair<string, string>> Usual => UriByPrefix;

    /// <summary>The (transitional) address of a fixed prefix, null for an unknown one.</summary>
    public static string? UriOf(string prefix) => UriByPrefix.GetValueOrDefault(prefix);

    /// <summary>The address of a fixed prefix in an ISO strict file, null when strict files use the ordinary one.</summary>
    public static string? StrictUriOf(string prefix) => StrictByPrefix.GetValueOrDefault(prefix);

    /// <summary>Extensions whose content this app can show: an mc:Choice requiring only these is taken, else the fallback.</summary>
    public static bool Understands(string prefix) => prefix is "wps" or "wpg" or "wpc" or "w14" or "w15" or "wp14" or "a14" or "a16" or "x14" or "x15" or "c14" or "asvg" or "tsle";
}
