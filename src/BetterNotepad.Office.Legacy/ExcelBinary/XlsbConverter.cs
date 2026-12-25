using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Protection;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>
/// .xlsb, Excel's binary workbook: a package like an .xlsx with some of its parts in records instead of XML. Those are rewritten, all others
/// (theme, drawings, charts, pictures, conversations) are carried over with their links. Macros, controls and connections stay behind.
/// </summary>
internal sealed class XlsbConverter : IForeignConverter
{
    private const string Main = "application/vnd.openxmlformats-officedocument.spreadsheetml.", MicrosoftMain = "application/vnd.ms-excel.";

    public ForeignResult Write(ForeignFormat format, byte[] package, ForeignOptions options) => throw new ForeignException(ForeignProblem.Unsupported, "Binary workbooks are not written.");

    public ForeignResult Read(ForeignFormat format, byte[] file, ForeignOptions options)
    {
        if (OfficePackage.IsCompoundFile(file)) file = Open(file, options.Password);
        if (file is not [0x50, 0x4B, ..]) throw new ForeignException(ForeignProblem.Unsupported, "This is not an Excel workbook.");
        using var from = OfficePackage.Open(file);
        return new Work(from).Run();
    }

    private static byte[] Open(byte[] file, string? password)
    {
        var r = OfficeCrypto.Decrypt(file, password);
        // a password known from before, but the file is one of those Excel protects with its built-in one
        if (r.Status == DecryptStatus.WrongPassword && OfficeCrypto.Decrypt(file) is { Status: DecryptStatus.Ok } d) r = d;
        return r.Status switch
        {
            DecryptStatus.Ok => r.Package!,
            DecryptStatus.PasswordRequired => throw new ForeignException(ForeignProblem.Encrypted, "The file is protected with a password."),
            DecryptStatus.WrongPassword => throw new ForeignException(ForeignProblem.WrongPassword, "The password is wrong."),
            DecryptStatus.Unsupported => throw new ForeignException(ForeignProblem.Unsupported, "The file is protected in a way that is not supported."),
            _ => throw new ForeignException(ForeignProblem.Damaged, "The protection of the file is damaged."),
        };
    }

    private sealed class Work(OfficePackage from)
    {
        private readonly OfficePackage _to = OfficePackage.CreateEmpty();

        /// <summary>Old part → new part.</summary>
        private readonly Dictionary<string, string> _names = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _taken = new(StringComparer.OrdinalIgnoreCase);
        private readonly SortedDictionary<LossKind, int> _losses = [];
        private XlsbBook _book = null!;
        private XlsbStyles _styles = null!;
        private bool _marks;

        public ForeignResult Run()
        {
            var main = from.MainPart;
            if (!main.EndsWith(".bin", StringComparison.OrdinalIgnoreCase)) throw new ForeignException(ForeignProblem.Unsupported, "This is not a binary workbook.");
            FindLeftBehind();
            _book = new XlsbBook(from, main, l => Fate(l) == Kept.Yes);
            _styles = new XlsbStyles(from.PartByKind(main, "styles") is { } styles ? from.ReadBytes(styles) : null);
            // marks of cells point into this part: without it they mean nothing
            var metadata = from.PartByKind(main, "sheetMetadata");
            _marks = metadata is not null && XlsbMetadata.ToXml(from.ReadBytes(metadata)) is not null;
            foreach (var link in from.RelsOf(""))
                if (!link.External && Fate(link) == Kept.Yes && Carry(link) is { } part) _to.AddRel("", link.Type, part, id: link.Id);
            if (!_to.RelsOf(_names[main]).Any(static l => l.Kind == "styles"))
            {
                _to.SetText("xl/styles.xml", _styles.Xml, Main + "styles+xml");
                _to.AddRel(_names[main], "styles", "xl/styles.xml");
            }
            return new ForeignResult(_to.ToBytes(), [.. _losses.Select(static l => new ForeignLoss(l.Key, l.Value))]);
        }

        /// <summary>
        /// Pivot tables of a cube and their slicers are described by things no part made here has: what they show stays in the cells. Connections
        /// go too, unless a pivot table of a database names one.
        /// </summary>
        private void FindLeftBehind()
        {
            var links = from.PartNames.Where(static p => p.EndsWith(".bin", StringComparison.OrdinalIgnoreCase)).Prepend("").SelectMany(p => from.RelsOf(p)).Where(l => !l.External && from.Exists(l.Target)).DistinctBy(static l => l.Target).ToList();
            var connected = false;
            foreach (var l in links.Where(static l => l.Kind == "pivotCacheDefinition"))
            {
                var data = from.ReadBytes(l.Target);
                if (XlsbPivotCache.IsCube(data)) _left[l.Target] = null;
                else connected |= XlsbPivotCache.IsExternal(data);
            }
            foreach (var l in links.Where(l => l.Kind == "pivotTable" && from.RelsOf(l.Target).Any(c => _left.ContainsKey(c.Target)))) _left[l.Target] = LossKind.PivotTables;
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var l in links.Where(static l => l.Kind == "slicerCache"))
                if (XlsbSlicer.NameOfCube(from.ReadBytes(l.Target)) is { } name)
                {
                    names.Add(name);
                    _left[l.Target] = null;
                }
            foreach (var l in links.Where(l => l.Kind == "slicer" && XlsbSlicer.Uses(from.ReadBytes(l.Target), names))) _left[l.Target] = LossKind.Slicers;
            if (connected) return;
            foreach (var l in links.Where(static l => l.Kind == "connections")) _left[l.Target] = LossKind.Connections;
        }

        /// <summary>Parts that stay behind for what is in them, and what the user is told about it.</summary>
        private readonly Dictionary<string, LossKind?> _left = new(StringComparer.OrdinalIgnoreCase);

        private enum Kept { Yes, No }

        /// <summary>What becomes of the target of a link.</summary>
        private Kept Fate(Relationship link) => _left.ContainsKey(link.Target) ? Kept.No : link.Kind switch
        {
            "xlBinaryIndex" or "calcChain" or "vbaProject" or "vbaProjectSignature" or "xlMacrosheet" or "xlIntlMacrosheet" or "dialogsheet" or "attachedToolbars" or "ctrlProp" or "control" or "activeXControlBinary"
                or "queryTable" or "volatileDependencies" or "revisionHeaders" or "usernames" or "tableSingleCells" or "xmlMaps" or "wsSortMap" or "customProperty" or "webextension" or "customData"
                or "customDataProps" or "powerPivotData" or "model" => Kept.No,
            _ => Kept.Yes,
        };

        private LossKind? LossOf(Relationship link) => _left.TryGetValue(link.Target, out var told) ? told : link.Kind switch
        {
            "vbaProject" or "xlMacrosheet" or "xlIntlMacrosheet" => LossKind.Macros,
            "dialogsheet" or "ctrlProp" or "control" => LossKind.FormControls,
            "queryTable" or "powerPivotData" or "model" => LossKind.Connections,
            _ => null,
        };

        /// <summary>Brings a part and everything behind it into the new package; its new name, or null when it is of a kind that stays behind.</summary>
        private string? Carry(Relationship link)
        {
            var old = link.Target;
            if (_names.TryGetValue(old, out var known)) return known;
            if (!from.Exists(old)) return null;
            var binary = old.EndsWith(".bin", StringComparison.OrdinalIgnoreCase);
            var kind = binary ? link.Kind : "";
            var type = kind switch
            {
                "officeDocument" => Main + "sheet.main+xml", "worksheet" => Main + "worksheet+xml", "chartsheet" => Main + "chartsheet+xml", "styles" => Main + "styles+xml", "sharedStrings" => Main + "sharedStrings+xml",
                "table" => Main + "table+xml", "comments" => Main + "comments+xml", "externalLink" => Main + "externalLink+xml", "sheetMetadata" => Main + "sheetMetadata+xml",
                "pivotCacheDefinition" => Main + "pivotCacheDefinition+xml", "pivotCacheRecords" => Main + "pivotCacheRecords+xml", "pivotTable" => Main + "pivotTable+xml",
                "slicer" => MicrosoftMain + "slicer+xml", "slicerCache" => MicrosoftMain + "slicerCache+xml", "connections" => Main + "connections+xml",
                _ => null,
            };
            var part = old;
            if (type is not null) part = old[..^4] + ".xml";
            // records of a kind nobody knows are of no use in the new file; embedded objects and settings of printers are the same in both
            else if (binary && from.ContentTypeOf(old) is var given && given.StartsWith(MicrosoftMain, StringComparison.Ordinal)) return null;
            for (var i = 2; !_taken.Add(part); i++) part = old[..^4] + "_" + i + ".xml";
            _names[old] = part;

            // the links first: elements that point to something left behind are left out as well
            foreach (var next in from.RelsOf(old))
            {
                if (next.External)
                {
                    _to.AddRel(part, next.Type, next.Target, external: true, next.Id);
                    continue;
                }
                if (Fate(next) == Kept.No)
                {
                    if (LossOf(next) is { } loss) _losses[loss] = _losses.GetValueOrDefault(loss) + 1;
                    continue;
                }
                if (Carry(next) is { } target) _to.AddRel(part, next.Type, target, id: next.Id);
            }

            var data = from.ReadBytes(old);
            if (type is null)
            {
                _to.SetPart(part, data, from.ContentTypeOf(old));
                return part;
            }
            bool HasLink(string id) => _to.RelById(part, id) is not null;
            switch (kind)
            {
                case "worksheet": _to.SetPart(part, XlsbSheet.ToXml(data, _book, _styles, HasLink, _marks), type); break;
                case "pivotCacheRecords":
                    // the records mean something only to one who knows the fields
                    if (from.PartNames.Select(p => (Part: p, Links: from.RelsOf(p))).FirstOrDefault(p => p.Links.Any(l => l.Kind == "pivotCacheRecords" && l.Target == old)).Part is not { } owner)
                    {
                        _names.Remove(old);
                        return null;
                    }
                    _to.SetPart(part, new XlsbPivotCache(from.ReadBytes(owner), _book, HasLink).RecordsXml(data), type);
                    break;
                case "sharedStrings": _to.SetPart(part, XlsbTexts.SharedXml(data, _styles), type); break;
                default:
                    _to.SetText(part, kind switch
                    {
                        "officeDocument" => _book.ToXml(HasLink),
                        "chartsheet" => XlsbSheet.ChartSheetXml(data, HasLink),
                        "styles" => _styles.Xml,
                        "table" => XlsbTable.ToXml(data, _book),
                        "comments" => XlsbTexts.CommentsXml(data, _styles),
                        "externalLink" => XlsbExternal.ToXml(data),
                        "sheetMetadata" => XlsbMetadata.ToXml(data) ?? $"{Utf8Xml.Head}<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>",
                        "pivotCacheDefinition" => new XlsbPivotCache(data, _book, HasLink).Xml,
                        "pivotTable" => XlsbPivotTable.ToXml(data),
                        "slicer" => XlsbSlicer.ViewsXml(data),
                        "slicerCache" => XlsbSlicer.CacheXml(data),
                        "connections" => XlsbConnections.ToXml(data),
                        _ => throw new InvalidOperationException(),
                    }, type);
                    break;
            }
            return part;
        }
    }
}
