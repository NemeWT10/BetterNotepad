using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;
using BetterNotepad.Sheet.Storage;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet;

/// <summary>A part that left the package, with its links: undo may bring back what shows it.</summary>
internal sealed record StashedPart(byte[] Data, string ContentType, IReadOnlyList<Relationship> Rels);

/// <summary>Saving: parts nobody changed are copied as they are, changed sheets are written row by row around what stayed.</summary>
public sealed partial class Workbook
{
    private const string Main = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    /// <summary>Parts (pictures, the drawings of deleted sheets) that left the file and may come back by undo.</summary>
    internal Dictionary<string, StashedPart> Attic { get; } = new(StringComparer.OrdinalIgnoreCase);

    private readonly Dictionary<int, int> _savedStrings = []; // own text → place in the shared strings part
    private int _chartsApplied;
    private bool _calculateOnLoad;
    private int _lastSheetId; // numbers are not used again: a deleted sheet may come back

    /// <summary>Writes the workbook. The model afterwards counts as "what the file holds" (<see cref="WorkbookEditor.IsModified"/> only changes with <see cref="WorkbookEditor.MarkSaved"/>).</summary>
    public void SaveTo(Stream to)
    {
        UpdateParts();
        Package.SaveTo(to);
    }

    public byte[] ToBytes()
    {
        UpdateParts();
        return Package.ToBytes();
    }

    /// <summary>
    /// The part of saving that needs the workbook to hold still: brings the package up to date. <see cref="WritePackage"/> may then run on
    /// another thread while editing goes on (as long as this method is not called again meanwhile).
    /// </summary>
    public void UpdateParts()
    {
        WaitForWriting();
        if (ManualCalculation && CalculateOnSave && Editor.IsWaiting) Editor.RecalculateAll();
        WriteChanges();
    }

    private Task _writing = Task.CompletedTask;

    /// <summary>
    /// <see cref="UpdateParts"/> on another thread, and then a copy of the package as it is at that moment: a big sheet takes a tenth of a
    /// second and more, and the user is working. Reading goes on meanwhile; an edit waits until it is done (<see cref="HoldStill"/>).
    /// </summary>
    public Task<OfficePackage> ForkUpdatedAsync()
    {
        WaitForWriting();
        if (ManualCalculation && CalculateOnSave && Editor.IsWaiting) Editor.RecalculateAll(); // tells the views: here
        var job = Task.Run(() =>
        {
            WriteChanges();
            return Package.Fork();
        });
        _writing = job;
        return job;
    }

    /// <summary>Before anything in the workbook changes: ends a search that reads it, and waits for a writing.</summary>
    internal void HoldStill()
    {
        Seeking?.Abandon();
        WaitForWriting();
    }

    internal void WaitForWriting()
    {
        if (!_writing.IsCompleted) Task.WaitAny(_writing); // what went wrong there is told where it was asked for
    }

    /// <summary>The goal seek that is reading the workbook on another thread now.</summary>
    internal GoalSeek? Seeking { get; set; }

    private void WriteChanges()
    {
        foreach (var s in _sheets)
            if (s.Part is not null && !Package.Exists(s.Part)) Homeless(s);
        var sheets = _sheets.Where(s => s.IsDirty || s.Part is null).ToArray();
        var structure = (Dirty & (ChangeKind.Sheets | ChangeKind.Names)) != 0 || sheets.Any(s => s.Part is null);
        var mode = (Dirty & ChangeKind.Calculation) != 0;
        if (sheets.Length == 0 && !structure && !mode && !Styles.NamesChanged && ChartChanges.Count == _chartsApplied)
        {
            StashLooseParts();
            return;
        }
        foreach (var s in sheets) s.WaitLoaded();
        Strings.Wait();
        PrepareNewSheets(sheets);
        var parts = new PartsWriter(this);
        parts.Charts();
        _chartsApplied = ChartChanges.Count;
        var strings = new List<int>();
        var formulas = false;
        SettlePivotCaches();
        foreach (var s in sheets)
        {
            formulas |= (s.Dirty & (ChangeKind.Values | ChangeKind.Structure)) != 0 || s.Part is null;
            WriteSheet(s, parts, strings);
        }
        WritePivotCaches();
        WriteSlicerFilters();
        if (strings.Count > 0) WriteStrings(strings);
        WriteStyles();
        ActiveTab(out var tabChanged);
        if (structure || mode || tabChanged || (_calculateOnLoad && !FullCalculationOnLoad)) WriteWorkbook();
        if ((formulas || structure) && Package.PartByKind(MainPart, "calcChain") is { } chain)
        {
            // Excel makes a new one; a wrong one would make it repair the file
            Package.RemoveRel(MainPart, Package.RelsOf(MainPart).First(r => r.Kind == "calcChain").Id);
            Package.RemovePart(chain);
        }
        Dirty = ChangeKind.None;
        StashLooseParts();
    }

    /// <summary>Writes the package as <see cref="UpdateParts"/> left it.</summary>
    public void WritePackage(Stream to) => Package.SaveTo(to);

    /// <summary>After saving to a file: goes on with that file, so nothing of it has to stay in memory.</summary>
    public void UseSaved(OfficePackage saved)
    {
        if (saved == Package) return;
        saved.ContinueFrom(Package);
        Package.Dispose();
        Package = saved;
    }

    /// <summary>A sheet that was deleted, saved without and brought back by undo: it is written as a new one.</summary>
    private void Homeless(Worksheet s)
    {
        s.WaitLoaded();
        if (Attic.TryGetValue(s.Part!, out var was) && XmlParser.Parse(Split(was.Data).Frame) is { } root)
            // the pictures of its header and the one behind its cells are not known to the model: their links go along
            _carried[s] = [.. from name in (string[])["legacyDrawingHF", "picture"]
                              let link = was.Rels.FirstOrDefault(r => r.Id == root.Child("x:" + name)?["r:id"])
                              where link is not null
                              select (name, link)];
        s.Part = null;
        s.RelId = null;
        s.NotesShapes = null;
        foreach (var chunk in s.Store.Chunks)
            for (var i = 0; i < chunk.RowCount; i++) (chunk.Rows[i].Source, chunk.Rows[i].Flags) = (0, chunk.Rows[i].Flags | RowFlags.Dirty);
    }

    private readonly Dictionary<Worksheet, (string Element, Relationship Link)[]> _carried = [];

    /// <summary>What a sheet brought back by undo still shows from its old part: linked again, as elements of the new one.</summary>
    private string Carried(Worksheet s, string part)
    {
        if (!_carried.Remove(s, out var all)) return "";
        var sb = new StringBuilder();
        foreach (var (element, link) in all)
        {
            if (!link.External) Revive(link.Target);
            sb.Append($"<{element} r:id=\"{Package.AddRel(part, link.Type, link.Target, link.External)}\"/>");
        }
        return sb.ToString();
    }

    /// <summary>A free name for a part that no part which left the file ever had: undo would mistake one for the other.</summary>
    internal string FreshPart(string prefix, string extension)
    {
        for (var i = 1;; i++)
        {
            var name = prefix + i.ToString(System.Globalization.CultureInfo.InvariantCulture) + extension;
            if (!_partNames.Contains(name) && !Package.Exists(name) && !Attic.ContainsKey(name) && _partNames.Add(name)) return name;
        }
    }

    private readonly HashSet<string> _partNames = new(StringComparer.OrdinalIgnoreCase);

    private int DiffId(DiffStyle d)
    {
        var i = ((IEnumerable<DiffStyle>)Styles.Diffs).ToList().IndexOf(d);
        if (i >= 0) return i;
        Styles.Diffs = Styles.Diffs.Add(d);
        return Styles.Diffs.Count - 1;
    }

    // ───────────── sheets ─────────────

    private void PrepareNewSheets(Worksheet[] sheets)
    {
        foreach (var s in sheets)
        {
            if (s.Part is not null) continue;
            var part = FreshPart("xl/worksheets/sheet", ".xml");
            Package.SetText(part, "", Main + "worksheet+xml");
            s.Part = part;
            s.IsNew = true;
            s.RelId = Package.AddRel(MainPart, "worksheet", part);
            s.FileId = ++_lastSheetId;
        }
    }

    private void WriteSheet(Worksheet s, PartsWriter parts, List<int> strings)
    {
        var part = s.Part!;
        var isNew = s.IsNew;
        var old = isNew ? Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<worksheet xmlns=\"{Namespaces.X}\" xmlns:r=\"{Namespaces.R}\"{NewWorkbook.SheetPrefixes}><sheetData/>{Carried(s, part)}</worksheet>") : Package.ReadBytes(part);
        if (old is [0xFF, 0xFE, ..] or [0xFE, 0xFF, ..]) old = Encoding.UTF8.GetBytes(Package.ReadText(part));
        var (frame, from, to) = Split(old);
        if (from < 0) return; // no cells: a chart sheet (only its name and place can change)
        bool drawings = isNew || (s.Dirty & (ChangeKind.Drawings | ChangeKind.Structure)) != 0, notes = isNew || (s.Dirty & (ChangeKind.Notes | ChangeKind.Structure)) != 0, tables = isNew || (s.Dirty & (ChangeKind.Tables | ChangeKind.Structure)) != 0;
        if (tables) parts.Pivots(s);
        var probe = new FrameWriter(s, frame, DiffId, isNew) { LinkId = _ => null };
        var writer = new FrameWriter(s, frame, DiffId, isNew)
        {
            Drawing = drawings ? parts.Drawings(s) : null, LegacyDrawing = notes ? parts.Notes(s) : null, TableIds = tables ? parts.Tables(s, probe) : [],
            LinkId = h => h.Target is null ? null : Package.AddRel(part, "hyperlink", h.Target, true),
            Slicers = isNew || (s.Dirty & ChangeKind.Slicers) != 0 ? SlicerPart(s, false) + SlicerPart(s, true) : null,
        };
        if (isNew || (s.Dirty & (ChangeKind.Hyperlinks | ChangeKind.Structure)) != 0)
            foreach (var r in Package.RelsOf(part).Where(r => r is { Kind: "hyperlink", External: true } && s.Hyperlinks.IndexOf(h => h.Target == r.Target) < 0).ToArray()) Package.RemoveRel(part, r.Id);
        var (head, tail) = writer.Write();
        var o = new Utf8Buffer(old.Length + old.Length / 64 + 64 * 1024);
        o.Raw(head);
        var dynamic = s.HadArrays ? DynamicMetadata() : 0;
        var rows = new RowsWriter(s, old, from, to, writer.ElementPrefix, i => StringIndex(i, strings), dynamic);
        rows.Write(o);
        _calculateOnLoad |= rows.LosesErrors;
        o.Raw(tail);
        Package.SetPart(part, o.Written, isNew ? Main + "worksheet+xml" : null);
        Rebase(s, frame: head + tail);
    }

    /// <summary>The XML around the cells (with an empty sheetData), and where the rows are; from = -1 when there is no sheetData.</summary>
    private static (string Frame, int From, int To) Split(byte[] xml)
    {
        var s = xml.AsSpan();
        var bom = s.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF]) ? 3 : 0;
        for (var at = 0; ;)
        {
            var next = s[at..].IndexOf("sheetData"u8);
            if (next < 0) return (Encoding.UTF8.GetString(s[bom..]), -1, -1);
            at += next;
            var lt = s[..at].LastIndexOf((byte)'<');
            var name = s[(lt + 1)..at];
            if (at - lt > 32 || name.IndexOfAny((byte)' ', (byte)'>', (byte)'/') >= 0 || s[at + 9] is not ((byte)'>' or (byte)'/' or (byte)' '))
            {
                at += 9;
                continue;
            }
            var close = at + s[at..].IndexOf((byte)'>');
            var p = Encoding.UTF8.GetString(name);
            var head = Encoding.UTF8.GetString(s[bom..lt]) + $"<{p}sheetData/>";
            if (s[close - 1] == '/') return (head + Encoding.UTF8.GetString(s[(close + 1)..]), close + 1, close + 1);
            var end = s.LastIndexOf(Encoding.UTF8.GetBytes($"</{p}sheetData>"));
            return (head + Encoding.UTF8.GetString(s[(end + p.Length + 12)..]), close + 1, end);
        }
    }

    /// <summary>What was just written is the new state of the file: rows and items get their places in it.</summary>
    private static void Rebase(Worksheet s, string frame)
    {
        s.Generation++;
        foreach (var chunk in s.Store.Chunks)
            for (var i = 0; i < chunk.RowCount; i++)
            {
                ref var r = ref chunk.Rows[i];
                var written = !(r is { Count: 0, StyleId: 0, Height: 0, Outline: 0 } && (r.Flags & ~(RowFlags.Dirty | RowFlags.Exists)) == 0 && (r.Source == 0 || r.Has(RowFlags.Dirty)));
                r.Source = written ? chunk.Start + i + 1 : 0;
                r.Flags &= ~RowFlags.Dirty;
            }
        s.IsDirty = s.IsNew = false;
        s.Dirty = ChangeKind.None;
        // items written anew know their XML from now on
        var root = XmlParser.Parse(frame);
        Match(s.Rules.Span, root.ChildrenNamed("x:conditionalFormatting").SelectMany(c => c.ChildrenNamed("x:cfRule")), r => !r.Extended);
        Match(s.Validations.Span, root.Child("x:dataValidations")?.Children ?? [], v => !v.Extended);
        if (s.Filter is { SourceXml: null } f && root.Child("x:autoFilter") is { } e) f.SetSource(frame[e.Start..e.End]);
        if (s.Protection is { SourceXml: null } p && root.Child("x:sheetProtection") is { } x) p.SetSource(frame[x.Start..x.End]);

        void Match<T>(ReadOnlySpan<T> items, IEnumerable<XElem> elements, Func<T, bool> belongs) where T : SheetItem
        {
            // rules are grouped by range when written: only a sheet where nothing changed places can be matched by order
            var list = elements.ToArray();
            var own = new List<T>();
            foreach (var i in items)
                if (belongs(i)) own.Add(i);
            if (typeof(T) == typeof(ConditionalFormat)) own = [.. own.GroupBy(r => (((ConditionalFormat)(object)r).Ranges, ((ConditionalFormat)(object)r).Pivot)).SelectMany(g => g)];
            if (own.Count != list.Length) return;
            for (var i = 0; i < own.Count; i++)
                if (own[i].SourceXml is null) own[i].SetSource(frame[list[i].Start..list[i].End]);
        }
    }

    private int StringIndex(int i, List<int> added)
    {
        if (i >= 0) return i;
        if (_savedStrings.TryGetValue(i, out var known)) return known;
        var next = Strings.SharedCount + _savedStrings.Count;
        _savedStrings[i] = next;
        added.Add(i);
        return next;
    }

    // ───────────── shared strings, styles ─────────────

    private void WriteStrings(List<int> added)
    {
        var part = Package.PartByKind(MainPart, "sharedStrings");
        var old = part is null ? $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<sst xmlns=\"{Namespaces.X}\"></sst>" : Package.ReadText(part);
        var root = old.IndexOf("sst", StringComparison.Ordinal);
        var lt = old.LastIndexOf('<', root);
        var p = old[(lt + 1)..root];
        var close = old.IndexOf('>', root);
        var empty = old[close - 1] == '/';
        var tag = StartTag.Parse(old[lt..(close + 1)]).Set("count", (string?)null).Set("uniqueCount", Strings.SharedCount + _savedStrings.Count);
        var end = empty ? -1 : old.LastIndexOf($"</{p}sst>", StringComparison.Ordinal);
        // an extension list stands behind the texts
        var ext = empty ? -1 : old.LastIndexOf($"<{p}extLst", StringComparison.Ordinal);
        var at = ext >= 0 && ext > old.LastIndexOf($"</{p}si>", StringComparison.Ordinal) ? ext : end;
        var sb = new StringBuilder(old.Length + added.Count * 40).Append(old, 0, lt).Append(tag.Write(false));
        if (!empty) sb.Append(old, close + 1, at - close - 1);
        foreach (var i in added)
            sb.Append('<').Append(p).Append("si>").Append(Strings.Rich(i) is { } rich ? StyleXml.Rich(p, rich) : StyleXml.T(p, Strings[i])).Append("</").Append(p).Append("si>");
        if (empty) sb.Append(tag.End);
        else sb.Append(old, at, old.Length - at);
        part ??= "xl/sharedStrings.xml";
        Package.SetText(part, sb.ToString(), Main + "sharedStrings+xml");
        Package.AddRel(MainPart, "sharedStrings", part);
    }

    private void WriteStyles()
    {
        if (Styles.Count == Styles.FileCount && Styles.Diffs.Count == Styles.FileDiffs && !Styles.NamesChanged) return;
        var part = Package.PartByKind(MainPart, "styles");
        var w = new StylesWriter(part is null ? NewWorkbook.Styles : Package.ReadText(part));
        if (Styles.NamesChanged) w.Names(Styles);
        for (var i = Styles.FileCount; i < Styles.Count; i++) w.Cell(Styles[i]);
        for (var i = Styles.FileDiffs; i < Styles.Diffs.Count; i++) w.Diff(Styles.Diffs[i]);
        part ??= "xl/styles.xml";
        Package.SetText(part, w.Write(), Main + "styles+xml");
        Package.AddRel(MainPart, "styles", part);
        Styles.FileCount = Styles.Count;
        Styles.NamesChanged = false;
        Styles.Named = Styles.Named.Map(n => n.FileName == n.Name ? n : n with { FileName = n.Name });
        Styles.FileDiffs = Styles.Diffs.Count;
    }

    private const string MetadataPart = "xl/metadata.xml";

    /// <summary>Value of "cm" that marks a dynamic array; 0 when the workbook's metadata has no place for it.</summary>
    private int DynamicMetadata()
    {
        if (Package.PartByKind(MainPart, "sheetMetadata") is not { } part)
        {
            Package.SetText(MetadataPart, NewWorkbook.Metadata, Main + "sheetMetadata+xml");
            Package.AddRel(MainPart, "sheetMetadata", MetadataPart);
            return 1;
        }
        if (Package.ReadXml(part) is not { } root) return 0;
        var types = root.Child("x:metadataTypes")?.Children ?? [];
        var type = -1;
        for (var i = 0; i < types.Count; i++)
            if (types[i]["name"] == "XLDAPR") type = i + 1;
        var cells = root.Child("x:cellMetadata")?.Children ?? [];
        for (var i = 0; i < cells.Count; i++)
            if (cells[i].Child("x:rc")?.Int("t") == type) return i + 1;
        return 0;
    }

    // ───────────── workbook.xml ─────────────

    /// <summary>The tab in front stands in the workbook and, as a flag, in the sheet: both have to say the same.</summary>
    private void ActiveTab(out bool changed)
    {
        changed = false;
        var root = Package.ReadXml(MainPart)!;
        var id = Active.FileId;
        var sheets = root.Child("x:sheets")?.Children ?? [];
        var old = root.Child("x:bookViews")?.Child("x:workbookView")?.Int("activeTab") ?? 0;
        if ((uint)old < (uint)sheets.Count && sheets[old].Int("sheetId") == id && sheets.Count == _sheets.Count) return;
        changed = true;
        foreach (var s in _sheets)
        {
            if (s.Part is null || s.Kind != SheetKind.Worksheet) continue;
            var xml = Package.ReadBytes(s.Part);
            var at = xml.AsSpan().IndexOf("sheetView "u8);
            var limit = xml.AsSpan().IndexOf("sheetData"u8);
            if (at < 0 || (limit >= 0 && at > limit)) continue;
            var lt = xml.AsSpan(0, at).LastIndexOf((byte)'<');
            var close = at + xml.AsSpan(at).IndexOf((byte)'>');
            var text = Encoding.UTF8.GetString(xml, lt, close + 1 - lt);
            var now = StartTag.Parse(text);
            if (now.Has("tabSelected") == (s == Active)) continue;
            var next = Encoding.UTF8.GetBytes(now.Flag("tabSelected", s == Active).Write(text.EndsWith("/>", StringComparison.Ordinal)));
            Package.SetPart(s.Part, [.. xml.AsSpan(0, lt), .. next, .. xml.AsSpan(close + 1)]);
        }
    }

    private void WriteWorkbook()
    {
        var xml = Package.ReadText(MainPart);
        var root = XmlParser.Parse(xml);
        var p = StylesWriter.Prefix(xml, root);
        var rel = FrameWriter.PrefixOf(xml, root, Namespaces.R) ?? "r";
        var old = (root.Child("x:sheets")?.Children ?? []).Where(e => e["sheetId"] is not null).GroupBy(e => e.Int("sheetId")!.Value).ToDictionary(g => g.Key, g => g.First());
        var sheets = new StringBuilder($"<{p}sheets>");
        foreach (var s in _sheets)
        {
            var t = old.TryGetValue(s.FileId, out var e) ? StartTag.Parse(xml[e.Start..e.ContentStart]) : new StartTag(p + "sheet");
            t.Set("name", s.Name).Set("sheetId", s.FileId).Set("state", s.Visibility switch { SheetVisibility.Hidden => "hidden", SheetVisibility.VeryHidden => "veryHidden", _ => null });
            if (!t.Has(rel + ":id")) t.Set(rel + ":id", s.RelId);
            sheets.Append(t.Write(true));
        }
        sheets.Append($"</{p}sheets>");
        // sheets that are gone take their parts along
        foreach (var (id, e) in old)
            if (!_sheets.Exists(s => s.FileId == id) && Package.RelById(MainPart, e["r:id"]) is { } r)
            {
                Package.RemoveRel(MainPart, r.Id);
                Stash(r.Target);
            }
        var names = new StringBuilder();
        foreach (var n in ((IEnumerable<DefinedName>)Names).Where(n => n.Sheet is null || n.Sheet.Index >= 0).OrderBy(n => n.Name, StringComparer.OrdinalIgnoreCase))
        {
            var t = n.OriginXml is { } o ? StartTag.Parse(o) : new StartTag(p + "definedName");
            names.Append(t.Set("name", n.Name).Set("localSheetId", n.Sheet?.Index).Flag("hidden", n.Hidden).Set("comment", n.Comment).Write(false)).Append(XmlText.Content(n.Formula)).Append(t.End);
        }
        var definedNames = names.Length == 0 ? "" : $"<{p}definedNames>{names}</{p}definedNames>";
        var view = root.Child("x:bookViews")?.Child("x:workbookView");
        var viewTag = (view is null ? new StartTag(p + "workbookView") : StartTag.Parse(xml[view.Start..view.ContentStart])).Set("activeTab", Active.Index == 0 ? (int?)null : Active.Index);
        if (view?.Int("firstSheet") is { } first && first > Active.Index) viewTag.Set("firstSheet", (string?)null);

        var sb = new StringBuilder(xml[..root.ContentStart]);
        var wroteNames = false;
        var protection = Protection?.Write(p) ?? "";
        if (root.Child("x:calcPr") is null && (ManualCalculation || _calculateOnLoad)) definedNames += new StartTag(p + "calcPr").Set("calcId", "191029").Set("calcMode", ManualCalculation ? "manual" : null).Set("fullCalcOnLoad", _calculateOnLoad ? "1" : null).Write(true);
        foreach (var e in root.Children)
        {
            // names stand behind the sheets and what belongs to them
            if (!wroteNames && e.Name is not ("x:fileVersion" or "x:fileSharing" or "x:workbookPr" or "x:workbookProtection" or "x:bookViews" or "x:sheets" or "x:functionGroups" or "x:externalReferences" or "x:definedNames") && e.Prefix == "x")
            {
                sb.Append(definedNames);
                wroteNames = true;
            }
            if (e.Name is "x:bookViews" or "x:sheets")
            {
                sb.Append(protection);
                protection = "";
            }
            switch (e.Name)
            {
                case "x:workbookProtection": break;
                case "x:sheets":
                    if (view is null) sb.Append($"<{p}bookViews>{viewTag.Write(true)}</{p}bookViews>");
                    sb.Append(sheets);
                    break;
                case "x:definedNames": break;
                case "x:calcPr" when _calculateOnLoad || ManualCalculation != (e["calcMode"] == "manual"):
                    var calc = StartTag.Parse(xml[e.Start..e.ContentStart]);
                    if (ManualCalculation != (e["calcMode"] == "manual")) calc.Set("calcMode", ManualCalculation ? "manual" : null);
                    if (_calculateOnLoad) calc.Set("fullCalcOnLoad", "1");
                    FullCalculationOnLoad |= _calculateOnLoad;
                    sb.Append(calc.Write(e.ContentStart == e.End)).Append(xml, e.ContentStart, e.End - e.ContentStart);
                    break;
                case "x:bookViews":
                    sb.Append(xml, e.Start, view!.Start - e.Start).Append(viewTag.Write(view.ContentStart == view.End)).Append(xml, view.ContentStart, e.End - view.ContentStart);
                    break;
                default: sb.Append(xml, e.Start, e.End - e.Start); break;
            }
        }
        if (!wroteNames) sb.Append(definedNames);
        Package.SetText(MainPart, sb.Append(xml, root.ContentEnd, xml.Length - root.ContentEnd).ToString());
        // the list of sheet names in the document's properties would tell of sheets that are gone
        if (Package.PartByKind("", "extended-properties") is { } app && Package.Exists(app))
        {
            var text = Package.ReadText(app);
            var props = XmlParser.Parse(text);
            foreach (var e in props.Children.Reverse())
                if (e.Local is "HeadingPairs" or "TitlesOfParts") text = text.Remove(e.Start, e.End - e.Start);
            Package.SetText(app, text);
        }
    }
}
