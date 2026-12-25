using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;

namespace BetterNotepad.Sheet;

/// <summary>Opening: the structure at once, the cells of a sheet when it is asked for.</summary>
public sealed partial class Workbook
{
    private readonly CancellationTokenSource _cancel = new();
    private readonly Lock _loadLock = new();

    /// <summary>
    /// Reads the structure (sheets, styles, names) — quick for any size. Shared strings are read in the background. The workbook owns
    /// the package from now on.
    /// </summary>
    public static Workbook Open(OfficePackage package, SheetCulture culture)
    {
        var w = new Workbook(package, culture) { MainPart = package.MainPart };
        var xml = package.ReadText(w.MainPart);
        var root = XmlParser.Parse(xml);
        if (root.Name != "x:workbook") throw new InvalidDataException("This is not an Excel workbook.");
        if (package.PartByKind(w.MainPart, "sharedStrings") is { } sst) w.Strings.Load(() => SharedStringsReader.Read(package.ReadBytes(sst)));
        w.Date1904 = root.Child("x:workbookPr")?.Bool("date1904") ?? false;
        if (root.Child("x:calcPr") is { } calc)
        {
            w.SeekLimits = new Formulas.Iteration(calc.Int("iterateCount") ?? 100, calc.Double("iterateDelta") ?? 0.001);
            if (calc.Bool("iterate") == true) w.IterationSetting = w.SeekLimits;
        }
        w.FullCalculationOnLoad = root.Child("x:calcPr")?.Bool("fullCalcOnLoad") ?? false;
        w.PrecisionAsShown = root.Child("x:calcPr")?.Bool("fullPrecision") == false;
        w.CalculateOnSave = root.Child("x:calcPr")?.Bool("calcOnSave") ?? true;
        w.ManualCalculation = root.Child("x:calcPr")?["calcMode"] == "manual";
        w.TablesByHand = root.Child("x:calcPr")?["calcMode"] == "autoNoTable";
        w.Linked = new LinkedBooks(w, (root.Child("x:externalReferences")?.ChildrenNamed("x:externalReference") ?? []).Select(e => package.RelById(w.MainPart, e["r:id"])?.Target).ToList());
        w.Protection = WorkbookProtection.Read(root.Child("x:workbookProtection"), xml);
        w.ReadStyles();
        foreach (var s in root.Child("x:sheets")?.ChildrenNamed("x:sheet") ?? [])
        {
            var rel = package.RelById(w.MainPart, s["r:id"]);
            var part = rel is not null && package.Exists(rel.Target) ? rel.Target : null;
            var sheet = new Worksheet(w, s["name"] ?? "Sheet", part)
            {
                Kind = rel?.Kind switch { "worksheet" or null => SheetKind.Worksheet, "chartsheet" => SheetKind.Chart, _ => SheetKind.Other }, FileId = s.Int("sheetId") ?? 0, RelId = s["r:id"],
                Visibility = s["state"] switch { "hidden" => SheetVisibility.Hidden, "veryHidden" => SheetVisibility.VeryHidden, _ => SheetVisibility.Visible },
            };
            sheet.Tables = PartsReader.Tables(sheet); // names other sheets may use
            w._sheets.Add(sheet);
        }
        w._lastSheetId = w._sheets.Select(s => s.FileId).DefaultIfEmpty(0).Max();
        if (w._sheets.Count == 0) throw new InvalidDataException("The workbook has no sheets.");
        var active = root.Child("x:bookViews")?.Child("x:workbookView")?.Int("activeTab") ?? 0;
        w.Active = (uint)active < (uint)w._sheets.Count && w._sheets[active].Visibility == SheetVisibility.Visible ? w._sheets[active] : w._sheets.Find(s => s.Visibility == SheetVisibility.Visible) ?? w._sheets[0];
        w.Names = Seq<DefinedName>.Of((root.Child("x:definedNames")?.ChildrenNamed("x:definedName") ?? []).Select(n =>
        {
            var name = new DefinedName(n["name"] ?? "", n.Text, n.Int("localSheetId") is { } i && (uint)i < (uint)w._sheets.Count ? w._sheets[i] : null) { Hidden = n.Bool("hidden") ?? false, Comment = n["comment"] };
            name.SetSource(xml[n.Start..n.End]);
            return name;
        }));
        return w;
    }

    private void ReadStyles()
    {
        var part = Package.PartByKind(MainPart, "styles");
        var styles = StylesReader.Read(part is null ? null : Package.ReadXml(part));
        Palette = new Palette(Theme.Load(Package, MainPart), styles.Palette);
        Styles.Named = Seq<NamedStyle>.Of(styles.Named);
        Styles.Diffs = Seq<DiffStyle>.Of(styles.Diffs);
        Styles.FileDiffs = styles.Diffs.Count;
        Styles.TableStyles = Seq<TableStyle>.Of(styles.TableStyles);
        if (styles.DefaultTableStyle is { Length: > 0 } d) Styles.DefaultTableStyle = d;
        Styles.SetFileStyles(styles.Cells);
    }

    /// <summary>
    /// Reads a sheet in the background. <paramref name="progress"/> is called there after every few hundred rows: rows above
    /// <see cref="LoadProgress.RowsReady"/> can be read and shown at once, the sheet cannot be edited before the end. A second call
    /// for the same sheet gives the task of the first one.
    /// </summary>
    public Task LoadAsync(Worksheet sheet, Action<LoadProgress>? progress = null, CancellationToken cancel = default)
    {
        lock (_loadLock)
        {
            if (sheet.State == LoadState.Ready) return Task.CompletedTask;
            if (sheet.Loading is { IsCompleted: false } running) return running;
            sheet.State = LoadState.Loading;
            return sheet.Loading = Task.Run(() =>
            {
                using var both = CancellationTokenSource.CreateLinkedTokenSource(cancel, _cancel.Token);
                Load(sheet, progress, both.Token);
            }, CancellationToken.None);
        }
    }

    /// <summary>Reads all sheets not loaded yet, one after the other.</summary>
    public async Task LoadAllAsync(CancellationToken cancel = default)
    {
        foreach (var s in _sheets.ToArray()) await LoadAsync(s, null, cancel).ConfigureAwait(false);
    }

    internal void LoadNow(Worksheet sheet) => LoadAsync(sheet).GetAwaiter().GetResult();

    private void Load(Worksheet sheet, Action<LoadProgress>? progress, CancellationToken cancel)
    {
        try
        {
            if (sheet.Part is { } part)
            {
                ReadSheet(sheet, part, progress, cancel);
                sheet.Drawings = PartsReader.Drawings(sheet);
                sheet.Pivots = PartsReader.Pivots(sheet);
                if (Package.RelsOf(part).Any(r => r.Kind is "slicer" or "timeline")) ReadSlicers(sheet);
                PartsReader.Notes(sheet);
            }
            Strings.Wait();
            sheet.ResetGeometry();
            sheet.State = LoadState.Ready;
        }
        catch
        {
            sheet.Store.DeleteRows(0, CellRef.MaxRows); // nothing half-read stays
            sheet.State = cancel.IsCancellationRequested ? LoadState.NotLoaded : LoadState.Failed;
            throw;
        }
        progress?.Invoke(new LoadProgress(sheet, CellRef.MaxRows, true));
        RaiseChanged([new SheetChange(sheet, ChangeKind.Loaded, new CellRange(0, 0, CellRef.MaxRows - 1, CellRef.MaxColumns - 1))], "Load", false);
    }

    private void ReadSheet(Worksheet sheet, string part, Action<LoadProgress>? progress, CancellationToken cancel)
    {
        var size = Package.SizeOf(part);
        Stream stream = Package.OpenRead(part);
        var ahead = size > 2 << 20 && Environment.ProcessorCount > 1 ? new BlockStream(stream) : null;
        try
        {
            var first = true;
            var utf16 = false;
            var reader = new SheetDataReader(sheet, into =>
            {
                var n = ahead?.Read(into.Span) ?? stream.Read(into.Span);
                if (first && n >= 2 && into.Span[0] is 0xFF or 0xFE && into.Span[1] is 0xFE or 0xFF) utf16 = true;
                first = false;
                return utf16 ? throw new NotSupportedException() : n;
            }, cancel)
            {
                HeadReady = head => FrameReader.ReadHead(sheet, XmlParser.Parse(head)),
                RowsReady = progress is null ? null : rows => progress(new LoadProgress(sheet, rows, false)),
            };
            string frame;
            try
            {
                frame = reader.Run();
            }
            catch (NotSupportedException) when (utf16)
            {
                // some programs write UTF-16: as rare as it is, a detour over the whole text is good enough
                var text = new MemoryStream(Encoding.UTF8.GetBytes(Package.ReadText(part)));
                frame = new SheetDataReader(sheet, into => text.Read(into.Span), cancel) { HeadReady = head => FrameReader.ReadHead(sheet, XmlParser.Parse(head)) }.Run();
            }
            FrameReader.ReadTail(sheet, XmlParser.Parse(frame), frame);
        }
        finally
        {
            ahead?.Dispose();
            stream.Dispose();
        }
    }
}
