using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Drawing;

/// <summary>Finds the drawings of a document or workbook and draws them to PNG files, to be looked at next to Office's own pages.</summary>
internal static class Samples
{
    public sealed record Found(XElem Element, Size Size, string Part, string Name);

    /// <summary>The folder with the sample documents, null when this computer has none.</summary>
    public static string? Corpus { get; } = Environment.GetEnvironmentVariable("BN_CORPUS") is { Length: > 0 } c && Directory.Exists(c) ? c
        : Above(AppContext.BaseDirectory).Select(static d => Path.Combine(d, "artifacts", "office-corpus")).FirstOrDefault(Directory.Exists);

    private static IEnumerable<string> Above(string folder)
    {
        for (var d = new DirectoryInfo(folder); d is not null; d = d.Parent) yield return d.FullName;
    }

    public static string OutputDir
    {
        get
        {
            var dir = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "output", "png");
            Directory.CreateDirectory(dir);
            return Path.GetFullPath(dir);
        }
    }

    public static IEnumerable<Found> Find(OfficePackage package)
    {
        if (package.MainPart.StartsWith("word/", StringComparison.Ordinal))
        {
            foreach (var part in package.PartNames.Where(p => p == package.MainPart || p.StartsWith("word/header", StringComparison.Ordinal) || p.StartsWith("word/footer", StringComparison.Ordinal)).Where(p => p.EndsWith(".xml", StringComparison.Ordinal)).Order(StringComparer.Ordinal))
                foreach (var f in InDocument(package.ReadXml(part)!, part)) yield return f;
        }
        else
            foreach (var sheet in package.PartNames.Where(p => p.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal) || p.StartsWith("xl/chartsheets/", StringComparison.Ordinal)).Where(p => p.EndsWith(".xml", StringComparison.Ordinal)).Order(StringComparer.Ordinal))
                if (package.PartByKind(sheet, "drawing") is { } part)
                    foreach (var f in InSheet(package.ReadXml(sheet)!, package.ReadXml(part)!, part)) yield return f;
    }

    private static IEnumerable<Found> InDocument(XElem root, string part)
    {
        var n = 0;
        foreach (var e in Outermost(root))
        {
            var inner = e.Name == "mc:AlternateContent" ? e.ChildrenNamed("mc:Choice").FirstOrDefault()?.Child("w:drawing") ?? e : e;
            Size size = new(100, 50);
            if ((inner.Child("wp:inline") ?? inner.Child("wp:anchor"))?.Child("wp:extent") is { } x) size = new Size(Units.EmuToPt(x.Double("cx") ?? 0), Units.EmuToPt(x.Double("cy") ?? 0));
            else if (inner.Descendants().FirstOrDefault(d => d.Name is "v:shape" or "v:group" or "v:rect" or "v:oval" or "v:roundrect" or "v:line") is { } v)
            {
                var style = Vml(v["style"]);
                size = new Size(style.GetValueOrDefault("width", 100), style.GetValueOrDefault("height", 50));
            }
            yield return new Found(e, size, part, $"{Path.GetFileNameWithoutExtension(part)}-{++n}");
        }

        static IEnumerable<XElem> Outermost(XElem e)
        {
            foreach (var c in e.Children)
                if (c.Name is "w:drawing" or "w:pict" or "w:object" || c.Name == "mc:AlternateContent" && c.Descendants().Any(d => d.Name is "w:drawing" or "w:pict")) yield return c;
                else
                    foreach (var d in Outermost(c)) yield return d;
        }

        static Dictionary<string, double> Vml(string? style) => (style ?? "").Split(';').Select(p => p.Split(':')).Where(p => p.Length == 2 && p[1].EndsWith("pt", StringComparison.Ordinal) && double.TryParse(p[1][..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out _))
            .GroupBy(p => p[0].Trim()).ToDictionary(g => g.Key, g => double.Parse(g.First()[1][..^2], CultureInfo.InvariantCulture));
    }

    private static IEnumerable<Found> InSheet(XElem sheet, XElem drawing, string part)
    {
        var n = 0;
        foreach (var a in drawing.Children.Where(c => c.Local.EndsWith("Anchor", StringComparison.Ordinal)))
        {
            var item = a.Children.FirstOrDefault(c => c.Name is "xdr:pic" or "xdr:sp" or "xdr:cxnSp" or "xdr:graphicFrame" or "xdr:grpSp" or "mc:AlternateContent");
            if (item is null) continue;
            Size size;
            if (a.Child("xdr:ext") is { } x) size = new Size(Units.EmuToPt(x.Double("cx") ?? 0), Units.EmuToPt(x.Double("cy") ?? 0));
            else
            {
                double X(XElem p) => Sum(int.Parse(p.Child("xdr:col")!.Text, CultureInfo.InvariantCulture), ColumnWidth) + Units.EmuToPt(double.Parse(p.Child("xdr:colOff")!.Text, CultureInfo.InvariantCulture));
                double Y(XElem p) => Sum(int.Parse(p.Child("xdr:row")!.Text, CultureInfo.InvariantCulture), RowHeight) + Units.EmuToPt(double.Parse(p.Child("xdr:rowOff")!.Text, CultureInfo.InvariantCulture));
                XElem from = a.Child("xdr:from")!, to = a.Child("xdr:to")!;
                size = new Size(Math.Max(X(to) - X(from), 1), Math.Max(Y(to) - Y(from), 1));
            }
            yield return new Found(item, size, part, $"{Path.GetFileNameWithoutExtension(part)}-{++n}");
        }

        static double Sum(int count, Func<int, double> of) => Enumerable.Range(0, count).Sum(of);

        double ColumnWidth(int c)
        {
            var col = sheet.Child("x:cols")?.ChildrenNamed("x:col").FirstOrDefault(k => k.Int("min") <= c + 1 && k.Int("max") >= c + 1);
            if (col?.Bool("hidden") == true) return 0;
            var w = col?.Double("width") ?? sheet.Child("x:sheetFormatPr")?.Double("defaultColWidth");
            return w is { } chars ? Math.Floor((256 * chars + Math.Floor(128.0 / 7)) / 256 * 7) * 0.75 : 48;
        }

        double RowHeight(int r)
        {
            var row = sheet.Child("x:sheetData")?.ChildrenNamed("x:row").FirstOrDefault(k => k.Int("r") == r + 1);
            return row?.Bool("hidden") == true ? 0 : row?.Double("ht") ?? sheet.Child("x:sheetFormatPr")?.Double("defaultRowHeight") ?? 15;
        }
    }

    /// <summary>Pixels per point; BN_SCALE=2.6666667 gives the 192 dpi of the reference pages.</summary>
    private static readonly double Scale = double.TryParse(Environment.GetEnvironmentVariable("BN_SCALE"), NumberStyles.Float, CultureInfo.InvariantCulture, out var k) ? k : 2;

    public static void Save(IPiece piece, string file, double margin = 12) => Save(piece, file, Scale, margin);

    private static void Save(IPiece piece, string file, double pixelsPerPoint, double margin)
    {
        var visual = new DrawingVisual();
        double w = (piece.Width + 2 * margin) * pixelsPerPoint, h = (piece.Height + 2 * margin) * pixelsPerPoint;
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, w, h));
            dc.PushTransform(new MatrixTransform(pixelsPerPoint, 0, 0, pixelsPerPoint, margin * pixelsPerPoint, margin * pixelsPerPoint));
            piece.Draw(dc);
            dc.Pop();
        }
        Save(visual, file, (int)Math.Ceiling(w), (int)Math.Ceiling(h));
    }

    public static void Save(Visual visual, string file, int width, int height)
    {
        var bmp = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        bmp.Render(visual);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(bmp));
        using var f = File.Create(file);
        png.Save(f);
    }

    /// <summary>Stands in for Word's text layout: paragraphs of a text box turned into DrawingML text.</summary>
    private sealed class PlainWordText(Theme theme) : ITextLayout
    {
        public IPiece Layout(XElem content, double width, Rgba? defaultColor)
        {
            if (content.Name != "w:txbxContent") return new DrawingTextLayout(theme).Layout(content, width, defaultColor);
            var sb = new System.Text.StringBuilder($"<a:txBody xmlns:a=\"{Namespaces.A}\">");
            foreach (var p in content.ChildrenNamed("w:p"))
            {
                sb.Append($"<a:p><a:pPr algn=\"{(p.Child("w:pPr")?.Val("w:jc") is "center" ? "ctr" : "l")}\"/>");
                foreach (var r in p.ChildrenNamed("w:r"))
                {
                    var pr = r.Child("w:rPr");
                    var color = Rgba.Parse(pr?.Val("w:color"));
                    sb.Append($"<a:r><a:rPr sz=\"{(pr?.IntVal("w:sz") ?? 22) * 50}\" b=\"{(pr?.OnOff("w:b") == true ? 1 : 0)}\">{(color is { } c ? $"<a:solidFill><a:srgbClr val=\"{c.Hex}\"/></a:solidFill>" : "")}</a:rPr><a:t>{XmlText.Content(string.Concat(r.ChildrenNamed("w:t").Select(t => t.Text)))}</a:t></a:r>");
                }
                sb.Append("</a:p>");
            }
            return new DrawingTextLayout(theme) { DefaultSize = 11 }.Layout(XmlParser.Parse(sb.Append("</a:txBody>").ToString()), width, defaultColor);
        }
    }

    /// <summary>All drawings of a file as "name-part-n.png" in the output folder.</summary>
    public static List<string> RenderAll(string file)
    {
        using var package = OfficePackage.Open(file);
        var theme = Theme.Load(package, package.MainPart);
        var factory = new DrawingFactory { DecodeInPlace = true };
        var files = new List<string>();
        foreach (var f in Find(package))
        {
            var scope = new DrawingScope(package, f.Part, theme) { Text = new PlainWordText(theme) };
            // BN_SIZE=403x215.7 (points): the size a chart was printed at, to compare it with a page
            var size = Environment.GetEnvironmentVariable("BN_SIZE") is { Length: > 0 } asked && asked.Split('x') is [var sw, var sh] ? new Size(double.Parse(sw, CultureInfo.InvariantCulture), double.Parse(sh, CultureInfo.InvariantCulture)) : f.Size;
            var piece = factory.Create(f.Element, size, scope);
            var png = Path.Combine(OutputDir, $"{Path.GetFileNameWithoutExtension(file)}-{f.Name}.png");
            Save(piece, png, f.Element.Descendants().Any(d => d.Name == "v:textpath") ? 200 : 12);
            files.Add(png);
            // the older form of the same drawing
            if (f.Element.Child("mc:Fallback")?.Child("w:pict") is not { } old) continue;
            png = Path.Combine(OutputDir, $"{Path.GetFileNameWithoutExtension(file)}-{f.Name}-old.png");
            Save(factory.Create(old, size, scope), png);
            files.Add(png);
        }
        return files;
    }
}

public class SampleTests
{
    /// <summary>Draws the drawings of the sample files whose names contain BN_DRAW (all without it); needs the sample folder.</summary>
    [Fact]
    public void Samples_draw_without_errors()
    {
        if (Samples.Corpus is not { } corpus) return;
        var only = Environment.GetEnvironmentVariable("BN_DRAW") ?? "";
        foreach (var dir in new[] { "docx", "xlsx" }.Select(d => Path.Combine(corpus, d)).Where(Directory.Exists))
            foreach (var file in Directory.EnumerateFiles(dir, dir.EndsWith("docx", StringComparison.Ordinal) ? "*.docx" : "*.xlsx").Where(f => Path.GetFileName(f).Contains(only, StringComparison.OrdinalIgnoreCase)))
                foreach (var png in Samples.RenderAll(file)) Assert.True(new FileInfo(png).Length > 0);
    }
}
