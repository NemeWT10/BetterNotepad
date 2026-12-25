using System.Runtime.InteropServices;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace OfficeCorpus.RefTool;

/// <summary>Renders every page of a PDF to PNG and writes where each text line and word sits, in points from the page's top left.</summary>
internal static partial class PdfPages
{
    private const string Dll = "pdfium";

    [LibraryImport(Dll)] private static partial void FPDF_InitLibrary();
    [LibraryImport(Dll, StringMarshalling = StringMarshalling.Utf8)] private static partial nint FPDF_LoadMemDocument(nint data, int size, string? password);
    [LibraryImport(Dll)] private static partial void FPDF_CloseDocument(nint doc);
    [LibraryImport(Dll)] private static partial int FPDF_GetPageCount(nint doc);
    [LibraryImport(Dll)] private static partial nint FPDF_LoadPage(nint doc, int index);
    [LibraryImport(Dll)] private static partial void FPDF_ClosePage(nint page);
    [LibraryImport(Dll)] private static partial double FPDF_GetPageWidth(nint page);
    [LibraryImport(Dll)] private static partial double FPDF_GetPageHeight(nint page);
    [LibraryImport(Dll)] private static partial nint FPDFBitmap_Create(int width, int height, int alpha);
    [LibraryImport(Dll)] private static partial int FPDFBitmap_FillRect(nint bitmap, int left, int top, int width, int height, uint color);
    [LibraryImport(Dll)] private static partial void FPDF_RenderPageBitmap(nint bitmap, nint page, int x, int y, int w, int h, int rotate, int flags);
    [LibraryImport(Dll)] private static partial nint FPDFBitmap_GetBuffer(nint bitmap);
    [LibraryImport(Dll)] private static partial int FPDFBitmap_GetStride(nint bitmap);
    [LibraryImport(Dll)] private static partial void FPDFBitmap_Destroy(nint bitmap);
    [LibraryImport(Dll)] private static partial nint FPDFText_LoadPage(nint page);
    [LibraryImport(Dll)] private static partial void FPDFText_ClosePage(nint text);
    [LibraryImport(Dll)] private static partial int FPDFText_CountChars(nint text);
    [LibraryImport(Dll)] private static partial uint FPDFText_GetUnicode(nint text, int index);
    [LibraryImport(Dll)] private static partial int FPDFText_GetCharOrigin(nint text, int index, out double x, out double y);
    [LibraryImport(Dll)] private static partial double FPDFText_GetFontSize(nint text, int index);
    [LibraryImport(Dll)] private static partial int FPDFText_GetMatrix(nint text, int index, out Matrix6 matrix);
    [LibraryImport(Dll)] private static partial int FPDFText_GetLooseCharBox(nint text, int index, out RectF rect);
    [LibraryImport(Dll)] private static partial int FPDF_PageToDevice(nint page, int startX, int startY, int sizeX, int sizeY, int rotate, double x, double y, out int deviceX, out int deviceY);

    [StructLayout(LayoutKind.Sequential)] private struct Matrix6 { public float A, B, C, D, E, F; }
    [StructLayout(LayoutKind.Sequential)] private struct RectF { public float Left, Top, Right, Bottom; }

    private sealed record Word(string T, double X, double W);
    private sealed record Line(string Text, double X, double Y, double Top, double Bottom, double Width, double FontSize, List<Word> Words);
    private sealed record PageInfo(int Page, double Width, double Height, List<Line> Lines);
    private readonly record struct Glyph(string Text, bool Space, double X, double Base, double Left, double Right, double Top, double Bottom, double Size);

    public static int Run(string pdfPath, string outDir, double scale, string? password, int maxImages)
    {
        Directory.CreateDirectory(outDir);
        foreach (var old in Directory.GetFiles(outDir, "page-*.png")) File.Delete(old);
        byte[] data = File.ReadAllBytes(pdfPath);
        var pin = GCHandle.Alloc(data, GCHandleType.Pinned);
        FPDF_InitLibrary();
        nint doc = FPDF_LoadMemDocument(pin.AddrOfPinnedObject(), data.Length, password);
        if (doc == 0) { Console.Error.WriteLine("Cannot open " + pdfPath); return 1; }
        var pages = new List<PageInfo>();
        int count = FPDF_GetPageCount(doc);
        for (int i = 0; i < count; i++)
        {
            nint page = FPDF_LoadPage(doc, i);
            double w = FPDF_GetPageWidth(page), h = FPDF_GetPageHeight(page);
            if (i < maxImages) Render(page, w, h, scale, Path.Combine(outDir, $"page-{i + 1}.png"));
            pages.Add(new PageInfo(i + 1, Round(w), Round(h), ReadLines(page, w, h)));
            FPDF_ClosePage(page);
        }
        FPDF_CloseDocument(doc);
        pin.Free();
        var json = new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
        // One line of JSON per text line keeps the file readable and diffable.
        var sb = new StringBuilder("{\"pages\":[\n");
        for (int p = 0; p < pages.Count; p++)
        {
            var pg = pages[p];
            sb.Append(FormattableString.Invariant($"{{\"page\":{pg.Page},\"width\":{pg.Width},\"height\":{pg.Height},\"lines\":[\n"));
            sb.AppendJoin(",\n", pg.Lines.Select(l => JsonSerializer.Serialize(l, json)));
            sb.Append(p + 1 < pages.Count ? "\n]},\n" : "\n]}\n");
        }
        sb.Append("]}\n");
        File.WriteAllText(Path.Combine(outDir, "lines.json"), sb.ToString(), new UTF8Encoding(false));
        Console.WriteLine($"{count} pages, {pages.Sum(p => p.Lines.Count)} lines");
        return 0;
    }

    private static void Render(nint page, double width, double height, double scale, string path)
    {
        int w = (int)Math.Round(width * scale), h = (int)Math.Round(height * scale);
        nint bitmap = FPDFBitmap_Create(w, h, 0);
        FPDFBitmap_FillRect(bitmap, 0, 0, w, h, 0xFFFFFFFF);
        FPDF_RenderPageBitmap(bitmap, page, 0, 0, w, h, 0, 0x01 /* annotations */);
        int stride = FPDFBitmap_GetStride(bitmap);
        var source = BitmapSource.Create(w, h, 96, 96, PixelFormats.Bgr32, null, FPDFBitmap_GetBuffer(bitmap), stride * h, stride);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(source));
        using (var file = File.Create(path)) encoder.Save(file);
        FPDFBitmap_Destroy(bitmap);
    }

    private static List<Line> ReadLines(nint page, double width, double height)
    {
        const int Fine = 100;   // PageToDevice works in integers: 1/100 pt
        int sx = (int)Math.Round(width * Fine), sy = (int)Math.Round(height * Fine);
        (double X, double Y) ToPage(double x, double y)
        {
            FPDF_PageToDevice(page, 0, 0, sx, sy, 0, x, y, out int dx, out int dy);
            return (dx / (double)Fine, dy / (double)Fine);
        }

        nint text = FPDFText_LoadPage(page);
        int n = FPDFText_CountChars(text);
        var lines = new List<Line>();
        var current = new List<Glyph>();
        for (int i = 0; i < n; i++)
        {
            uint code = FPDFText_GetUnicode(text, i);
            if (code is '\r' or '\n' or 0) continue;
            string s = code == 2 ? "-" : code <= 0x10FFFF && code is < 0xD800 or > 0xDFFF ? char.ConvertFromUtf32((int)code) : ((char)code).ToString();
            bool space = code is ' ' or '\t' or 0xA0;
            FPDFText_GetCharOrigin(text, i, out double ox, out double oy);
            FPDFText_GetLooseCharBox(text, i, out var box);
            double size = FPDFText_GetFontSize(text, i);
            if (FPDFText_GetMatrix(text, i, out var m) != 0) size *= Math.Sqrt((double)m.C * m.C + (double)m.D * m.D);
            var origin = ToPage(ox, oy);
            var a = ToPage(box.Left, box.Top);
            var b = ToPage(box.Right, box.Bottom);
            var g = new Glyph(s, space, origin.X, origin.Y, Math.Min(a.X, b.X), Math.Max(a.X, b.X), Math.Min(a.Y, b.Y), Math.Max(a.Y, b.Y), size);
            if (current.Count > 0 && !space && !Continues(current, g)) Flush(current, lines);
            if (current.Count == 0 && space) continue;
            current.Add(g);
        }
        Flush(current, lines);
        FPDFText_ClosePage(text);
        return lines;
    }

    // Same baseline (or a superscript / subscript of it), not jumping back, no column-wide gap.
    private static bool Continues(List<Glyph> line, Glyph g)
    {
        int last = line.Count - 1;
        while (last > 0 && line[last].Space) last--;
        var p = line[last];
        double size = Math.Max(p.Size, g.Size);
        double main = line.Where(c => !c.Space).MaxBy(c => c.Size).Base;
        bool sameBase = Math.Abs(g.Base - p.Base) <= 0.12 * size || Math.Abs(g.Base - main) <= 0.12 * size;
        bool shifted = Math.Abs(g.Size - p.Size) > 0.1 * size && Math.Abs(g.Base - p.Base) <= 0.55 * size;
        if (!sameBase && !shifted) return false;
        double gap = g.Left - p.Right;
        return gap <= Math.Max(2.2 * size, 18) && gap >= -0.8 * size;
    }

    private static void Flush(List<Glyph> glyphs, List<Line> lines)
    {
        while (glyphs.Count > 0 && glyphs[^1].Space) glyphs.RemoveAt(glyphs.Count - 1);
        if (glyphs.Count == 0) return;
        var ink = glyphs.Where(g => !g.Space).ToList();
        var main = ink.GroupBy(g => (Math.Round(g.Size, 2), Math.Round(g.Base, 1))).OrderByDescending(x => x.Key.Item1).ThenByDescending(x => x.Count()).First().First();
        double x = ink[0].X;
        lines.Add(new Line(string.Concat(glyphs.Select(g => g.Text)), Round(x), Round(main.Base), Round(ink.Min(g => g.Top)), Round(ink.Max(g => g.Bottom)),
            Round(ink.Max(g => g.Right) - x), Round(main.Size), Words(glyphs)));
        glyphs.Clear();
    }

    // Words are split at spaces and at gaps (tab stops written without a space character).
    private static List<Word> Words(List<Glyph> glyphs)
    {
        var words = new List<Word>();
        var run = new List<Glyph>();
        void Close()
        {
            if (run.Count == 0) return;
            words.Add(new Word(string.Concat(run.Select(g => g.Text)), Round(run[0].X), Round(run.Max(g => g.Right) - run[0].X)));
            run.Clear();
        }
        foreach (var g in glyphs)
        {
            if (g.Space) { Close(); continue; }
            if (run.Count > 0 && g.Left - run[^1].Right > 0.25 * g.Size) Close();
            run.Add(g);
        }
        Close();
        return words;
    }

    private static double Round(double v) => Math.Round(v, 2);
}
