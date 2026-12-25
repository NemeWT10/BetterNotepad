using System.IO;
using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// Pages of WPF drawings → PDF 1.7 with real text (embedded font subsets, searchable and copyable), vector shapes and each
/// picture stored once. Pages are written as they are drawn, so memory does not grow with the document; the same pages give the
/// same bytes.
/// </summary>
public static class PdfWriter
{
    /// <summary>Writes a file; an existing one is replaced only when the new one is complete.</summary>
    public static void Write(IReadOnlyList<PrintPage> pages, string path, PdfExportOptions? options = null, IProgress<int>? progress = null, CancellationToken ct = default)
    {
        var full = Path.GetFullPath(path);
        var temp = full + "." + Path.GetRandomFileName() + ".tmp";
        try
        {
            using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1 << 16))
            {
                Write(pages, stream, options, progress, ct);
                stream.Flush(flushToDisk: true);
            }
            File.Move(temp, full, overwrite: true);
        }
        finally
        {
            try { File.Delete(temp); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }

    /// <summary><see cref="Write(IReadOnlyList{PrintPage}, string, PdfExportOptions?, IProgress{int}?, CancellationToken)"/> on a thread of its own.</summary>
    public static Task WriteAsync(IReadOnlyList<PrintPage> pages, string path, PdfExportOptions? options = null, IProgress<int>? progress = null, CancellationToken ct = default) =>
        StaTask.Run("BetterNotepad.PdfExport", () => Write(pages, path, options, progress, ct), ct);

    public static void Write(IReadOnlyList<PrintPage> pages, Stream output, PdfExportOptions? options = null, IProgress<int>? progress = null, CancellationToken ct = default)
    {
        options ??= new PdfExportOptions();
        if (pages.Count == 0) throw new ArgumentException("A PDF needs at least one page.", nameof(pages));
        using var scope = PrintScope.Enter(options.PictureDpi);
        var file = new PdfFile(output);
        var text = new PdfText(file);
        var images = new PdfImages(file, options.PhotosAsJpeg, Math.Clamp(options.PhotoQuality, 1, 100));
        var painter = new PdfPainter(file, text, images, Math.Clamp(options.RasterDpi, 36, 1200));

        var root = file.Reserve();
        var tree = file.Reserve();
        var ids = new int[pages.Count];
        var heights = new double[pages.Count];
        for (var i = 0; i < ids.Length; i++) ids[i] = file.Reserve();
        // readers find page 3000 through a few nodes instead of a list of thousands
        const int branch = 100;
        var nodes = ids.Length > branch ? new int[(ids.Length + branch - 1) / branch] : [];
        for (var i = 0; i < nodes.Length; i++) nodes[i] = file.Reserve();
        var bookmarks = new List<(PageBookmark Mark, int Page)>();
        var labels = new string?[pages.Count];
        // links can point to pages not yet seen: their annotations are written after all of them
        var links = new List<(int Id, PageLink Link, int Page)>();

        for (var i = 0; i < pages.Count; i++)
        {
            ct.ThrowIfCancellationRequested();
            var page = pages[i];
            double width = Math.Clamp(page.Width, 3, 14400), height = Math.Clamp(page.Height, 3, 14400);
            heights[i] = height;
            labels[i] = page.Label;
            bookmarks.AddRange(page.Bookmarks.Select(b => (b, i)));

            var content = new PdfStreamBuilder();
            content.Op($"1 0 0 -1 0 {PdfFile.N(height)} cm");
            painter.Draw(content, page.Record(), Matrix.Identity);
            var stream = file.Reserve();
            file.Stream(stream, "", content.Bytes());

            var annotations = new List<int>();
            foreach (var link in page.Links)
            {
                if (link.Area.IsEmpty || (link.Url is null ? link.TargetPage < 0 || link.TargetPage >= pages.Count : SafeUri(link.Url) is null)) continue;
                var id = file.Reserve();
                annotations.Add(id);
                links.Add((id, link, i));
            }
            var annots = annotations.Count > 0 ? $"/Annots[{string.Join(' ', annotations.Select(a => a + " 0 R"))}]" : "";
            file.Object(ids[i], $"<</Type/Page/Parent {(nodes.Length > 0 ? nodes[i / branch] : tree)} 0 R/MediaBox[0 0 {PdfFile.N(width)} {PdfFile.N(height)}]/Resources{content.Resources()}" +
                $"/Contents {stream} 0 R/Group<</S/Transparency/CS/DeviceRGB>>{annots}>>");
            progress?.Report(i + 1);
        }

        foreach (var (id, link, page) in links)
        {
            var a = link.Area;
            var action = link.Url is { } url
                ? $"/A<</S/URI/URI{PdfFile.Literal(SafeUri(url)!)}>>"
                : $"/Dest[{ids[link.TargetPage]} 0 R/XYZ 0 {PdfFile.N(heights[link.TargetPage] - link.TargetTop)} 0]";
            file.Object(id, $"<</Type/Annot/Subtype/Link/Rect[{PdfFile.N(a.Left)} {PdfFile.N(heights[page] - a.Bottom)} {PdfFile.N(a.Right)} {PdfFile.N(heights[page] - a.Top)}]" +
                $"/Border[0 0 0]{action}>>");
        }
        text.WriteFonts();

        for (var i = 0; i < nodes.Length; i++)
        {
            var kids = ids.AsSpan(i * branch, Math.Min(branch, ids.Length - i * branch)).ToArray();
            file.Object(nodes[i], $"<</Type/Pages/Parent {tree} 0 R/Count {kids.Length}/Kids[{string.Join(' ', kids.Select(k => k + " 0 R"))}]>>");
        }
        file.Object(tree, $"<</Type/Pages/Count {ids.Length}/Kids[{string.Join(' ', (nodes.Length > 0 ? nodes : ids).Select(i => i + " 0 R"))}]>>");
        var catalog = $"<</Type/Catalog/Pages {tree} 0 R";
        if (Outline(file, bookmarks, ids, heights) is { } outline) catalog += $"/Outlines {outline} 0 R";
        if (!string.IsNullOrWhiteSpace(options.Language)) catalog += $"/Lang{PdfFile.Text(options.Language)}";
        if (!string.IsNullOrEmpty(options.Title)) catalog += "/ViewerPreferences<</DisplayDocTitle true>>";
        if (PageLabels(labels) is { } numbers) catalog += $"/PageLabels<</Nums[{numbers}]>>";
        file.Object(root, catalog + ">>");

        var info = "<</Producer(BetterNotepad)";
        if (!string.IsNullOrEmpty(options.Title)) info += $"/Title{PdfFile.Text(options.Title)}";
        if (!string.IsNullOrEmpty(options.Author)) info += $"/Author{PdfFile.Text(options.Author)}";
        file.Finish(root, file.Object(info + ">>"));
    }

    /// <summary>Only addresses that open a browser or a mail program: a link in a document must not start anything on the computer.</summary>
    private static string? SafeUri(string url) =>
        Uri.TryCreate(url, UriKind.Absolute, out var u) && u.Scheme is "http" or "https" or "mailto" or "ftp" or "tel" ? u.AbsoluteUri : null;

    private sealed class Node(PageBookmark? mark, int page)
    {
        public PageBookmark? Mark => mark;
        public int Page => page;
        public int Id;
        public List<Node> Children = [];
        public int Count => Children.Sum(c => 1 + c.Count);
    }

    private static int? Outline(PdfFile file, List<(PageBookmark Mark, int Page)> bookmarks, int[] pages, double[] heights)
    {
        if (bookmarks.Count == 0) return null;
        var top = new Node(null, 0);
        var path = new List<Node> { top };
        foreach (var (mark, page) in bookmarks)
        {
            var node = new Node(mark, page);
            while (path.Count > 1 && path[^1].Mark!.Level >= mark.Level) path.RemoveAt(path.Count - 1);
            path[^1].Children.Add(node);
            path.Add(node);
        }
        void Number(Node n)
        {
            n.Id = file.Reserve();
            foreach (var c in n.Children) Number(c);
        }
        Number(top);
        void Emit(Node n, int? parent, Node? previous, Node? next)
        {
            var sb = "<<";
            if (n.Mark is { } m)
                sb += $"/Title{PdfFile.Text(m.Title)}/Parent {parent} 0 R/Dest[{pages[n.Page]} 0 R/XYZ 0 {PdfFile.N(heights[n.Page] - m.Top)} 0]";
            else sb += "/Type/Outlines";
            if (previous is not null) sb += $"/Prev {previous.Id} 0 R";
            if (next is not null) sb += $"/Next {next.Id} 0 R";
            if (n.Children.Count > 0) sb += $"/First {n.Children[0].Id} 0 R/Last {n.Children[^1].Id} 0 R/Count {n.Count}";
            file.Object(n.Id, sb + ">>");
            for (var i = 0; i < n.Children.Count; i++)
                Emit(n.Children[i], n.Id, i > 0 ? n.Children[i - 1] : null, i + 1 < n.Children.Count ? n.Children[i + 1] : null);
        }
        Emit(top, null, null, null);
        return top.Id;
    }

    /// <summary>Page label ranges, or null when every page is numbered by its position anyway.</summary>
    private static string? PageLabels(string?[] labels)
    {
        if (labels.Select((l, i) => l is null || l == (i + 1).ToString()).All(same => same)) return null;
        var parts = new List<string>();
        int? expected = null; // the number that continues the running decimal range
        for (var i = 0; i < labels.Length; i++)
        {
            var label = labels[i] ?? (i + 1).ToString();
            if (int.TryParse(label, out var n) && n > 0 && n.ToString() == label)
            {
                if (expected != n) parts.Add($"{i}<</S/D/St {n}>>");
                expected = n + 1;
            }
            else
            {
                parts.Add($"{i}<</P{PdfFile.Text(label)}>>");
                expected = null;
            }
        }
        return string.Join(' ', parts);
    }
}
