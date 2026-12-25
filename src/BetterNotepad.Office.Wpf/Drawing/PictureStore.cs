using System.Collections.Concurrent;
using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>Color changes Office applies when it shows a picture (the file keeps the original). All parts at their neutral value = no change.</summary>
internal sealed record PictureEffects
{
    public static readonly PictureEffects None = new();

    /// <summary>-1…1.</summary>
    public double Brightness { get; init; }
    public double Contrast { get; init; }
    public bool Grayscale { get; init; }
    /// <summary>Black below this brightness, white above.</summary>
    public double? Threshold { get; init; }
    public double Alpha { get; init; } = 1;
    public Rgba? DuotoneDark { get; init; }
    public Rgba? DuotoneLight { get; init; }
    public Rgba? ChangeFrom { get; init; }
    public Rgba? ChangeTo { get; init; }

    /// <summary>The effects among the children of a:blip.</summary>
    public static PictureEffects Read(XElem? blip, Theme theme)
    {
        var e = None;
        foreach (var c in blip?.Children ?? [])
            switch (c.Name)
            {
                case "a:lum": e = e with { Brightness = (c.Double("bright") ?? 0) / 100000, Contrast = (c.Double("contrast") ?? 0) / 100000 }; break;
                case "a:grayscl": e = e with { Grayscale = true }; break;
                case "a:biLevel": e = e with { Threshold = (c.Double("thresh") ?? 50000) / 100000 }; break;
                case "a:alphaModFix": e = e with { Alpha = Math.Clamp((c.Double("amt") ?? 100000) / 100000, 0, 1) }; break;
                case "a:duotone" when c.Children.Count >= 2: e = e with { DuotoneDark = theme.DrawingColor(c.Children[0]), DuotoneLight = theme.DrawingColor(c.Children[1]) }; break;
                case "a:clrChange": e = e with { ChangeFrom = theme.ColorIn(c.Child("a:clrFrom")), ChangeTo = theme.ColorIn(c.Child("a:clrTo")) }; break;
            }
        return e;
    }
}

/// <summary>
/// The decoded pictures of a document. Each is decoded on a worker thread no larger than it is shown, and held weakly: what no
/// page draws any more goes away with the next garbage collection.
/// </summary>
/// <param name="context">Where "ready" is told; null = on the worker thread.</param>
internal sealed class PictureStore(OfficePackage package, SynchronizationContext? context)
{
    private const int LargestSide = 6000;

    private sealed class Entry
    {
        public WeakReference<BitmapSource>? Image;
        public int Width;
        /// <summary>The image is as sharp as the file.</summary>
        public bool Full;
        public bool Failed;
        public bool Busy;
        public Size Points;
        public List<Action>? Waiting;
    }

    private static readonly SemaphoreSlim Slots = new(Math.Clamp(Environment.ProcessorCount / 2, 2, 4));

    private readonly ConcurrentDictionary<(string Part, PictureEffects Effects), Entry> _entries = new();

    /// <summary>Decode on the calling thread: printing, export, tests.</summary>
    public bool InPlace { get; set; }

    /// <summary>
    /// The picture for a place <paramref name="width"/> pixels wide; null while it is decoded, and <paramref name="ready"/> is
    /// called when it can be asked for again. A picture decoded for a smaller place is given at once and replaced later.
    /// </summary>
    public BitmapSource? Get(string part, PictureEffects effects, double width, double height, out bool failed, Action? ready)
    {
        var e = _entries.GetOrAdd((part, effects), static _ => new Entry());
        // steps, so that small changes of the zoom do not decode again
        var want = (int)Math.Min(LargestSide, Math.Pow(1.25, Math.Ceiling(Math.Log(Math.Max(width, 16), 1.25))));
        var tall = Math.Min(LargestSide, height * want / Math.Max(width, 1));
        lock (e)
        {
            failed = e.Failed;
            if (failed) return null;
            BitmapSource? have = null;
            if (e.Image?.TryGetTarget(out have) == true && (e.Full || e.Width >= width * 0.95)) return have;
            if (!InPlace && !PrintScope.IsOn)
            {
                if (ready is not null) (e.Waiting ??= []).Add(ready);
                if (!e.Busy)
                {
                    e.Busy = true;
                    _ = Task.Run(() => LoadLater(e, part, effects, want, tall));
                }
                return have;
            }
        }
        var image = Decode(part, effects, want, tall, e);
        failed = image is null;
        return image;
    }

    /// <summary>True when a picture of any sharpness is in memory (or never will be).</summary>
    public bool Has(string part, PictureEffects effects) =>
        InPlace || PrintScope.IsOn || (_entries.TryGetValue((part, effects), out var e) && (e.Failed || e.Image?.TryGetTarget(out _) == true));

    /// <summary>The picture when it is in memory, of whatever sharpness; nothing is decoded for it.</summary>
    public BitmapSource? Known(string part, PictureEffects effects) => _entries.TryGetValue((part, effects), out var e) && e.Image?.TryGetTarget(out var image) == true ? image : null;

    /// <summary>Forgets everything: pictures nobody draws go away, parts that were replaced are read again.</summary>
    public void Clear() => _entries.Clear();

    /// <summary>The size a picture says it has, in points; known once it is decoded.</summary>
    public Size? PointsOf(string part, PictureEffects effects) => _entries.TryGetValue((part, effects), out var e) && e.Points.Width > 0 ? e.Points : null;

    private async Task LoadLater(Entry e, string part, PictureEffects effects, int width, double height)
    {
        await Slots.WaitAsync().ConfigureAwait(false);
        BitmapSource? image = null;
        try
        {
            image = Decode(part, effects, width, height, e);
        }
        finally
        {
            Slots.Release();
            List<Action>? waiting;
            lock (e)
            {
                e.Busy = false;
                (waiting, e.Waiting) = (e.Waiting, null);
            }
            if (waiting is not null)
            {
                if (context is null) Tell();
                else
                    context.Post(_ =>
                    {
                        Tell();
                        GC.KeepAlive(image); // alive until the page has drawn it
                    }, null);
            }

            void Tell()
            {
                foreach (var w in waiting) w();
                GC.KeepAlive(image);
            }
        }
    }

    private BitmapSource? Decode(string part, PictureEffects effects, int width, double height, Entry e)
    {
        BitmapSource? image = null;
        var full = false;
        Size points = default;
        try
        {
            var data = GdiPlus.Unzipped(package.ReadBytes(part));
            if (GdiPlus.IsMetafile(data)) image = GdiPlus.RenderMetafile(data, width, (int)Math.Clamp(Math.Round(height), 1, LargestSide));
            else
            {
                var frame = BitmapDecoder.Create(new MemoryStream(data, writable: false), BitmapCreateOptions.DelayCreation | BitmapCreateOptions.IgnoreColorProfile, BitmapCacheOption.None).Frames[0];
                points = new Size(frame.PixelWidth * 72 / Dpi(frame.DpiX), frame.PixelHeight * 72 / Dpi(frame.DpiY));
                full = frame.PixelWidth <= width * 1.3;
                using var file = new LentStream(data);
                var bi = new BitmapImage();
                bi.BeginInit();
                bi.StreamSource = file;
                bi.CacheOption = BitmapCacheOption.OnLoad;
                bi.CreateOptions = BitmapCreateOptions.IgnoreColorProfile;
                if (!full) bi.DecodePixelWidth = width;
                else if (Math.Max(frame.PixelWidth, frame.PixelHeight) > LargestSide) bi.DecodePixelWidth = (int)((double)LargestSide / Math.Max(frame.PixelWidth, frame.PixelHeight) * frame.PixelWidth);
                bi.EndInit();
                image = bi;
            }
            if (image is not null && effects != PictureEffects.None) image = Changed(image, effects);
            if (image is { IsFrozen: false }) image.Freeze();
            if (image is BitmapImage) PictureBytes.Set(image, () => package.ReadBytes(part)); // unchanged pixels: a PDF can take the file itself
        }
        catch (Exception ex) when (ex is IOException or NotSupportedException or FileFormatException or InvalidDataException or ArgumentException or OverflowException or InvalidOperationException or OutOfMemoryException or System.Runtime.InteropServices.COMException or UnauthorizedAccessException)
        {
            image = null; // damaged, or a format Windows cannot read
        }
        lock (e)
        {
            if (image is null) e.Failed = true;
            else
            {
                e.Image = new WeakReference<BitmapSource>(image);
                e.Width = image.PixelWidth;
                e.Full = full;
                if (points.Width > 0) e.Points = points;
            }
        }
        return image;

        static double Dpi(double dpi) => dpi is > 1 and < 10000 ? dpi : 96;
    }

    /// <summary>Applies recoloring, brightness and transparency to the pixels.</summary>
    private static BitmapSource Changed(BitmapSource image, PictureEffects fx)
    {
        var src = image.Format == PixelFormats.Bgra32 ? image : new FormatConvertedBitmap(image, PixelFormats.Bgra32, null, 0);
        int w = src.PixelWidth, h = src.PixelHeight;
        var d = new byte[w * h * 4];
        src.CopyPixels(d, w * 4, 0);

        // Office's order: contrast around the middle that brightness has moved
        var slope = fx.Contrast >= 0 ? 1 / Math.Max(1 - fx.Contrast, 0.008) : 1 + fx.Contrast;
        var curve = new byte[256];
        for (var i = 0; i < 256; i++) curve[i] = (byte)Math.Clamp(Math.Round(((i / 255.0 + fx.Brightness / 2 - 0.5) * slope + 0.5 + fx.Brightness / 2) * 255), 0, 255);
        var gray = fx.Grayscale || fx.Threshold is not null || (fx.DuotoneDark is not null && fx.DuotoneLight is not null);
        var threshold = (fx.Threshold ?? 0) * 255;

        for (var i = 0; i < d.Length; i += 4)
        {
            if (fx.ChangeFrom is { } from && fx.ChangeTo is { } to && d[i] == from.B && d[i + 1] == from.G && d[i + 2] == from.R)
            {
                (d[i], d[i + 1], d[i + 2]) = (to.B, to.G, to.R);
                d[i + 3] = (byte)(d[i + 3] * to.A / 255);
            }
            if (gray)
            {
                var l = 0.114 * d[i] + 0.587 * d[i + 1] + 0.299 * d[i + 2];
                if (fx.Threshold is not null) l = l >= threshold ? 255 : 0;
                if (fx.DuotoneDark is { } a && fx.DuotoneLight is { } b)
                {
                    var t = l / 255;
                    d[i] = (byte)(a.B + (b.B - a.B) * t);
                    d[i + 1] = (byte)(a.G + (b.G - a.G) * t);
                    d[i + 2] = (byte)(a.R + (b.R - a.R) * t);
                }
                else d[i] = d[i + 1] = d[i + 2] = (byte)Math.Round(l);
            }
            d[i] = curve[d[i]];
            d[i + 1] = curve[d[i + 1]];
            d[i + 2] = curve[d[i + 2]];
            if (fx.Alpha < 1) d[i + 3] = (byte)(d[i + 3] * fx.Alpha);
        }
        return BitmapSource.Create(w, h, 96, 96, PixelFormats.Bgra32, null, d, w * 4);
    }
}
