using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>What the user asked for in the form for pictures of slides.</summary>
/// <param name="Slides">Places in the presentation, 0-based.</param>
/// <param name="Width">Pixels.</param>
public sealed record SlidePictureRequest(IReadOnlyList<int> Slides, int Width, bool Jpeg, bool ToClipboard);

/// <summary>Slides as PNG or JPEG pictures of any width, in a folder or on the clipboard.</summary>
public static class SlidePictures
{
    public const int UsualWidth = 1920, LeastWidth = 64, MostWidth = 7680;

    /// <summary>The form that asks for all of it; the app shows it as a popup of its ribbon and does the rest.</summary>
    public static FormSpec Form(PrintLabels labels, int count, int current, IReadOnlyList<int> selected, Action<SlidePictureRequest> done)
    {
        var several = selected.Count > 1;
        string[] what = several ? [L("picture.current"), labels.Format("slides.picture.selection", selected.Count), labels.Format("slides.picture.all", count)] : [L("picture.current"), labels.Format("slides.picture.all", count)];
        return new FormSpec(L("picture"),
        [
            new FormChoice("what", L("picture.what"), what, several ? 1 : 0), new FormChoice("format", L("picture.format"), ["PNG", "JPEG"], 0), new FormNumber("width", L("picture.width"), UsualWidth, RibbonUnit.None, LeastWidth, MostWidth),
            new FormChoice("to", L("picture.to"), [L("picture.folder"), L("picture.clipboard")], 0),
        ], L("picture.ok"), v => done(new SlidePictureRequest((int)v["what"] == 0 ? [current] : several && (int)v["what"] == 1 ? selected : [.. Enumerable.Range(0, count)], (int)Math.Round((double)v["width"]), (int)v["format"] == 1, (int)v["to"] == 1)));

        string L(string key) => labels["slides." + key];
    }

    /// <summary>A slide as a picture; on a thread that may draw (the UI's or an STA one).</summary>
    public static BitmapSource Draw(Presentation presentation, Slide slide, ISlideRenderer renderer, int width, DateTime? now = null)
    {
        var scene = renderer.Create(presentation, slide, new SceneOptions(SceneUse.Print) { PixelsPerPoint = 2, DecodeInPlace = true, Now = now ?? DateTime.Now });
        width = Math.Clamp(width, 1, MostWidth);
        var height = Math.Clamp((int)Math.Round(width * scene.Height / scene.Width, MidpointRounding.AwayFromZero), 1, 3 * MostWidth);
        var k = width / scene.Width;
        scene = renderer.Create(presentation, slide, new SceneOptions(SceneUse.Print) { PixelsPerPoint = k, DecodeInPlace = true, Now = now ?? DateTime.Now });
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, width, height));
            dc.PushTransform(new ScaleTransform(k, height / scene.Height));
            scene.Draw(dc);
            dc.Pop();
        }
        var bitmap = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        // nothing shines through: programs that do not know about transparency show the slide all the same
        var opaque = new FormatConvertedBitmap(bitmap, PixelFormats.Bgr24, null, 0);
        opaque.Freeze();
        return opaque;
    }

    public static byte[] Pack(BitmapSource picture, bool jpeg)
    {
        BitmapEncoder encoder = jpeg ? new JpegBitmapEncoder { QualityLevel = 92 } : new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(picture));
        var stream = new MemoryStream();
        encoder.Save(stream);
        return stream.ToArray();
    }

    /// <summary>
    /// Writes the pictures in the background: one slide as a file in the folder, several into a new folder in it, named after the
    /// presentation. Nothing is overwritten. Cancelling takes away what was written.
    /// </summary>
    /// <param name="name">Name of the presentation, without extension.</param>
    /// <returns>The files.</returns>
    public static async Task<IReadOnlyList<string>> SaveAsync(Presentation presentation, OfficePackage package, ITextLayouter layouter, SlidePictureRequest request, string folder, string name, PrintLabels labels,
        IProgress<int>? progress = null, CancellationToken ct = default, DateTime? now = null)
    {
        var files = new List<string>();
        await StaTask.Run("BetterNotepad.SlidePictures", () =>
        {
            var renderer = new Rendering.SlideRenderer(package, layouter);
            var extension = request.Jpeg ? ".jpg" : ".png";
            var safe = string.Concat(name.Split(Path.GetInvalidFileNameChars())).TrimEnd('.', ' ') is { Length: > 0 } s ? s : "slides";
            var one = request.Slides.Count == 1;
            var target = one ? folder : Free(Path.Combine(folder, safe), "", Directory.Exists);
            Directory.CreateDirectory(target);
            var digits = Math.Max(2, presentation.NumberOf(presentation.Slides.Length - 1).ToString(System.Globalization.CultureInfo.InvariantCulture).Length);
            try
            {
                foreach (var index in request.Slides)
                {
                    ct.ThrowIfCancellationRequested();
                    var number = labels.Format("slides.picture.name", presentation.NumberOf(index).ToString(System.Globalization.CultureInfo.InvariantCulture).PadLeft(digits, '0'));
                    var file = Free(Path.Combine(target, one ? $"{safe} - {number}" : number), extension, File.Exists);
                    var bytes = Pack(Draw(presentation, presentation.Slides[index], renderer, request.Width, now), request.Jpeg);
                    using (var stream = new FileStream(file, FileMode.CreateNew, FileAccess.Write))
                    {
                        files.Add(file);
                        stream.Write(bytes);
                    }
                    progress?.Report(files.Count);
                }
            }
            catch
            {
                foreach (var f in files) File.Delete(f);
                if (!one && !Directory.EnumerateFileSystemEntries(target).Any()) Directory.Delete(target);
                throw;
            }
            finally
            {
                renderer.Release();
            }
        }, ct).ConfigureAwait(false);
        return files;

        static string Free(string path, string extension, Func<string, bool> taken)
        {
            var free = path + extension;
            for (var i = 2; taken(free); i++) free = $"{path} ({i}){extension}";
            return free;
        }
    }

    /// <summary>One slide for the clipboard: as a bitmap for every program and as PNG for those that take it.</summary>
    public static DataObject ForClipboard(BitmapSource picture)
    {
        var data = new DataObject();
        data.SetImage(picture);
        data.SetData("PNG", new MemoryStream(Pack(picture, false)), false);
        return data;
    }

    /// <summary>Several slides for the clipboard: files made with <see cref="SaveAsync"/> in a folder of the app, pasted as pictures or files.</summary>
    public static DataObject ForClipboard(IReadOnlyList<string> files)
    {
        var data = new DataObject();
        var list = new System.Collections.Specialized.StringCollection();
        foreach (var f in files) list.Add(f);
        data.SetFileDropList(list);
        return data;
    }
}
