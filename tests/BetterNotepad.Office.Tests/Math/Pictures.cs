using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>Draws equations into PNG files (no window) to look at, next to the test's binaries.</summary>
internal static class Pictures
{
    public static readonly string Folder = Directory.CreateDirectory(Path.Combine(AppContext.BaseDirectory, "png", "math")).FullName;

    public static void Save(string name, double width, double height, double scale, Action<DrawingContext> draw)
    {
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, width * scale, height * scale));
            dc.PushTransform(new ScaleTransform(scale, scale));
            draw(dc);
        }
        var bitmap = new RenderTargetBitmap((int)Math.Ceiling(width * scale), (int)Math.Ceiling(height * scale), 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(bitmap));
        using var file = File.Create(Path.Combine(Folder, name + ".png"));
        png.Save(file);
    }

    /// <summary>A sheet of pieces under each other with their boxes and baselines.</summary>
    public static void Sheet(string name, IReadOnlyList<MathPiece> pieces, double scale = 2.5, bool boxes = false)
    {
        double width = pieces.Max(p => p.Width) + 20, height = pieces.Sum(p => p.Height + 8) + 10;
        Save(name, width, height, scale, dc =>
        {
            double y = 8;
            foreach (var p in pieces)
            {
                dc.PushTransform(new TranslateTransform(10, y));
                if (boxes)
                {
                    dc.DrawRectangle(null, new Pen(Brushes.LightSkyBlue, 0.3), new Rect(0, 0, p.Width, p.Height));
                    dc.DrawLine(new Pen(Brushes.LightPink, 0.3), new Point(0, p.Baseline), new Point(p.Width, p.Baseline));
                }
                p.Draw(dc);
                dc.Pop();
                y += p.Height + 8;
            }
        });
    }

    /// <summary>The folder of the documents to compare with, null where there is none.</summary>
    public static string? Corpus([CallerFilePath] string file = "")
    {
        if (Environment.GetEnvironmentVariable("BN_OFFICE_CORPUS") is { Length: > 0 } own) return Directory.Exists(own) ? own : null;
        for (var d = Path.GetDirectoryName(file); d is not null; d = Path.GetDirectoryName(d))
            if (Directory.Exists(Path.Combine(d, "artifacts", "office-corpus"))) return Path.Combine(d, "artifacts", "office-corpus");
        return null;
    }

    /// <summary>The equations of a document in order, with the document's settings for them.</summary>
    public static (List<XElem> Equations, MathSettings Settings) Read(string docx)
    {
        using var zip = ZipFile.OpenRead(docx);
        string Part(string n)
        {
            using var r = new StreamReader(zip.GetEntry(n)!.Open());
            return r.ReadToEnd();
        }
        var list = new List<XElem>();
        void Walk(XElem e)
        {
            foreach (var c in e.Children)
            {
                if (c.Name is "m:oMath" or "m:oMathPara") list.Add(c);
                else Walk(c);
            }
        }
        Walk(XmlParser.Parse(Part("word/document.xml")));
        return (list, OmmlReader.ReadSettings(XmlParser.Parse(Part("word/settings.xml")).Child("m:mathPr")));
    }
}
