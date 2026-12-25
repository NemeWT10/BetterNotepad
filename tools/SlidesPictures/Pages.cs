using System.IO;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace SlidesPictures;

/// <summary>What there is no picture of PowerPoint for: masters, layouts, notes pages and slides on the canvas, on one sheet per file.</summary>
internal static class Pages
{
    public static int Run(List<string> files, string output)
    {
        foreach (var file in files)
        {
            var t = new Thread(() => One(file, output));
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
            t.Join();
        }
        return 0;
    }

    private static void One(string file, string output)
    {
        using var package = OfficePackage.Open(File.ReadAllBytes(file));
        var p = PresentationReader.Read(package);
        var renderer = new SlideRenderer(package, new TextLayouter());
        var pages = p.Masters.SelectMany(static m => m.Layouts.Cast<SlidePage>().Prepend(m)).Concat(new[] { p.NotesMaster, p.HandoutMaster }.OfType<SlidePage>()).Concat(p.Slides.Take(12)).Concat(p.Slides.Take(12).Select(static s => s.Notes).OfType<SlidePage>()).ToList();
        const int across = 5, w = 480, h = 380;
        var sheet = Picture.Draw(across * w, (pages.Count + across - 1) / across * h, dc =>
        {
            dc.DrawRectangle(Brushes.Gray, null, new Rect(0, 0, across * w, 100000));
            for (var i = 0; i < pages.Count; i++)
            {
                var scene = renderer.Create(p, pages[i], new SceneOptions(SceneUse.Edit) { Prompts = true, DecodeInPlace = true, PixelsPerPoint = 0.6 });
                var k = Math.Min((w - 12) / scene.Width, (h - 12) / scene.Height);
                dc.PushTransform(new MatrixTransform(k, 0, 0, k, i % across * w + 6, i / across * h + 6));
                scene.Draw(dc);
                dc.Pop();
            }
        });
        sheet.Save(Path.Combine(output, Path.GetFileNameWithoutExtension(file) + "-pages.jpg"), 88);
        Console.WriteLine($"{Path.GetFileNameWithoutExtension(file)}: {pages.Count} pages");
    }
}
