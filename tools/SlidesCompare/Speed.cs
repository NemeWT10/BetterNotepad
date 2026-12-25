using System.Diagnostics;
using System.IO;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace SlidesCompare;

/// <summary>How long texts take to lay out: all of a presentation the first time and again from what was kept.</summary>
internal static class Speed
{
    public static int Run(string[] files)
    {
        Console.WriteLine($"{"presentation",-26} {"slides",6} {"first ms",9} {"again ms",9}");
        foreach (var file in files)
        {
            using var package = OfficePackage.Open(File.ReadAllBytes(file));
            var deck = PresentationReader.Read(package);
            double first = double.MaxValue, again = double.MaxValue;
            for (var round = 0; round < 5; round++)
            {
                var layouter = new TextLayouter();
                first = Math.Min(first, All(layouter));
                again = Math.Min(again, All(layouter));
            }
            Console.WriteLine($"{Path.GetFileNameWithoutExtension(file),-26} {deck.Slides.Length,6} {first,9:0.00} {again,9:0.00}");

            double All(TextLayouter layouter)
            {
                var clock = Stopwatch.StartNew();
                for (var i = 0; i < deck.Slides.Length; i++) SlideTexts.Of(package, deck, i, layouter);
                return clock.Elapsed.TotalMilliseconds;
            }
        }
        return 0;
    }
}
