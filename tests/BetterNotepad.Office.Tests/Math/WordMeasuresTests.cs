using System.Globalization;
using System.Reflection;
using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>
/// The sample equations against numbers measured in Word: where every glyph stands and how tall the line is, taken from the PDF
/// Word made of the documents <see cref="SampleDocument"/> writes (24 pt, WordMeasures.txt: list, number, ascent, descent, glyphs as x,y from the
/// beginning of the equation and its baseline). Samples whose glyphs a PDF does not name one by one (assembled braces) are left out.
/// </summary>
public class WordMeasuresTests
{
    private const double Size = 24, LineWidth = 481.9;

    [Theory]
    [InlineData("all", true)]
    [InlineData("all", false)]
    [InlineData("more", true)]
    [InlineData("third", true)]
    public void Glyphs_stand_where_Word_puts_them(string list, bool display)
    {
        using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("WordMeasures.txt")!;
        using var reader = new StreamReader(stream);
        string[] samples = list switch { "more" => SampleDocument.More, "third" => SampleDocument.Third, _ => SampleDocument.Equations };
        var factory = new MathFactory();
        var bad = new List<string>();
        var checks = 0;
        while (reader.ReadLine() is { } line)
        {
            var part = line.Split('\t');
            if (part[0] != list + (display ? "" : "-inline")) continue;
            checks++;
            var sample = samples[int.Parse(part[1], CultureInfo.InvariantCulture)];
            var piece = factory.Create(SampleDocument.Read(sample, display, SampleDocument.Size(48)), Size, Colors.Black, display, display ? LineWidth : double.PositiveInfinity);
            // measured from the baseline of the last line, where Word puts the end of the paragraph
            var last = piece.Baseline + piece.Lines[^1].Y + piece.Lines[^1].Row.Lines[^1].Y;
            var left = sample.StartsWith("<m:oMathPara") ? 0 : piece.ContentLeft;
            var ours = Glyphs.Of(piece).Where(g => g is { Kind: "g", H: > 0 }).Select(g => (X: g.X - left, Y: g.Y - last)).ToList();
            var word = part[4].Split(' ').Select(g => g.Split(',').Select(n => double.Parse(n, CultureInfo.InvariantCulture)).ToArray()).Select(n => (X: n[0], Y: n[1])).ToList();
            if (ours.Count != word.Count) bad.Add($"{sample}: {ours.Count} glyphs instead of {word.Count}");
            foreach (var g in word)
            {
                var near = ours.MinBy(o => Math.Abs(o.X - g.X) + Math.Abs(o.Y - g.Y));
                if (Math.Abs(near.X - g.X) > 0.8 || Math.Abs(near.Y - g.Y) > 0.8) bad.Add($"{sample}: a glyph at {g.X:0.0}, {g.Y:0.0} in Word, nearest {near.X:0.0}, {near.Y:0.0}");
            }
            if (part[2].Length == 0) continue;
            double ascent = double.Parse(part[2], CultureInfo.InvariantCulture), descent = double.Parse(part[3], CultureInfo.InvariantCulture);
            if (Math.Abs(last - ascent) > 0.7 || Math.Abs(piece.Height - last - descent) > 0.7) bad.Add($"{sample}: line {last:0.0} + {piece.Height - last:0.0} instead of {ascent:0.0} + {descent:0.0}");
        }
        Assert.True(checks > 40);
        Assert.True(bad.Count == 0, string.Join("\n", bad.Take(30)));
    }
}
