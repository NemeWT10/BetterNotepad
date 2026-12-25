using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Equations;

public class DrawingTests
{
    private static MathPiece Draw(MathRow row, bool display = true, double width = double.PositiveInfinity) => new MathFactory().Create(new MathEquation(row) { Display = display }, 20, Colors.Black, display, width);

    /// <summary>The samples as documents for Word and our layout of them as numbers, side by side (see SampleDocument).</summary>
    [Theory]
    [InlineData("all", 24)]
    [InlineData("small", 11)]
    [InlineData("more", 24)]
    [InlineData("third", 24)]
    [InlineData("gallery", 24)]
    public void Samples_are_written(string name, double size)
    {
        string[] display = name switch { "more" => SampleDocument.More, "third" => SampleDocument.Third, "gallery" => [.. MathGallery.Structures.SelectMany(c => c.Groups).SelectMany(g => g.Items).Concat(MathGallery.Equations).Select(i => i.Omml)], _ => SampleDocument.Equations }, inline = [.. display.SkipLast(name switch { "more" => 11, "third" or "gallery" => 0, _ => 2 })];
        SampleDocument.Write(Path.Combine(Pictures.Folder, $"equations-{name}.docx"), display, inline, (int)(2 * size));
        var factory = new MathFactory();
        var props = SampleDocument.Size((int)(2 * size));
        var lines = display.Select(e => Glyphs.Json(e, factory.Create(SampleDocument.Read(e, true, props), size, Colors.Black, true, 481.9)))
            .Concat(inline.Select(e => Glyphs.Json(e, factory.Create(SampleDocument.Read(e, false, props), size, Colors.Black, false, double.PositiveInfinity))));
        File.WriteAllText(Path.Combine(Pictures.Folder, $"equations-{name}.json"), "[" + string.Join(",\n", lines) + "]");
    }

    /// <summary>The document of the corpus with equations, drawn under each other in a column as wide as its text.</summary>
    [Fact]
    public void Corpus_document_draws()
    {
        if (Pictures.Corpus() is not { } corpus || !File.Exists(Path.Combine(corpus, "docx", "09-equations.docx"))) return;
        var (equations, settings) = Pictures.Read(Path.Combine(corpus, "docx", "09-equations.docx"));
        Assert.NotEmpty(equations);
        var factory = new MathFactory(settings);
        Pictures.Sheet("corpus-09", [.. equations.Select(e => (MathPiece)factory.Create(e, 11, Colors.Black, e.Name == "m:oMathPara", e.Name == "m:oMathPara" ? 453.6 : double.PositiveInfinity))], 2);
        File.WriteAllText(Path.Combine(Pictures.Folder, "corpus-09.txt"), string.Join("\n", equations.Select(e => LinearWriter.Write(OmmlReader.Read(e)))));
    }

    [Fact]
    public void Speed()
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();
        MathFactory.Trim();
        MathFont.Get("Cambria Math");
        var load = clock.Elapsed.TotalMilliseconds;
        var elements = SampleDocument.Equations.Select(e => XmlParser.Parse(OmmlWriter.Write(SampleDocument.Read(e, true, SampleDocument.Size(22)), true))).ToList();
        var factory = new MathFactory();
        double best = double.MaxValue;
        for (var round = 0; round < 5; round++)
        {
            clock.Restart();
            foreach (var e in elements) factory.Create(e, 11, Colors.Black, true, 450);
            best = Math.Min(best, clock.Elapsed.TotalMilliseconds);
        }
        File.WriteAllText(Path.Combine(Pictures.Folder, "speed.txt"), $"font {load:0.0} ms, {elements.Count} equations {best:0.0} ms");
        Assert.True(best / elements.Count < 5, $"{best / elements.Count} ms per equation");
    }

    [Fact]
    public void Sheet_of_everything()
    {
        string[] linear =
        [
            "x=(-b±√(b^2-4ac))/2a", "a/b+c^2+x_i^2+f'(x)", "∑_(i=0)^n▒x_i^2 =∫_0^1▒〖f(x)dx〗", "∏_(k=1)^n k ∬_D f dA", "e^(iπ)+1=0", "√(3&x+1)+∛x+√(a/b)", "(a/b)^2 [c/(1+1/d)]|x/y|", "lim_(n→∞) (1+1/n)^n",
            "sin^2 θ+cos^2 θ=1", "(■(a&b@c&d))", "f(x)={█(-x,&x<0@x,&x≥0)┤", "a⃗+x̂+(abc)̂+¯(x+y)+▁(ab)", "⏞(a+b+c)^3+⏟(x+y)_n", "▭(E=mc^2 )", "(n¦k)=n!/k!(n-k)!", "a⁄b+a∕b",
            "x_1,x_2,…,x_n∈ℝ,\"for all \"n≥1", "[0,1)∪{2}→⟨a│b⟩", "1/(1+1/(1+1/x))", "∮_C▒〖F⃗⋅dr⃗〗=0", "α+β+Γ+Ω+∂x+∇×E⃗",
        ];
        Pictures.Sheet("everything", [.. linear.Select(l => Draw(LinearParser.Parse(l)))], boxes: true);
        Pictures.Sheet("more", [.. SampleDocument.More[76..104].Select(e => new MathFactory().Create(SampleDocument.Read(e, true, SampleDocument.Size(48)), 24, Colors.Black, true, double.PositiveInfinity))], 0.9);
        Pictures.Sheet("everything-inline", [.. linear.Select(l => Draw(LinearParser.Parse(l), false))], boxes: true);
    }
}
