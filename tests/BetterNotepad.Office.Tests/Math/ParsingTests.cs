using BetterNotepad.Office.Equations;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>What typed formats are understood as; the expected side is a compact picture of the structure (see <see cref="Shape"/>).</summary>
public class ParsingTests
{
    [Theory]
    [InlineData("a/b", "{a|b}")]
    [InlineData("(a+b)/(c+d)", "{a+b|c+d}")]
    [InlineData("((a+b))/c", "{(a+b)|c}")]
    [InlineData("ab/cd+e", "{ab|cd}+e")]
    [InlineData("a/b/c", "{{a|b}|c}")]
    [InlineData("a\u2044b", "{a\u2044b}")]
    [InlineData("(a¦b)", "({a¦b})")]
    [InlineData("n⒞k", "({n¦k})")]
    [InlineData("a/", "a/")]
    [InlineData("/b", "/b")]
    [InlineData("a/=b", "a/=b")]
    public void Fractions(string linear, string shape) => Assert.Equal(shape, Shape.Of(LinearParser.Parse(linear)));

    [Theory]
    [InlineData("x^2", "x^{2}")]
    [InlineData("x_i", "x_{i}")]
    [InlineData("x_i^2", "x_{i}^{2}")]
    [InlineData("x^2_i", "x_{i}^{2}")]
    [InlineData("ab^2", "ab^{2}")]
    [InlineData("12^3", "12^{3}")]
    [InlineData("x^(a+1)", "x^{a+1}")]
    [InlineData("x^-1", "x^{-1}")]
    [InlineData("x^y^2", "x^{y^{2}}")]
    [InlineData("x_a_b", "x_{a_{b}}")]
    [InlineData("x^ab", "x^{ab}")]
    [InlineData("x^2/3", "{x^{2}|3}")]
    [InlineData("x^2+y^2", "x^{2}+y^{2}")]
    [InlineData("(a+b)^2", "(a+b)^{2}")]
    [InlineData("f'", "f^{′}")]
    [InlineData("f′(x)", "f^{′}(x)")]
    [InlineData("x^", "x^")]
    [InlineData("x_{i+1}", "x_{i+1}")]
    [InlineData("x^+ ", "x^{+}")]
    public void Scripts(string linear, string shape) => Assert.Equal(shape, Shape.Of(LinearParser.Parse(linear)));

    [Theory]
    [InlineData("√x", "√{x}")]
    [InlineData("√(x+1)", "√{x+1}")]
    [InlineData("√(3&x)", "√[3]{x}")]
    [InlineData("∛x", "√[3]{x}")]
    [InlineData("√ab+c", "√{ab}+c")]
    [InlineData("\\sqrt(x+1)", "√{x+1}")]
    [InlineData("\\sqrt x", "√{x}")]
    [InlineData("√n▒x", "√[n]{x}")]
    [InlineData("√", "√")]
    public void Roots(string linear, string shape) => Assert.Equal(shape, Shape.Of(LinearParser.Parse(linear)));

    [Theory]
    [InlineData("∑_(i=0)^n x_i", "∑_{i=0}^{n}⟦x_{i}⟧")]
    [InlineData("\\sum_(i=0)^n▒x_i +1", "∑_{i=0}^{n}⟦x_{i}⟧+1")]
    [InlineData("∫_0^1 f(x) dx", "∫_{0}^{1}⟦f(x) dx⟧")]
    [InlineData("∫x", "∫⟦x⟧")]
    [InlineData("∑_i", "∑_{i}⟦⟧")]
    [InlineData("∑_i^", "∑_i^")]
    [InlineData("a∑", "a∑")]
    [InlineData("∏_k▒〖a+b〗", "∏_{k}⟦a+b⟧")]
    public void Large_operators(string linear, string shape) => Assert.Equal(shape, Shape.Of(LinearParser.Parse(linear)));

    [Theory]
    [InlineData("sin x", "sin⟨x⟩")]
    [InlineData("sin x+1", "sin⟨x⟩+1")]
    [InlineData("sin(x)", "sin⟨(x)⟩")]
    [InlineData("sin^2 x", "sin^{2}⟨x⟩")]
    [InlineData("lim_(n→∞) a_n", "lim↓{n→∞}⟨a_{n}⟩")]
    [InlineData("log_2 8", "log_{2}⟨8⟩")]
    [InlineData("tg x", "tg⟨x⟩")]
    [InlineData("max=5", "max=5")]
    [InlineData("xsin y", "xsin y")]
    [InlineData("sin x cos y", "sin⟨x⟩cos⟨y⟩")]
    public void Functions(string linear, string shape) => Assert.Equal(shape, Shape.Of(LinearParser.Parse(linear)));

    [Theory]
    [InlineData("(a", "(a")]
    [InlineData("a)", "a)")]
    [InlineData("[0,1)", "[0,1)")]
    [InlineData("|x|", "|x|")]
    [InlineData("a|b", "a|b")]
    [InlineData("|x|+|y|", "|x|+|y|")]
    [InlineData("⟨a│b⟩", "⟨a│b⟩")]
    [InlineData("{a+b}", "{a+b}")]
    [InlineData("├]a┤[", "]a[")]
    [InlineData("■(a&b@c&d)", "[a&b@c&d]")]
    [InlineData("⒨(a&b@c&d)", "([a&b@c&d])")]
    [InlineData("\\matrix(1&2@3)", "[1&2@3&]")]
    [InlineData("█(x&=1@y&=2)", "█[x&=1@y&=2]")]
    [InlineData("x\u0302", "acc\u0302{x}")]
    [InlineData("(x+y)\u20D7", "acc\u20D7{x+y}")]
    [InlineData("¯(x+y)", "over{x+y}")]
    [InlineData("⏞(a+b)^n", "⏞{a+b}↑{n}")]
    [InlineData("▭(a+b)", "box{a+b}")]
    [InlineData("\"for all\" x", "'for all' x")]
    [InlineData("\\alpha+\\beta", "α+β")]
    [InlineData("\\frac{a}{b}+x^2", "{a|b}+x^{2}")]
    [InlineData("\\unknown x", "\\unknown x")]
    public void Brackets_and_others(string linear, string shape) => Assert.Equal(shape, Shape.Of(LinearParser.Parse(linear)));

    [Theory]
    [InlineData("\\frac{a}{b}", "{a|b}")]
    [InlineData("\\frac12", "{1|2}")]
    [InlineData("\\sqrt[3]{x+1}", "√[3]{x+1}")]
    [InlineData("\\sqrt 2", "√{2}")]
    [InlineData("x^{2}y", "x^{2}y")]
    [InlineData("x^2y", "x^{2}y")]
    [InlineData("x_{i}^{2}", "x_{i}^{2}")]
    [InlineData("\\alpha \\cdot \\beta", "α⋅β")]
    [InlineData("\\sum_{i=0}^{n} x_i = 5", "∑_{i=0}^{n}⟦x_{i}⟧=5")]
    [InlineData("\\int_0^1 f(x)\\,dx + C", "∫_{0}^{1}⟦f(x)\u2006dx⟧+C")]
    [InlineData("\\lim_{n \\to \\infty} a_n", "lim↓{n→∞}⟨a_{n}⟩")]
    [InlineData("\\sin(x) y", "sin⟨(x)⟩y")]
    [InlineData("\\left( \\frac{a}{b} \\right]", "({a|b}]")]
    [InlineData("\\left. x \\right|", "x|")]
    [InlineData("\\begin{matrix} a & b \\\\ c & d \\end{matrix}", "[a&b@c&d]")]
    [InlineData("\\begin{pmatrix} 1 & 2 \\\\ 3 & 4 \\\\ \\end{pmatrix}", "([1&2@3&4])")]
    [InlineData("\\begin{cases} x & x>0 \\\\ -x & x \\le 0 \\end{cases}", "{█[x&x>0@-x&x≤0]")]
    [InlineData("\\begin{aligned} a &= b \\\\ c &= d \\end{aligned}", "█[a&=b@c&=d]")]
    [InlineData("\\hat{x}+\\vec{ab}", "acc\u0302{x}+acc\u20D7{ab}")]
    [InlineData("\\overline{x+y}", "over{x+y}")]
    [InlineData("\\overbrace{a+b}^{n}", "⏞{a+b}↑{n}")]
    [InlineData("\\text{if } x", "'if 'x")]
    [InlineData("\\mathbb{R}", "R:DoubleStruck")]
    [InlineData("\\mathbf{v}", "v:Bold")]
    [InlineData("\\binom{n}{k}", "({n¦k})")]
    [InlineData("\\{a, b\\}", "{a,b}")]
    [InlineData("{a \\over b}", "{a|b}")]
    [InlineData("f'(x)", "f^{′}(x)")]
    [InlineData("$$E = mc^2$$", "E=mc^{2}")]
    [InlineData("\\not\\in", "∉")]
    [InlineData("\\unknown{x}", "\\unknownx")]
    [InlineData("\\frac{a}{", "\\fraca{")]
    [InlineData("x \\%", "x%")]
    public void Latex(string latex, string shape) => Assert.Equal(shape, Shape.Of(LatexParser.Parse(latex)));

    [Theory]
    [InlineData("\\frac{a}{b}", true)]
    [InlineData("\\alpha + 1", true)]
    [InlineData("x^{2}", true)]
    [InlineData("$x$", true)]
    [InlineData("a/b", false)]
    [InlineData("√(x)", false)]
    [InlineData("C:\\temp", false)]
    [InlineData("x_i", false)]
    public void Tells_latex_from_linear(string text, bool latex) => Assert.Equal(latex, LatexParser.LooksLikeLatex(text));

    [Fact]
    public void Linear_format_of_everything_builds_the_same_again()
    {
        var bad = new List<string>();
        foreach (var e in SampleDocument.Equations.Concat(SampleDocument.More).Concat(SampleDocument.Third).Where(e => !e.StartsWith('<') && !e.Contains("xright")))
        {
            var row = e.StartsWith("latex:") ? LatexParser.Parse(e[6..]) : LinearParser.Parse(e);
            var linear = LinearWriter.Write(row);
            var again = Shape.Of(LinearParser.Parse(linear));
            if (again != Shape.Of(row)) bad.Add($"{e}  →  {linear}  →  {again}  instead of  {Shape.Of(row)}");
        }
        Assert.True(bad.Count == 0, string.Join("\n", bad));
    }

    [Theory]
    [InlineData("\\frac{")]
    [InlineData("\\begin{matrix}a&b")]
    [InlineData("\\left(")]
    [InlineData("}}}{{{")]
    [InlineData("\\right)\\end{x}")]
    [InlineData("^^__")]
    [InlineData("((((((((")]
    [InlineData("\\\\\\")]
    [InlineData("■(■(■(")]
    [InlineData("")]
    public void Odd_text_is_kept(string text)
    {
        LinearParser.Parse(text);
        LatexParser.Parse(text);
    }

    [Fact]
    public void Deep_nesting_is_no_problem()
    {
        LinearParser.Parse(new string('(', 5000) + "x" + new string(')', 5000));
        LatexParser.Parse(string.Concat(Enumerable.Repeat("\\frac{", 3000)) + "x");
        LatexParser.Parse(new string('{', 3000) + "x" + new string('}', 3000));
    }

    [Fact]
    public void Random_text_never_throws()
    {
        var random = new Random(4711);
        string[] parts = ["a", "b", "1", "+", "=", "/", "^", "_", "(", ")", "[", "]", "{", "}", "|", " ", "√", "∑", "∫", "■", "█", "&", "@", "\\frac", "\\sqrt", "\\alpha", "\\begin{matrix}", "\\end{matrix}", "\\left", "\\right", "sin", "lim", "\"", "\\", "′",
            "\u0302", "⏞", "¯", "▒", "〖", "〗", "├", "┤", "│", ",", ".", "\U0001D465", "┬", "┴", "¦"];
        for (var i = 0; i < 20000; i++)
        {
            var text = string.Concat(Enumerable.Range(0, random.Next(1, 14)).Select(_ => parts[random.Next(parts.Length)]));
            var row = LinearParser.Parse(text);
            LatexParser.Parse(text);
            if (i % 10 == 0) OmmlReader.Read(OmmlWriter.Write(row));
        }
    }
}

/// <summary>A short text that shows how an equation is built.</summary>
internal static class Shape
{
    public static string Of(MathRow row) => string.Concat(row.Joined().Items.Select(Of));

    private static string Of(MathNode n) => n switch
    {
        MathRun { Style.Normal: true } r => $"'{r.Text}'",
        MathRun { Style.Alphabet: not MathAlphabet.Roman } r => r.Text + ":" + r.Style.Alphabet,
        MathRun { Style.Face: MathFace.Bold or MathFace.BoldItalic } r => r.Text + ":" + r.Style.Face,
        MathRun r => r.Text,
        MathFraction f => "{" + Of(f.Numerator) + f.Kind switch { FractionKind.Bar => "|", FractionKind.NoBar => "¦", FractionKind.Skewed => "⁄", _ => "∕" } + Of(f.Denominator) + "}",
        MathScript { Kind: ScriptKind.Pre } s => $"_{{{Of(s.Slots[0])}}}^{{{Of(s.Slots[1])}}}<{Of(s.Slots[2])}",
        MathScript s => Of(s.Base) + (s.Subscript is { } b ? $"_{{{Of(b)}}}" : "") + (s.Superscript is { } p ? $"^{{{Of(p)}}}" : ""),
        MathRadical r => "√" + (r.HideDegree ? "" : $"[{Of(r.Degree)}]") + $"{{{Of(r.Content)}}}",
        MathNary m => m.Symbol + (m.HideSub ? "" : $"_{{{Of(m.Lower)}}}") + (m.HideSup ? "" : $"^{{{Of(m.Upper)}}}") + $"⟦{Of(m.Operand)}⟧",
        MathDelimiter d => d.Begin + string.Join("│", d.Slots.Select(Of)) + d.End,
        MathFunction f => $"{Of(f.Name)}⟨{Of(f.Argument)}⟩",
        MathLimit l => $"{Of(l.Base)}{(l.Upper ? "↑" : "↓")}{{{Of(l.Limit)}}}",
        MathAccent a => $"acc{a.Mark}{{{Of(a.Slots[0])}}}",
        MathBar b => $"{(b.Top ? "over" : "under")}{{{Of(b.Slots[0])}}}",
        MathGroupCharacter g => $"{g.Mark}{{{Of(g.Slots[0])}}}",
        MathBorderBox b => $"box{{{Of(b.Slots[0])}}}",
        MathMatrix m => "[" + string.Join("@", Enumerable.Range(0, m.Rows).Select(r => string.Join("&", Enumerable.Range(0, m.Columns).Select(c => Of(m.Cell(r, c)))))) + "]",
        MathArray a => "█[" + string.Join("@", a.Slots.Select(Of)) + "]",
        MathStructure s => $"{s.GetType().Name}{{{string.Join("|", s.Slots.Select(Of))}}}",
        _ => "?",
    };
}
