using System.IO.Compression;
using System.Text;
using BetterNotepad.Office.Equations;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>A document with one equation per paragraph, every construct once: for comparing with what Word makes of it.</summary>
internal static class SampleDocument
{
    /// <summary>In the linear format. The order is that of WordMeasures.txt: new samples go to the end of <see cref="Third"/>.</summary>
    public static readonly string[] Equations =
    [
        "x", "a+b", "a=b", "a+b=c-d", "-a", "a=-b", "a,b", "3,14", "f(x)", "ab", "fg", "f+g", "f=g", "2x", "x!", "a:b", "a→b", "a<b", "a∙b", "a×b", "a⋅b", "a∈A", "∀x", "|x|", "x y",
        "a/b", "ab/cd", "(a+b)/(c+d)", "a/b+c", "1+a/b", "(a/b)/c", "a/(b/c)", "1/(1+1/(1+1/x))", "a⁄b", "a∕b", "a¦b", "f/g", "x^2/y_1",
        "x^2", "x_1", "x_1^2", "f^2", "f_1", "f_1^2", "V^2", "V_1^2", "Γ_1^2", "(a+b)^2", "(a/b)^2", "x^y^2", "x_a_b", "e^(x+1)", "x^2+y^2", "a_(i,j)", "x^(a/b)", "〖〗_1^2 X", "A_1^2 B", "x′", "f′(x)",
        "√x", "√2", "√(x+1)", "√(3&x)", "√(n&a+b)", "√(a/b)", "√(x^2+1)", "√(1+√(1+x))", "√(n&a/b)", "√y",
        "∑_(i=1)^n▒i", "∑_i▒a_i", "∑▒a", "∑_(i=1)^n▒〖a/b〗", "∏_(k=1)^n▒k", "∫_0^1▒x", "∫▒x", "∫_a^b▒〖f(x)dx〗", "∫_a^b▒〖a/b〗", "∬_D▒f", "∮_C▒f", "∭▒f", "⋃_(i=1)^n▒A_i", "∫┬0┴1▒x", "a+∑_i▒b", "a∫▒b",
        "(a)", "(a+b)", "[a+b]", "{a+b}", "|a+b|", "‖a‖", "⟨a│b⟩", "(a/b)", "[a/b]", "{a/b}", "|a/b|", "(a/(b/c))", "((a/b)/(c/d))", "⌊a/b⌋", "⌈a/b⌉", "(x^2)", "(x_i^2)", "(∑_(i=1)^n▒i)", "├(a/b┤", "a(b)c", "(a)(b)", "[0,1)", "(a│b│c)", "(f)",
        "sin x", "cos 2x", "sin(x)", "sin^2 x", "log_2 x", "lim_(n→∞) a_n", "max_(x∈A) f(x)", "ln x+1", "2 sin x", "a sin x", "sin x cos y", "lim_(x→0) (sin x)/x",
        "x̂", "a⃗", "x̅", "ẋ", "ẍ", "x̃", "i⃗", "A⃗", "(ab)⃗", "(a+b)̂", "(abc)̃", "¯x", "¯(x+y)", "▁(x+y)", "⏞(a+b+c)", "⏟(a+b+c)", "⏞(a+b)^n", "⏟(a+b)_n", "→┴abc", "→┬abc", "=┴def", "x┬a", "x┴a",
        "■(a&b@c&d)", "(■(a&b@c&d))", "[■(1&0&0@0&1&0@0&0&1)]", "(■(a/b&c@d&e))", "|■(a&b@c&d)|", "(■(a@b))", "■(a&b)", "(■(a^2&b@c&d_1@e&f))",
        "█(a+b=c@d=e+f)", "█(a+b&=c@d&=e+f)", "{█(-x,&x<0@x,&x≥0)┤", "█(x&=a/b@y&=c)", "█(10&x+&3&y=2@3&x+&13&y=4)", "{█(x+y=1@x-y=0)┤", "{█(a/b@c)┤",
        "▭(a+b)", "▭a", "□(a+b)", "⟡(ab)c", "a=b=c", "a≤b≤c", "x=(-b±√(b^2-4ac))/2a", "(x+a)^n=∑_(k=0)^n▒〖(n¦k)x^k a^(n-k)〗", "e^x=1+x/1!+x^2/2!+x^3/3!+⋯,\"  \"-∞<x<∞", "\"abc\"", "a\"abc\"b", "a=5\" kg\"",
        "α+β+γ", "Γ+Δ+Ω", "∂x", "∇f", "ℝ", "∞", "…", "⋯", "a…b", "A+B+C", "12+34", "ABC", "sin", "a∗b", "a/b/c", "a±b", "a∘b", "∅", "a≠b", "a⊂b", "a∧b", "ε+ϵ+φ+ϕ+θ+ϑ",
        "a+b+c+d+e+f+g+h+i+j+k+l+m+n+o+p+q+r+s+t+u+v+w+x+y+z+a+b+c+d+e+f+g+h=i+j+k+l+m+n+o+p+q+r+s+t+u+v+w+x+y+z",
        "f(x)=a_0+a_1 x+a_2 x^2+a_3 x^3+a_4 x^4+a_5 x^5+a_6 x^6+a_7 x^7+a_8 x^8+a_9 x^9=b_0+b_1 x+b_2 x^2+b_3 x^3+b_4 x^4+b_5 x^5+b_6 x^6",
    ];

    /// <summary>What the first list leaves open; "latex:" and OMML are allowed too.</summary>
    public static readonly string[] More =
    [
        "a(b/c)d", "a a/b c", "ab/c d", "(a/b)(c/d)", "f(a/b)", "[a/b]+c", "2(x/y)z", "(a/b)c", "a+(b/c)=d", "x(■(a&b@c&d))y", "■(a&b@c&d)x", "2√x y", "a√(b/c)d",
        "(∑_(i=1)^n▒a_i)/n", "1/(∑_(i=1)^n▒a_i)", "(∫_0^1▒x)/2", "(lim_(x→0) x)/2", "√(∑_(i=1)^n▒x_i^2)", "√(a+b/c)", "√(√(√x))", "√(3&a/b)", "√(x/y+1)", "√((a+b)/(c+d))", "√(x_1^2+x_2^2)", "√(■(a@b))",
        "(a/b)^2+c", "(a/b)_1", "(a/b)_1^2", "[x^2/y]_0^1", "(a+b)_n", "(x^2)^3", "(x_1^2)^3", "((a+b)^2)^3", "√x^2", "x^√2", "x^(a^2)", "x_(a_1)", "x^(∑_i▒a)", "e^(-(x^2)/(2σ^2))", "e^(x^2/2)", "e^(-x^2)", "2^(1/2)", "a_n^(1/n)",
        "(x^2+1)", "(x_1+x_2)", "(x_1^2+x_2^2)", "(√x)", "(√(x^2+1))", "(1/(1+x))", "((x+1)/(x-1))", "((a/b)/c)", "(a/(b/c))", "(∫_0^1▒x)", "(∑▒a)", "(x^(y^2))", "(■(a&b@c&d@e&f@g&h))", "{a/b}", "|x^2|", "‖a/b‖", "⟨a/b⟩", "[x_1^2]", "(y)", "(Q)", "(x̂)", "(x⃗+y⃗)", "(A⃗)",
        "Â", "A̅", "Ȧ", "Ã", "y⃗", "b̂", "(AB)⃗", "(AB)̂", "(x+y+z)̃", "¯A", "¯(a/b)", "▁y", "⏟(x+y)", "⏞(x)", "⏞(a/b)", "⏟(a/b)", "⏟(a+b)_(n razy)", "x̂^2", "x̂_i", "¯x^2", "f̂(x)",
        "latex:A\\xrightarrow{abc}B", "latex:A\\xrightarrow{n\\to\\infty}B",
        "<m:oMath><m:groupChr><m:groupChrPr><m:chr m:val=\"→\"/><m:pos m:val=\"top\"/></m:groupChrPr><m:e><m:r><m:t>abc</m:t></m:r></m:e></m:groupChr></m:oMath>",
        "<m:oMath><m:groupChr><m:groupChrPr><m:chr m:val=\"⇒\"/><m:vertJc m:val=\"bot\"/></m:groupChrPr><m:e><m:r><m:t>abcdefgh</m:t></m:r></m:e></m:groupChr></m:oMath>",
        "<m:oMath><m:groupChr><m:groupChrPr><m:chr m:val=\"⇔\"/><m:vertJc m:val=\"bot\"/></m:groupChrPr><m:e><m:r><m:t>a</m:t></m:r></m:e></m:groupChr></m:oMath>",
        "<m:oMath><m:borderBox><m:borderBoxPr><m:hideTop m:val=\"1\"/><m:hideBot m:val=\"1\"/><m:hideLeft m:val=\"1\"/><m:hideRight m:val=\"1\"/><m:strikeBLTR m:val=\"1\"/></m:borderBoxPr><m:e><m:r><m:t>a+b</m:t></m:r></m:e></m:borderBox></m:oMath>",
        "<m:oMath><m:borderBox><m:borderBoxPr><m:strikeH m:val=\"1\"/><m:strikeV m:val=\"1\"/></m:borderBoxPr><m:e><m:r><m:t>a+b</m:t></m:r></m:e></m:borderBox></m:oMath>",
        "<m:oMath><m:sPre><m:sub><m:r><m:t>1</m:t></m:r></m:sub><m:sup><m:r><m:t>23</m:t></m:r></m:sup><m:e><m:r><m:t>X</m:t></m:r></m:e></m:sPre></m:oMath>",
        "<m:oMath><m:nary><m:naryPr><m:chr m:val=\"∑\"/><m:limLoc m:val=\"subSup\"/></m:naryPr><m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>i</m:t></m:r></m:e></m:nary></m:oMath>",
        "<m:oMath><m:nary><m:naryPr><m:grow m:val=\"1\"/><m:subHide m:val=\"1\"/><m:supHide m:val=\"1\"/></m:naryPr><m:sub/><m:sup/><m:e><m:f><m:num><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:num><m:den><m:f><m:num><m:r><m:t>c</m:t></m:r></m:num><m:den><m:r><m:t>d</m:t></m:r></m:den></m:f></m:den></m:f></m:e></m:nary></m:oMath>",
        "<m:oMath><m:nary><m:naryPr><m:chr m:val=\"∑\"/><m:grow m:val=\"1\"/><m:subHide m:val=\"1\"/><m:supHide m:val=\"1\"/></m:naryPr><m:sub/><m:sup/><m:e><m:f><m:num><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:num><m:den><m:f><m:num><m:r><m:t>c</m:t></m:r></m:num><m:den><m:r><m:t>d</m:t></m:r></m:den></m:f></m:den></m:f></m:e></m:nary></m:oMath>",
        "<m:oMath><m:sSup><m:e/><m:sup/></m:sSup><m:r><m:t>+</m:t></m:r><m:f><m:num/><m:den/></m:f></m:oMath>",
        "<m:oMath><m:d><m:dPr><m:shp m:val=\"match\"/></m:dPr><m:e><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:f><m:num><m:r><m:t>b</m:t></m:r></m:num><m:den><m:r><m:t>c</m:t></m:r></m:den></m:f></m:den></m:f></m:e></m:d></m:oMath>",
        "<m:oMath><m:m><m:mPr><m:rSpRule m:val=\"1\"/><m:cGpRule m:val=\"2\"/><m:mcs><m:mc><m:mcPr><m:count m:val=\"1\"/><m:mcJc m:val=\"left\"/></m:mcPr></m:mc><m:mc><m:mcPr><m:count m:val=\"1\"/><m:mcJc m:val=\"right\"/></m:mcPr></m:mc></m:mcs></m:mPr><m:mr><m:e><m:r><m:t>aaa</m:t></m:r></m:e><m:e><m:r><m:t>bbb</m:t></m:r></m:e></m:mr><m:mr><m:e><m:r><m:t>c</m:t></m:r></m:e><m:e><m:r><m:t>d</m:t></m:r></m:e></m:mr></m:m></m:oMath>",
        "<m:oMath><m:eqArr><m:eqArrPr><m:maxDist m:val=\"1\"/></m:eqArrPr><m:e><m:r><m:t>E=mc#(1)</m:t></m:r></m:e></m:eqArr></m:oMath>",
        "<m:oMath><m:r><m:rPr><m:nor/></m:rPr><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"/></w:rPr><m:t>speed</m:t></m:r><m:r><m:t>=5 </m:t></m:r><m:r><m:rPr><m:nor/></m:rPr><m:t>km/h</m:t></m:r></m:oMath>",
        "<m:oMath><m:r><m:rPr><m:sty m:val=\"b\"/></m:rPr><m:t>Ab1</m:t></m:r><m:r><m:rPr><m:sty m:val=\"bi\"/></m:rPr><m:t>Abα</m:t></m:r><m:r><m:rPr><m:scr m:val=\"script\"/></m:rPr><m:t>ABab</m:t></m:r><m:r><m:rPr><m:scr m:val=\"fraktur\"/></m:rPr><m:t>ABab</m:t></m:r><m:r><m:rPr><m:scr m:val=\"double-struck\"/></m:rPr><m:t>ABab1</m:t></m:r><m:r><m:rPr><m:scr m:val=\"sans-serif\"/></m:rPr><m:t>ABab1</m:t></m:r><m:r><m:rPr><m:scr m:val=\"monospace\"/></m:rPr><m:t>ABab1</m:t></m:r><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>ABabα</m:t></m:r></m:oMath>",
        "a\u2003b", "a\u2009b", "a\u2002b", "a\u2005b", "a = b", "a + b", "a , b", "x|y", "a∣b", "a∥b", "a'", "a*b", "n!", "n!k", "50%", "a;b", "a/b/c", "x.y", "∠A", "a⊥b", "¬a", "x∧y", "dx", "ⅆx", "a:=b", "a≔b", "5°", "∑x", "a∑x", "∫x",
        "<m:oMathPara><m:oMath><m:r><m:t>a=b</m:t></m:r><m:r><w:br/></m:r></m:oMath><m:oMath><m:r><m:t>aaaa=bbbb</m:t></m:r><m:r><w:br/></m:r></m:oMath><m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMath><m:r><m:t>a</m:t></m:r><m:r><m:rPr><m:aln/></m:rPr><m:t>=b</m:t></m:r><m:r><w:br/></m:r></m:oMath><m:oMath><m:r><m:t>aaaa</m:t></m:r><m:r><m:rPr><m:aln/></m:rPr><m:t>=bbbb</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMathParaPr><m:jc m:val=\"center\"/></m:oMathParaPr><m:oMath><m:r><m:t>a=b</m:t></m:r><m:r><w:br/></m:r></m:oMath><m:oMath><m:r><m:t>aaaa=bbbb</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMathParaPr><m:jc m:val=\"right\"/></m:oMathParaPr><m:oMath><m:r><m:t>a=b</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMath><m:r><m:t>a=b</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMath><m:r><m:t>a+b+c</m:t></m:r><m:r><m:rPr><m:brk m:alnAt=\"1\"/></m:rPr><m:t>+d+e=f</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMath><m:r><m:t>a=b+c</m:t></m:r><m:r><m:rPr><m:brk m:alnAt=\"1\"/></m:rPr><m:t>=d+e=f</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMath><m:r><m:t>aaaaaa+bbbbbbbb+cccccccc+dddddddddd+eeeeeeeeeee+ffffffffffffff+gggggggggggg+hhhhhhhhhhhhhhhh=iiiiiiiiiii+jjjjjjjjjjjj+kkkkkkkkkkkk+llllllllllll+mmmmmmmmmmmm</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMath><m:r><m:t>aaaaaa=bbbbbbbb+cccccccc+dddddddddd+eeeeeeeeeee+ffffffffffffff+gggggggggggg+hhhhhhhhhhhhhhhh=iiiiiiiiiii+jjjjjjjjjjjj+kkkkkkkkkkkk+llllllllllll+mmmmmmmmmmmm</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMath><m:r><m:t>aaaaaaaaaaaaaaaaaaaa=bbbbbbbbccccccccddddddddd+eeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeeee+ffffffffffffffggggggggggggghhhhhhhhhhhhhhhhiiiii</m:t></m:r></m:oMath></m:oMathPara>",
        "<m:oMathPara><m:oMath><m:r><m:t>x=</m:t></m:r><m:d><m:e><m:r><m:t>bbbbbbbbbbbbb+cccccccccccccccccccc+ddddddddddddddddd+eeeeeeeeeeeeeeeeeee+ffffffffffffffffff+ggggggggggggggggg+hhhhhhhhhhhhhhhhh</m:t></m:r></m:e></m:d><m:r><m:t>+y</m:t></m:r></m:oMath></m:oMathPara>",
    ];

    /// <summary>Details that came up while comparing the first two lists.</summary>
    public static readonly string[] Third =
    [
        "a(n¦k)b", "a(x_1^2 )b", "a[x/y]b", "a(√x)b", "a(■(a&b@c&d))b", "a(∑▒x)b", "a(x^2 )b", "∑_i▒(a/b)", "∑_i▒(a)", "a{x/y}b", "a|x/y|b", "(n¦k)x", "(n¦k)=c", "a¦b c", "a⁄b c", "a∕b c", "∑_i▒(n¦k)", "∑▒(a)", "∑_i^n▒(a)", "∫_0^1▒(a)", "∫_0^1▒(a/b)",
        "a√x b", "sin (a/b)", "sin (n¦k)", "a ⅆx", "aⅆx", "xⅆy", "f(x)ⅆx", "n!(n-k)!", "n!+k", "n!/2", "a…", "a,…,b", "a+…+b", "(…)", "a⋯b", "a.", "a%b", "a‰", "a∞b", "∂f/∂x", "∂²f", "a′b", "a′+b", "〖x^2〗^3", "〖√x〗^2", "√x^2", "〖a/b〗^2", "〖¯x〗_1", "〖x_1〗^2",
        "x_i^(j+1)", "x_(i+1)^2", "x_1^(1/2)", "x_(1/2)^1", "x_(1/2)", "x^(1/2)", "x_y^2", "x_g^g", "∑_(i=1)^(n/2)▒i", "∑_(i∈I)^∞▒x", "∑_█(i=1@j=2)▒x", "lim_(x→a) (f(x))/(g(x))", "max_i^2 x",
        "<m:oMath><m:r><m:t>a+b+c</m:t></m:r><m:r><m:rPr><m:brk m:alnAt=\"1\"/></m:rPr><m:t>+</m:t></m:r><m:r><m:t>d+e=f</m:t></m:r></m:oMath>",
        "<m:oMath><m:r><m:t>a=b+c</m:t></m:r><m:r><m:rPr><m:brk/></m:rPr><m:t>=</m:t></m:r><m:r><m:t>d+e=f</m:t></m:r></m:oMath>",
        "<m:oMath><m:r><m:t>a=b+c</m:t></m:r><m:r><m:rPr><m:brk m:alnAt=\"2\"/></m:rPr><m:t>+</m:t></m:r><m:r><m:t>d+e=f</m:t></m:r></m:oMath>",
        "<m:oMath><m:r><m:t>a=b+c</m:t></m:r><m:box><m:boxPr><m:opEmu m:val=\"1\"/><m:brk m:alnAt=\"1\"/></m:boxPr><m:e><m:r><m:t>+</m:t></m:r></m:e></m:box><m:r><m:t>d+e=f</m:t></m:r></m:oMath>",
        "<m:oMath><m:r><m:t>A</m:t></m:r><m:box><m:boxPr><m:opEmu m:val=\"1\"/></m:boxPr><m:e><m:r><m:t>+</m:t></m:r></m:e></m:box><m:r><m:t>B</m:t></m:r></m:oMath>",
        "<m:oMath><m:r><m:t>A</m:t></m:r><m:box><m:boxPr/><m:e><m:r><m:t>+</m:t></m:r></m:e></m:box><m:r><m:t>B</m:t></m:r></m:oMath>",
        "<m:oMath><m:d><m:dPr><m:grow m:val=\"0\"/></m:dPr><m:e><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:e></m:d></m:oMath>",
        "<m:oMath><m:phant><m:phantPr><m:zeroWid m:val=\"1\"/></m:phantPr><m:e><m:r><m:t>abc</m:t></m:r></m:e></m:phant><m:r><m:t>d</m:t></m:r></m:oMath>",
        "<m:oMath><m:phant><m:phantPr><m:show m:val=\"0\"/><m:zeroAsc m:val=\"1\"/><m:zeroDesc m:val=\"1\"/></m:phantPr><m:e><m:r><m:t>abc</m:t></m:r></m:e></m:phant><m:r><m:t>d</m:t></m:r></m:oMath>",
    ];

    /// <summary>A sample as an equation: linear format, "latex:…" or OMML; the size is put into every run.</summary>
    public static MathEquation Read(string e, bool display, MathTextProps props)
    {
        MathEquation q;
        if (e.StartsWith('<')) q = OmmlReader.Read(e);
        else if (e.StartsWith("latex:")) q = new MathEquation(LatexParser.Parse(e[6..]));
        else q = new MathEquation(LinearParser.Parse(e));
        MathRow Walk(MathRow r) => r.IsEmpty ? r : r.With([.. r.Items.Select(n => n switch
        {
            MathRun { Style.Normal: true, Props.Font: "Calibri" } run => run with { Props = props with { Raw = props.Raw!.Replace("Cambria Math", "Calibri"), Font = "Calibri" } },
            MathRun run => run with { Props = props },
            MathStructure s => s with { Ctrl = OmmlWriter.CtrlFor(props), Slots = [.. s.Slots.Select(Walk)] },
            _ => n,
        })]);
        return q with { Lines = [.. q.Lines.Select(Walk)], Display = display, Justification = !display ? null : e.StartsWith("<m:oMathPara") ? q.Justification : MathJustification.Left };
    }

    public static MathTextProps Size(int halfPoints) => new() { Raw = $"<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/><w:sz w:val=\"{halfPoints}\"/><w:szCs w:val=\"{halfPoints}\"/></w:rPr>", Size = halfPoints / 2.0, Font = "Cambria Math" };

    /// <summary>Display equations first, then the ones in a line of text with an "I" on both sides.</summary>
    public static void Write(string path, IEnumerable<string> display, IEnumerable<string> inline, int halfPoints = 48)
    {
        var body = new StringBuilder();
        var props = Size(halfPoints);
        var n = 0;
        string Tag() => $"<w:r><w:rPr><w:sz w:val=\"12\"/></w:rPr><w:t>Q{n++}</w:t></w:r>";
        foreach (var e in display) body.Append("<w:p>").Append(Tag()).Append("</w:p><w:p>").Append(OmmlWriter.Write(Read(e, true, props))).Append("</w:p>");
        var letter = $"<w:r><w:rPr><w:sz w:val=\"{halfPoints}\"/></w:rPr><w:t>I</w:t></w:r>";
        foreach (var e in inline) body.Append("<w:p>").Append(Tag()).Append(letter).Append(OmmlWriter.Write(Read(e, false, props))).Append(letter).Append("</w:p>");
        File.Delete(path);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Part(string name, string xml)
        {
            using var w = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + xml);
        }
        const string Ns = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";
        Part("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
            + "<Override PartName=\"/word/settings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml\"/></Types>");
        Part("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Part("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
            + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings\" Target=\"settings.xml\"/></Relationships>");
        Part("word/styles.xml", $"<w:styles {Ns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"/><w:sz w:val=\"22\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>"
            + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>");
        Part("word/settings.xml", $"<w:settings {Ns}><w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat><m:mathPr><m:mathFont m:val=\"Cambria Math\"/><m:brkBin m:val=\"before\"/><m:brkBinSub m:val=\"--\"/><m:smallFrac m:val=\"0\"/><m:dispDef/><m:lMargin m:val=\"0\"/><m:rMargin m:val=\"0\"/><m:defJc m:val=\"centerGroup\"/><m:wrapIndent m:val=\"1440\"/><m:intLim m:val=\"subSup\"/><m:naryLim m:val=\"undOvr\"/></m:mathPr></w:settings>");
        Part("word/document.xml", $"<w:document {Ns}><w:body>{body}<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"1134\" w:bottom=\"1134\" w:left=\"1134\" w:header=\"709\" w:footer=\"709\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
    }
}
