using System.Collections.Immutable;

namespace BetterNotepad.Office.Equations;

/// <summary>
/// One thing to insert: a structure with empty slots, a common expression or a ready equation. <see cref="Key"/> names it in the
/// app's texts (Polish and English), <see cref="Name"/> is the English default.
/// </summary>
public sealed class MathGalleryItem
{
    private readonly string _source;
    private MathRow? _content;

    internal MathGalleryItem(string key, string name, string source)
    {
        Key = "math." + key;
        Name = name;
        _source = source;
    }

    public string Key { get; }

    public string Name { get; }

    /// <summary>What <see cref="MathEditor.Insert"/> takes.</summary>
    public MathRow Content => _content ??= Build();

    /// <summary>As an m:oMath element (prefixes m: and w: undeclared).</summary>
    public string Omml => OmmlWriter.Write(Content);

    private MathRow Build()
    {
        var row = _source.StartsWith('<') ? OmmlReader.Read("<m:oMath>" + _source + "</m:oMath>").Lines[0] : LinearParser.Parse(_source);
        return Dressed(row);
    }

    /// <summary>Files get the text properties Word writes, also where the source here leaves them out.</summary>
    private static MathRow Dressed(MathRow row)
    {
        var ctrl = OmmlWriter.CtrlFor(MathTextProps.Default);
        return row.IsEmpty ? row : row.With([.. row.Items.Select(n => n switch
        {
            MathRun r when r.Props == MathTextProps.None => r with { Props = MathTextProps.Default },
            MathStructure s => s with { Ctrl = s.Ctrl ?? ctrl, Slots = [.. s.Slots.Select(Dressed)] },
            _ => n,
        })]);
    }
}

/// <summary>A captioned part of a gallery ("Common integrals").</summary>
public sealed record MathGalleryGroup(string Key, string Name, IReadOnlyList<MathGalleryItem> Items);

/// <summary>A drop-down of the ribbon: fractions, scripts, radicals… The first item of the first group stands on its button.</summary>
public sealed record MathGalleryCategory(string Key, string Name, IReadOnlyList<MathGalleryGroup> Groups);

/// <summary>Symbols that belong together; the tooltip of one is what can be typed for it ("\alpha").</summary>
public sealed record MathSymbolGroup(string Key, string Name, IReadOnlyList<string> Symbols)
{
    /// <summary>"\alpha" for "α", null for a character without a name.</summary>
    public static string? Command(string symbol) => MathSymbols.NameOf(symbol) is { } n ? "\\" + n : null;
}

/// <summary>What the equation tab of the ribbon offers, as data. Built when first used; nothing here is drawn.</summary>
public static class MathGallery
{
    private static ImmutableArray<MathGalleryCategory>? _structures;
    private static ImmutableArray<MathGalleryItem>? _equations;
    private static ImmutableArray<MathSymbolGroup>? _symbols;

    /// <summary>Fractions, scripts, radicals, integrals, large operators, brackets, functions, accents, limits, operators, matrices.</summary>
    public static ImmutableArray<MathGalleryCategory> Structures => _structures ??= BuildStructures();

    /// <summary>Whole equations to start from.</summary>
    public static ImmutableArray<MathGalleryItem> Equations => _equations ??= BuildEquations();

    public static ImmutableArray<MathSymbolGroup> Symbols => _symbols ??= BuildSymbols();

    /// <summary>Every key with its English text: the app's table has to have them all.</summary>
    public static IEnumerable<(string Key, string English)> Texts()
    {
        foreach (var c in Structures)
        {
            yield return (c.Key, c.Name);
            foreach (var g in c.Groups)
            {
                yield return (g.Key, g.Name);
                foreach (var i in g.Items) yield return (i.Key, i.Name);
            }
        }
        foreach (var e in Equations) yield return (e.Key, e.Name);
        foreach (var s in Symbols) yield return (s.Key, s.Name);
    }

    private static MathGalleryCategory Category(string key, string name, params MathGalleryGroup[] groups) => new("math." + key, name, groups);

    private static MathGalleryGroup Group(string key, string name, params MathGalleryItem[] items) => new("math." + key, name, items);

    private static MathGalleryItem Item(string key, string name, string source) => new(key, name, source);

    private static string Arrow(string c, bool above) =>
        $"<m:box><m:boxPr><m:opEmu m:val=\"1\"/></m:boxPr><m:e><m:groupChr><m:groupChrPr><m:chr m:val=\"{c}\"/>{(above ? "<m:vertJc m:val=\"bot\"/>" : "<m:pos m:val=\"top\"/>")}</m:groupChrPr><m:e/></m:groupChr></m:e></m:box>";

    private static string Pre(string sub, string sup, string e) => $"<m:sPre><m:sub>{Run(sub)}</m:sub><m:sup>{Run(sup)}</m:sup><m:e>{Run(e)}</m:e></m:sPre>";

    /// <summary>Value and condition of every case in cells of their own, to click and tab through.</summary>
    private static string Cases(int rows) => "<m:d><m:dPr><m:begChr m:val=\"{\"/><m:endChr m:val=\"\"/></m:dPr><m:e><m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val=\"2\"/><m:mcJc m:val=\"left\"/></m:mcPr></m:mc></m:mcs></m:mPr>"
        + string.Concat(Enumerable.Repeat("<m:mr><m:e/><m:e/></m:mr>", rows)) + "</m:m></m:e></m:d>";

    private static string Run(string t) => t.Length == 0 ? "" : $"<m:r><m:t>{t}</m:t></m:r>";

    private static ImmutableArray<MathGalleryCategory> BuildStructures() =>
    [
        Category("frac", "Fraction",
            Group("frac.group", "Fractions",
                Item("frac.stacked", "Stacked fraction", "()/()"),
                Item("frac.skewed", "Skewed fraction", "()⁄()"),
                Item("frac.linear", "Linear fraction", "()∕()"),
                Item("frac.small", "Small fraction", "<m:box><m:e><m:argPr><m:argSz m:val=\"-1\"/></m:argPr><m:f><m:num/><m:den/></m:f></m:e></m:box>")),
            Group("frac.common", "Common fractions",
                Item("frac.dydx", "Differential", "dy/dx"),
                Item("frac.delta", "Difference quotient", "Δy/Δx"),
                Item("frac.partial", "Partial derivative", "∂y/∂x"),
                Item("frac.variation", "Variation", "δy/δx"),
                Item("frac.pihalf", "Pi over two", "π/2"))),
        Category("script", "Script",
            Group("script.group", "Subscripts and superscripts",
                Item("script.sup", "Superscript", "〖〗^()"),
                Item("script.sub", "Subscript", "〖〗_()"),
                Item("script.subsup", "Subscript and superscript", "〖〗_()^()"),
                Item("script.pre", "Scripts on the left", Pre("", "", ""))),
            Group("script.common", "Common subscripts and superscripts",
                Item("script.square", "x squared", "x^2"),
                Item("script.nested", "x with y squared below", "x_(y^2)"),
                Item("script.wave", "Wave", "e^(-iωt)"),
                Item("script.isotope", "Y with both scripts on the left", Pre("1", "n", "Y")))),
        Category("rad", "Radical",
            Group("rad.group", "Radicals",
                Item("rad.sqrt", "Square root", "√()"),
                Item("rad.degree", "Root with a degree", "√(&)"),
                Item("rad.two", "Square root with a degree", "√(2&)"),
                Item("rad.cube", "Cube root", "√(3&)")),
            Group("rad.common", "Common radicals",
                Item("rad.quadratic", "Solution of the quadratic equation", "(-b±√(b^2-4ac))/2a"),
                Item("rad.hypotenuse", "Hypotenuse", "√(a^2+b^2)"))),
        Category("int", "Integral",
            Group("int.group", "Integrals",
                Item("int.simple", "Integral", "∫▒〖〗"),
                Item("int.limits", "Integral with limits beside", "∫_()^()▒〖〗"),
                Item("int.stacked", "Integral with limits above and below", "∫┬()┴()▒〖〗"),
                Item("int.double", "Double integral", "∬▒〖〗"),
                Item("int.doublelimits", "Double integral with limits beside", "∬_()^()▒〖〗"),
                Item("int.doublestacked", "Double integral with limits above and below", "∬┬()┴()▒〖〗"),
                Item("int.triple", "Triple integral", "∭▒〖〗"),
                Item("int.triplelimits", "Triple integral with limits beside", "∭_()^()▒〖〗"),
                Item("int.triplestacked", "Triple integral with limits above and below", "∭┬()┴()▒〖〗")),
            Group("int.contour", "Contour integrals",
                Item("int.oint", "Contour integral", "∮▒〖〗"),
                Item("int.ointlimits", "Contour integral with limits beside", "∮_()^()▒〖〗"),
                Item("int.surface", "Surface integral", "∯▒〖〗"),
                Item("int.surfacelimits", "Surface integral with limits beside", "∯_()^()▒〖〗"),
                Item("int.volume", "Volume integral", "∰▒〖〗"),
                Item("int.volumelimits", "Volume integral with limits beside", "∰_()^()▒〖〗")),
            Group("int.diff", "Differentials",
                Item("int.dx", "Differential x", "dx"),
                Item("int.dy", "Differential y", "dy"),
                Item("int.dtheta", "Differential theta", "dθ"))),
        Category("nary", "Large operator",
            Group("nary.sums", "Sums",
                Item("nary.sum", "Sum", "∑▒〖〗"),
                Item("nary.sumlimits", "Sum with limits", "∑_()^()▒〖〗"),
                Item("nary.sumside", "Sum with limits beside", "<m:nary><m:naryPr><m:chr m:val=\"∑\"/><m:limLoc m:val=\"subSup\"/></m:naryPr><m:sub/><m:sup/><m:e/></m:nary>"),
                Item("nary.sumlower", "Sum with a lower limit", "∑_()▒〖〗")),
            Group("nary.products", "Products and coproducts",
                Item("nary.prod", "Product", "∏▒〖〗"),
                Item("nary.prodlimits", "Product with limits", "∏_()^()▒〖〗"),
                Item("nary.prodlower", "Product with a lower limit", "∏_()▒〖〗"),
                Item("nary.coprod", "Coproduct", "∐▒〖〗"),
                Item("nary.coprodlimits", "Coproduct with limits", "∐_()^()▒〖〗")),
            Group("nary.sets", "Unions and intersections",
                Item("nary.union", "Union", "⋃▒〖〗"),
                Item("nary.unionlimits", "Union with limits", "⋃_()^()▒〖〗"),
                Item("nary.unionlower", "Union with a lower limit", "⋃_()▒〖〗"),
                Item("nary.inter", "Intersection", "⋂▒〖〗"),
                Item("nary.interlimits", "Intersection with limits", "⋂_()^()▒〖〗"),
                Item("nary.interlower", "Intersection with a lower limit", "⋂_()▒〖〗")),
            Group("nary.other", "Other large operators",
                Item("nary.or", "Disjunction with limits", "⋁_()^()▒〖〗"),
                Item("nary.and", "Conjunction with limits", "⋀_()^()▒〖〗")),
            Group("nary.common", "Common large operators",
                Item("nary.sumbinomial", "Sum of binomial coefficients", "∑_k▒(n¦k)"),
                Item("nary.sumzero", "Sum from zero to n", "∑_(i=0)^n▒〖〗"),
                Item("nary.prodone", "Product from one to n", "∏_(k=1)^n▒A_k"),
                Item("nary.unionone", "Union of intersections", "⋃_(n=1)^m▒(X_n∩Y_n)"))),
        Category("bracket", "Bracket",
            Group("bracket.group", "Brackets",
                Item("bracket.round", "Parentheses", "()"),
                Item("bracket.square", "Square brackets", "[]"),
                Item("bracket.curly", "Braces", "{}"),
                Item("bracket.angle", "Angle brackets", "⟨⟩"),
                Item("bracket.floor", "Floor", "⌊⌋"),
                Item("bracket.ceil", "Ceiling", "⌈⌉"),
                Item("bracket.abs", "Absolute value", "├|┤|"),
                Item("bracket.norm", "Norm", "├‖┤‖"),
                Item("bracket.white", "Double square brackets", "⟦⟧")),
            Group("bracket.separated", "Brackets with separators",
                Item("bracket.roundbar", "Parentheses with a separator", "(│)"),
                Item("bracket.curlybar", "Braces with a separator", "{│}"),
                Item("bracket.braket", "Angle brackets with a separator", "⟨│⟩"),
                Item("bracket.braket3", "Angle brackets with two separators", "⟨││⟩")),
            Group("bracket.single", "Single brackets",
                Item("bracket.left", "Left parenthesis", "├(┤"),
                Item("bracket.right", "Right parenthesis", "├┤)"),
                Item("bracket.leftsquare", "Left square bracket", "├[┤"),
                Item("bracket.rightsquare", "Right square bracket", "├┤]"),
                Item("bracket.leftcurly", "Left brace", "├{┤"),
                Item("bracket.rightcurly", "Right brace", "├┤}"),
                Item("bracket.leftbar", "Left bar", "├|┤"),
                Item("bracket.rightbar", "Right bar", "├┤|")),
            Group("bracket.stacks", "Cases and stacks",
                Item("bracket.cases2", "Cases (two conditions)", Cases(2)),
                Item("bracket.cases3", "Cases (three conditions)", Cases(3)),
                Item("bracket.system2", "System of two equations", "{█(@)┤"),
                Item("bracket.system3", "System of three equations", "{█(@@)┤"),
                Item("bracket.stack", "Stack", "()¦()"),
                Item("bracket.binomial", "Binomial coefficient", "()⒞()")),
            Group("bracket.common", "Common brackets",
                Item("bracket.piecewise", "Function given by cases", "f(x)={█(-x,&x<0@x,&x≥0)┤"),
                Item("bracket.nk", "n over k", "(n¦k)"),
                Item("bracket.nkangle", "n over k in angle brackets", "⟨n¦k⟩"))),
        Category("func", "Function",
            Group("func.trig", "Trigonometric functions", Functions("func", ("sin", "Sine"), ("cos", "Cosine"), ("tan", "Tangent"), ("csc", "Cosecant"), ("sec", "Secant"), ("cot", "Cotangent"))),
            Group("func.inverse", "Inverse functions", Functions("func.inv", "^(-1)", ("sin", "Inverse sine"), ("cos", "Inverse cosine"), ("tan", "Inverse tangent"), ("csc", "Inverse cosecant"), ("sec", "Inverse secant"), ("cot", "Inverse cotangent"))),
            Group("func.hyperbolic", "Hyperbolic functions", Functions("func", ("sinh", "Hyperbolic sine"), ("cosh", "Hyperbolic cosine"), ("tanh", "Hyperbolic tangent"), ("csch", "Hyperbolic cosecant"), ("sech", "Hyperbolic secant"), ("coth", "Hyperbolic cotangent"))),
            Group("func.common", "Common functions",
                Item("func.sintheta", "Sine theta", "sin θ"),
                Item("func.cos2x", "Cosine 2x", "cos 2x"),
                Item("func.tanformula", "Tangent as a quotient", "tan θ=(sin θ)/(cos θ)"))),
        Category("accent", "Accent",
            Group("accent.group", "Accents",
                Item("accent.hat", "Hat", "()\u0302"), Item("accent.tilde", "Tilde", "()\u0303"), Item("accent.bar", "Bar", "()\u0305"), Item("accent.vec", "Vector arrow", "()\u20D7"), Item("accent.dot", "Dot", "()\u0307"),
                Item("accent.ddot", "Two dots", "()\u0308"), Item("accent.dddot", "Three dots", "()\u20DB"), Item("accent.check", "Check", "()\u030C"), Item("accent.acute", "Acute", "()\u0301"), Item("accent.grave", "Grave", "()\u0300"),
                Item("accent.breve", "Breve", "()\u0306"), Item("accent.dbar", "Double bar", "()\u033F"), Item("accent.leftvec", "Arrow to the left", "()\u20D6"), Item("accent.bothvec", "Arrow to both sides", "()\u20E1"),
                Item("accent.harpoon", "Harpoon to the right", "()\u20D1"), Item("accent.leftharpoon", "Harpoon to the left", "()\u20D0")),
            Group("accent.braces", "Lines and braces",
                Item("accent.overbar", "Line above", "¯()"), Item("accent.underbar", "Line below", "▁()"), Item("accent.overbrace", "Brace above", "⏞()"), Item("accent.underbrace", "Brace below", "⏟()"),
                Item("accent.overbracetext", "Brace above with text", "⏞()^()"), Item("accent.underbracetext", "Brace below with text", "⏟()_()")),
            Group("accent.boxes", "Frames",
                Item("accent.box", "Framed formula", "▭()"),
                Item("accent.strike", "Struck out", "<m:borderBox><m:borderBoxPr><m:hideTop m:val=\"1\"/><m:hideBot m:val=\"1\"/><m:hideLeft m:val=\"1\"/><m:hideRight m:val=\"1\"/><m:strikeBLTR m:val=\"1\"/></m:borderBoxPr><m:e/></m:borderBox>"),
                Item("accent.boxexample", "Framed equation", "▭(a^2=b^2+c^2 )")),
            Group("accent.common", "Common accents",
                Item("accent.mean", "A with a bar", "¯A"), Item("accent.segment", "ABC with a bar", "¯(ABC)"), Item("accent.xor", "x xor y with a bar", "¯(x⊕y)"))),
        Category("limit", "Limit and logarithm",
            Group("limit.group", "Limits and logarithms",
                Item("limit.lim", "Limit", "lim┬()⁡〖〗"), Item("limit.log", "Logarithm with a base", "log_()⁡〖〗"), Item("limit.logplain", "Logarithm", "log⁡〖〗"), Item("limit.ln", "Natural logarithm", "ln⁡〖〗"),
                Item("limit.max", "Maximum", "max┬()⁡〖〗"), Item("limit.min", "Minimum", "min┬()⁡〖〗")),
            Group("limit.common", "Common limits",
                Item("limit.e", "Limit that gives e", "lim┬(n→∞)⁡(1+1/n)^n"), Item("limit.maxexample", "Maximum on an interval", "max┬(0≤x≤1)⁡〖xe^(-x^2)〗"))),
        Category("oper", "Operator",
            Group("oper.group", "Operators",
                Item("oper.colon", "Equals by definition (colon)", "≔"), Item("oper.def", "Equals by definition", "≝"), Item("oper.delta", "Equals by definition (delta)", "≜"), Item("oper.measured", "Measured by", "≞"),
                Item("oper.pluseq", "Plus equals", "+="), Item("oper.minuseq", "Minus equals", "-=")),
            Group("oper.arrows", "Arrows with text",
                Item("oper.righttop", "Arrow to the right with text above", Arrow("→", true)), Item("oper.rightbottom", "Arrow to the right with text below", Arrow("→", false)),
                Item("oper.lefttop", "Arrow to the left with text above", Arrow("←", true)), Item("oper.leftbottom", "Arrow to the left with text below", Arrow("←", false)),
                Item("oper.dright", "Double arrow to the right with text", Arrow("⇒", true)), Item("oper.dleft", "Double arrow to the left with text", Arrow("⇐", true)),
                Item("oper.both", "Arrow to both sides with text", Arrow("↔", true)), Item("oper.dboth", "Double arrow to both sides with text", Arrow("⇔", true)))),
        Category("matrix", "Matrix",
            Group("matrix.group", "Empty matrices",
                Item("matrix.1x2", "Matrix 1 × 2", "■(&)"), Item("matrix.2x1", "Matrix 2 × 1", "■(@)"), Item("matrix.1x3", "Matrix 1 × 3", "■(&&)"), Item("matrix.3x1", "Matrix 3 × 1", "■(@@)"),
                Item("matrix.2x2", "Matrix 2 × 2", "■(&@&)"), Item("matrix.2x3", "Matrix 2 × 3", "■(&&@&&)"), Item("matrix.3x2", "Matrix 3 × 2", "■(&@&@&)"), Item("matrix.3x3", "Matrix 3 × 3", "■(&&@&&@&&)")),
            Group("matrix.brackets", "Matrices in brackets",
                Item("matrix.round", "Matrix in parentheses", "(■(&@&))"), Item("matrix.square", "Matrix in square brackets", "[■(&@&)]"), Item("matrix.det", "Determinant", "├|■(&@&)┤|"), Item("matrix.norm", "Matrix in double bars", "├‖■(&@&)┤‖"),
                Item("matrix.round3", "3 × 3 matrix in parentheses", "(■(&&@&&@&&))"), Item("matrix.square3", "3 × 3 matrix in square brackets", "[■(&&@&&@&&)]")),
            Group("matrix.identity", "Identity matrices",
                Item("matrix.id2", "Identity matrix 2 × 2", "■(1&0@0&1)"), Item("matrix.id3", "Identity matrix 3 × 3", "■(1&0&0@0&1&0@0&0&1)")),
            Group("matrix.dots", "Dots",
                Item("matrix.cdots", "Dots in the middle", "⋯"), Item("matrix.ldots", "Dots on the line", "…"), Item("matrix.vdots", "Dots down", "⋮"), Item("matrix.ddots", "Dots aslant", "⋱")),
            Group("matrix.sparse", "Matrices with dots",
                Item("matrix.sparseround", "General matrix in parentheses", "(■(&⋯&@⋮&⋱&⋮@&⋯&))"), Item("matrix.sparsesquare", "General matrix in square brackets", "[■(&⋯&@⋮&⋱&⋮@&⋯&)]"))),
    ];

    private static MathGalleryItem[] Functions(string key, params (string Name, string English)[] functions) => Functions(key, "", functions);

    private static MathGalleryItem[] Functions(string key, string script, params (string Name, string English)[] functions) =>
        [.. functions.Select(f => Item($"{key}.{f.Name}", f.English, $"{f.Name}{script}⁡〖〗"))];

    private static ImmutableArray<MathGalleryItem> BuildEquations() =>
    [
        Item("eq.quadratic", "Quadratic formula", "x=(-b±√(b^2-4ac))/2a"),
        Item("eq.pythagoras", "Pythagorean theorem", "a^2+b^2=c^2"),
        Item("eq.circle", "Area of a circle", "A=πr^2"),
        Item("eq.binomial", "Binomial theorem", "(x+a)^n=∑_(k=0)^n▒〖(n¦k)x^k a^(n-k)〗"),
        Item("eq.power", "Expansion of a power", "(1+x)^n=1+nx/1!+(n(n-1)x^2)/2!+⋯"),
        Item("eq.fourier", "Fourier series", "f(x)=a_0+∑_(n=1)^∞▒(a_n cos⁡〖nπx/L〗+b_n sin⁡〖nπx/L〗)"),
        Item("eq.taylor", "Taylor series", "e^x=1+x/1!+x^2/2!+x^3/3!+⋯"),
        Item("eq.trig1", "Sum of sines", "sin⁡α±sin⁡β=2 sin⁡〖1/2 (α±β)〗 cos⁡〖1/2 (α∓β)〗"),
        Item("eq.trig2", "Sum of cosines", "cos⁡α+cos⁡β=2 cos⁡〖1/2 (α+β)〗 cos⁡〖1/2 (α-β)〗"),
        Item("eq.gauss", "Gaussian integral", "∫_(-∞)^∞▒〖e^(-x^2) dx〗=√π"),
        Item("eq.derivative", "Definition of the derivative", "f′(x)=lim┬(h→0)⁡〖(f(x+h)-f(x))/h〗"),
        Item("eq.normal", "Normal distribution", "f(x)=1/(σ√2π) e^(-(x-μ)^2/(2σ^2))"),
        Item("eq.euler", "Euler's identity", "e^iπ+1=0"),
    ];

    private static MathSymbolGroup Symbol(string key, string name, string symbols) => new("math.sym." + key, name, [.. symbols.EnumerateRunes().Where(r => r.Value != ' ').Select(r => r.ToString())]);

    private static ImmutableArray<MathSymbolGroup> BuildSymbols() =>
    [
        Symbol("basic", "Basic math", "±∞=≠~×÷!∝<≪>≫≤≥∓≅≈≡∀∁∂√∛∜∪∩∅%°℉℃∆∇∃∄∈∋←↑→↓↔∴+−¬αβγδεϵθϑμπρστφω∗∙⋮⋯⋰⋱ℵℶ∎"),
        Symbol("greek", "Greek letters", "αβγδεϵζηθϑικλμνξοπϖρϱσςτυφϕχψωΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ"),
        Symbol("letters", "Letter-like symbols", "∀∁ℂ∂ðℇϜℊℋℌℍℎℏıȷϰℐℑℒℓℕ℘ℙℚℛℜℝℤ℧Åℬℰ∃∄ℱℳℴℵℶℷℸ"),
        Symbol("binary", "Binary operators", "+−÷×±∓∝∕∗∘∙⋅∩∪⊎⊓⊔∧∨⊕⊖⊗⊘⊙∔∸⋄⋆⋇⋉⋊⋋⋌⋎⋏⋒⋓≀⊺⊻⊼⊞⊟⊠⊡"),
        Symbol("relations", "Relations", "=≠<>≤≥≮≯≰≱≡∼≃≈≅≢≄≉≇∝≪≫∈∋∉⊂⊃⊆⊇⊊⊋⊏⊐⊑⊒≺≻≼≽∥⊥⊢⊣⊨⋈≍≐≑≒≓≔≕≜≝≟∴∵∷∶"),
        Symbol("large", "Large operators", "∑∫∬∭∮∯∰∱∲∳∏∐⋂⋃⋀⋁⨀⨁⨂⨃⨄⨆"),
        Symbol("arrows", "Arrows", "←→↑↓↔↕⇐⇒⇑⇓⇔⇕⟵⟶⟷⟸⟹⟺↗↖↘↙↚↛↮⇍⇏⇎↦⟼↩↪↼↽⇀⇁↿↾⇃⇂⇋⇌⇇⇉⇈⇊⇆⇄↫↬↢↣↰↱↲↳⇚⇛↞↠↶↷↺↻⊸↭↜↝⇜⇝"),
        Symbol("negated", "Negated relations", "≠≮≯≰≱≢≁≄≉≇≨≩⋦⋧⋨⋩⊀⊁⋠⋡⊄⊅⊈⊉⊊⊋⋢⋣⋪⋫⋬⋭∤∦⊬⊭⊮⊯∉∌∄"),
        Symbol("geometry", "Geometry", "∟∠∡∢⊾⊿⊥∤∥∦∶∷∴∵∎△□◇○▷◁"),
        Symbol("alphabets", "Script, fraktur and double-struck letters", "𝒜ℬ𝒞𝒟ℰℱ𝒢ℋℐ𝒥𝒦ℒℳ𝒩𝒪𝒫𝒬ℛ𝒮𝒯𝒰𝒱𝒲𝒳𝒴𝒵𝔄𝔅ℭ𝔇𝔈𝔉𝔊ℌℑ𝔍𝔎𝔏𝔐𝔑𝔒𝔓𝔔ℜ𝔖𝔗𝔘𝔙𝔚𝔛𝔜ℨ𝔸𝔹ℂ𝔻𝔼𝔽𝔾ℍ𝕀𝕁𝕂𝕃𝕄ℕ𝕆ℙℚℝ𝕊𝕋𝕌𝕍𝕎𝕏𝕐ℤ"),
    ];
}
