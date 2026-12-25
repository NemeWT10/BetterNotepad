using System.Globalization;

namespace BetterNotepad.Office.Equations;

/// <summary>What a character does in an equation: decides the space around it, where lines break and how typed text is built up.</summary>
public enum MathClass { Ordinary, Operator, Binary, Relation, Open, Close, Punctuation, Inner, Space, Fence, Mark }

/// <summary>The characters of mathematics: their classes, their names after a backslash (Word's and LaTeX's), function names.</summary>
public static class MathSymbols
{
    // ───────────── classes ─────────────

    public static MathClass ClassOf(int c)
    {
        switch (c)
        {
            case '+' or '-' or 0x2212 or '*' or 0xB1 or 0xB7 or 0xD7 or 0xF7 or 0x2022 or 0x2020 or 0x2021: return MathClass.Binary;
            case '=' or '<' or '>' or >= 0x2208 and <= 0x220D: return MathClass.Relation;
            case ',' or ';' or ':' or '.': return MathClass.Punctuation;
            case 0x2026 or 0x22EF: return MathClass.Inner;
            case '(' or '[' or '{' or 0x27E8 or 0x2308 or 0x230A or 0x27E6 or 0x3016 or 0x2329 or 0x27EA or 0x251C or 0x27EC: return MathClass.Open;
            case ')' or ']' or '}' or 0x27E9 or 0x2309 or 0x230B or 0x27E7 or 0x3017 or 0x232A or 0x27EB or 0x2524 or 0x27ED: return MathClass.Close;
            case '|' or 0x2016: return MathClass.Fence;
            case ' ' or 0xA0 or >= 0x2000 and <= 0x200B or 0x202F or 0x205F or >= 0x2061 and <= 0x2064 or 0x3000 or '\n' or '\t': return MathClass.Space;
            case 0x220F or 0x2210 or 0x2211 or >= 0x222B and <= 0x2233 or >= 0x22C0 and <= 0x22C3 or >= 0x2A00 and <= 0x2A21: return MathClass.Operator;
            // arrows are relations
            case >= 0x2190 and <= 0x21FF or >= 0x27F0 and <= 0x27FF or >= 0x2900 and <= 0x297F: return MathClass.Relation;
            // ∓ ∔ ∕ ∖ ∗ ∘ ∙ ∧ ∨ ∩ ∪ ∸ ≀, ⊌ ⊍ ⊎ ⊓ ⊔ ⊕…⊡, ⊺…⊽ ⋄…⋇ ⋉…⋌ ⋎ ⋏ ⋒ ⋓, triangles, ⨢…⩘
            case >= 0x2213 and <= 0x2219 or >= 0x2227 and <= 0x222A or 0x2238 or 0x2240 or >= 0x228C and <= 0x228E or >= 0x2293 and <= 0x22A1 or >= 0x22BA and <= 0x22BD or >= 0x22C4 and <= 0x22C7
                or >= 0x22C9 and <= 0x22CC or 0x22CE or 0x22CF or 0x22D2 or 0x22D3 or 0x25B3 or 0x25B7 or 0x25BD or 0x25C1 or >= 0x2A22 and <= 0x2A58:
                return MathClass.Binary;
            case 0x221D or >= 0x2223 and <= 0x2226 or >= 0x2234 and <= 0x2237 or >= 0x2239 and <= 0x228B or >= 0x228F and <= 0x2292 or 0x22A2 or 0x22A3 or 0x22A5 or >= 0x22A6 and <= 0x22B8 or 0x22C8 or 0x22CD
                or 0x22D0 or 0x22D1 or >= 0x22D4 and <= 0x22ED or >= 0x22F2 and <= 0x22FF or 0x27C2 or >= 0x2A59 and <= 0x2AFF:
                return MathClass.Relation;
        }
        return MathLetters.IsCombining(c) ? MathClass.Mark : MathClass.Ordinary;
    }

    /// <summary>The symbols that take limits and an operand (m:nary).</summary>
    public static bool IsNary(int c) => ClassOf(c) == MathClass.Operator;

    public static bool IsIntegral(int c) => c is >= 0x222B and <= 0x2233 or >= 0x2A0B and <= 0x2A1C;

    /// <summary>The bracket that closes an opening one, '\0' for everything else.</summary>
    public static char Closing(char open) => open switch
    {
        '(' => ')', '[' => ']', '{' => '}', '⟨' => '⟩', '⌈' => '⌉', '⌊' => '⌋', '⟦' => '⟧', '〖' => '〗', '├' => '┤', '⟪' => '⟫', _ => '\0',
    };

    public static bool IsClosing(char c) => c is ')' or ']' or '}' or '⟩' or '⌉' or '⌋' or '⟧' or '〗' or '┤' or '⟫';

    // ───────────── functions ─────────────

    private static readonly HashSet<string> Functions = new(StringComparer.Ordinal)
    {
        "sin", "cos", "tan", "cot", "sec", "csc", "asin", "acos", "atan", "acot", "asec", "acsc", "arcsin", "arccos", "arctan", "arccot", "arcsec", "arccsc", "sinh", "cosh", "tanh", "coth",
        "sech", "csch", "asinh", "acosh", "atanh", "acoth", "asech", "acsch", "arcsinh", "arccosh", "arctanh", "arccoth", "arcsech", "arccsch", "arsinh", "arcosh", "artanh", "arcoth", "exp", "log",
        "ln", "lg", "lb", "lim", "limsup", "liminf", "max", "min", "sup", "inf", "arg", "argmax", "argmin", "det", "dim", "gcd", "lcm", "hom", "ker", "mod", "Pr", "deg", "erf", "erfc", "erfi",
        "sgn", "rank", "tr", "Re", "Im", "span", "diag", "proj", "div", "rot", "grad", "curl", "tg", "ctg", "arctg", "arcctg", "sh", "ch", "th", "cth", "tgh", "ctgh", "NWD", "NWW",
    };

    /// <summary>Names written upright with an argument after them; the Polish ones (tg, ctg, arctg…) included.</summary>
    public static bool IsFunction(ReadOnlySpan<char> name) => Functions.GetAlternateLookup<ReadOnlySpan<char>>().Contains(name);

    /// <summary>Functions whose "_" is a limit under the name.</summary>
    public static bool TakesLimit(string name) => name is "lim" or "limsup" or "liminf" or "max" or "min" or "sup" or "inf" or "argmax" or "argmin" or "det" or "gcd" or "Pr";

    // ───────────── names ─────────────

    /// <summary>Names after "\" as in Word's Math AutoCorrect plus the LaTeX names of the same symbols: name, symbol, name, symbol…</summary>
    private const string NamesText = """
        alpha α beta β gamma γ delta δ epsilon ϵ varepsilon ε zeta ζ eta η theta θ vartheta ϑ iota ι kappa κ varkappa ϰ lambda λ mu μ nu ν xi ξ o ο omicron ο pi π varpi ϖ rho ρ varrho ϱ sigma σ
        varsigma ς tau τ upsilon υ phi ϕ varphi φ chi χ psi ψ omega ω Alpha Α Beta Β Gamma Γ Delta Δ Epsilon Ε Zeta Ζ Eta Η Theta Θ Iota Ι Kappa Κ Lambda Λ Mu Μ Nu Ν Xi Ξ O Ο Pi Π Rho Ρ
        Sigma Σ Tau Τ Upsilon Υ Phi Φ Chi Χ Psi Ψ Omega Ω
        above ┴ below ┬ prime ′ pprime ″ ppprime ‴ pppprime ⁗
        aleph ℵ beth ℶ gimel ℷ daleth ℸ bet ℶ gimmel ℷ dalet ℸ ell ℓ hbar ℏ hslash ℏ Im ℑ Re ℜ wp ℘ partial ∂ nabla ∇ infty ∞ emptyset ∅ varnothing ∅ forall ∀ exists ∃ nexists ∄ neg ¬ lnot ¬
        angle ∠ measuredangle ∡ angmsd ∡ sphericalangle ∢ rightangle ∟ rtriangle ⊿ bot ⊥ perp ⊥ top ⊤ degree ° degf ℉ degc ℃ dagger † ddagger ‡ dag † ddag ‡ ldots … dots … cdots ⋯ vdots ⋮
        ddots ⋱ rddots ⋰ dotsb ⋯ dotsc … square □ box □ rect ▭ Box □ blacksquare ■ triangle △ Diamond ◇ diamond ⋄ bigstar ★ star ⋆ ast ∗ clubsuit ♣ diamondsuit ♢ heartsuit ♡ spadesuit ♠
        flat ♭ natural ♮ sharp ♯ backslash \ complement ∁ qed ∎ Finv Ⅎ eth ð imath ı jmath ȷ inc ∆ increment ∆
        pm ± mp ∓ times × div ÷ cdot ⋅ bullet ∙ circ ∘ oplus ⊕ ominus ⊖ otimes ⊗ oslash ⊘ odot ⊙ wedge ∧ vee ∨ land ∧ lor ∨ cap ∩ cup ∪ sqcap ⊓ sqcup ⊔ uplus ⊎ amalg ∐ setminus ∖ wr ≀
        dotminus ∸ divideontimes ⋇ ltimes ⋉ rtimes ⋊ bowtie ⋈ Join ⋈ Cap ⋒ Cup ⋓ curlywedge ⋏ curlyvee ⋎ dotplus ∔ hadamard ∘
        le ≤ leq ≤ ge ≥ geq ≥ ne ≠ neq ≠ ll ≪ gg ≫ lll ⋘ ggg ⋙ approx ≈ approxeq ≊ sim ∼ simeq ≃ cong ≅ equiv ≡ propto ∝ asymp ≍ doteq ≐ Doteq ≑ defeq ≝ Deltaeq ≜ triangleq ≜ coloneqq ≔
        coloneq ≔ eqcolon ≕ prec ≺ succ ≻ preceq ≼ succeq ≽ precsim ≾ succsim ≿ parallel ∥ nparallel ∦ mid ∣ nmid ∤ models ⊨ vDash ⊨ vdash ⊢ dashv ⊣ Vdash ⊩ therefore ∴ because ∵ ratio ∶
        Colon ∷ leqslant ⩽ geqslant ⩾ lesssim ≲ gtrsim ≳ lessgtr ≶ gtrless ≷ eqsim ≂ between ≬ smile ⌣ frown ⌢
        in ∈ notin ∉ ni ∋ owns ∋ contain ∋ subset ⊂ supset ⊃ subseteq ⊆ superseteq ⊇ supseteq ⊇ subsetneq ⊊ supsetneq ⊋ nsubseteq ⊈ nsupseteq ⊉ nsub ⊄ nsup ⊅ sqsubseteq ⊑ sqsuperseteq ⊒
        sqsupseteq ⊒ sqsubset ⊏ sqsupset ⊐ Subset ⋐ Supset ⋑
        to → rightarrow → gets ← leftarrow ← leftrightarrow ↔ uparrow ↑ downarrow ↓ updownarrow ↕ Rightarrow ⇒ Leftarrow ⇐ Leftrightarrow ⇔ iff ⟺ implies ⟹ impliedby ⟸ Uparrow ⇑ Downarrow ⇓
        Updownarrow ⇕ mapsto ↦ hookrightarrow ↪ hookleftarrow ↩ longrightarrow ⟶ longleftarrow ⟵ longleftrightarrow ⟷ Longrightarrow ⟹ Longleftarrow ⟸ Longleftrightarrow ⟺ nearrow ↗ searrow ↘
        swarrow ↙ nwarrow ↖ rightharpoonup ⇀ rightharpoondown ⇁ leftharpoonup ↼ leftharpoondown ↽ leftrightharpoons ⇋ rightleftharpoons ⇌ rlhar ⇌ lrhar ⇋ leadsto ↝ longmapsto ⟼
        rightleftarrows ⇄ leftrightarrows ⇆
        sum ∑ prod ∏ coprod ∐ int ∫ iint ∬ iiint ∭ iiiint ⨌ oint ∮ oiint ∯ oiiint ∰ cwint ∱ aoint ∳ coint ∲ bigcup ⋃ bigcap ⋂ bigvee ⋁ bigwedge ⋀ bigoplus ⨁ bigotimes ⨂ bigodot ⨀ biguplus ⨄
        bigsqcup ⨆ bigudot ⨃
        sqrt √ surd √ cbrt ∛ qdrt ∜ matrix ■ pmatrix ⒨ bmatrix ⓢ Bmatrix Ⓢ vmatrix ⒱ Vmatrix ⒩ eqarray █ cases Ⓒ atop ¦ choose ⒞ of ▒ naryand ▒ over / sdiv ⁄ sdivide ⁄ ldiv ∕ ldivide ∕ ndiv ⊘
        boxed ▭ phantom ⟡ hphantom ⬄ vphantom ⇳ smash ⬍ asmash ⬆ dsmash ⬇ hsmash ⬌
        overbar ¯ underbar ▁ overbrace ⏞ underbrace ⏟ overparen ⏜ underparen ⏝ overbracket ⎴ underbracket ⎵ overshell ⏠ undershell ⏡
        langle ⟨ rangle ⟩ bra ⟨ ket ⟩ lceil ⌈ rceil ⌉ lfloor ⌊ rfloor ⌋ lbrace { rbrace } lbrack [ rbrack ] lBrack ⟦ Lbrack ⟦ rBrack ⟧ Rbrack ⟧ norm ‖ Vert ‖ vert | lvert | rvert | lVert ‖
        rVert ‖ vbar │ open ├ close ┤ begin 〖 end 〗 lmoust ⎰ rmoust ⎱ dd ⅆ Dd ⅅ ee ⅇ ii ⅈ jj ⅉ
        """;

    /// <summary>Spaces and marks: invisible in the table above.</summary>
    private static readonly (string Name, string Text)[] Invisible =
    [
        ("quad", "\u2003"), ("qquad", "\u2003\u2003"), ("enspace", "\u2002"), ("emsp", "\u2003"), ("ensp", "\u2002"), ("thinsp", "\u2006"), ("medsp", "\u205F"), ("thicksp", "\u2005"), ("vthicksp", "\u2004"),
        ("hairsp", "\u200A"), ("numsp", "\u2007"), ("zwsp", "\u200B"), ("zwnj", "\u200C"), ("nbsp", "\u00A0"), ("funcapply", "\u2061"),
        ("acute", "\u0301"), ("grave", "\u0300"), ("hat", "\u0302"), ("check", "\u030C"), ("breve", "\u0306"), ("tilde", "\u0303"), ("bar", "\u0305"), ("Bar", "\u033F"), ("dot", "\u0307"), ("ddot", "\u0308"),
        ("dddot", "\u20DB"), ("ddddot", "\u20DC"), ("vec", "\u20D7"), ("lvec", "\u20D6"), ("tvec", "\u20E1"), ("hvec", "\u20D1"), ("lhvec", "\u20D0"),
    ];

    private static readonly Dictionary<string, string> Names = Load();

    private static Dictionary<string, string> Load()
    {
        var words = NamesText.Split([' ', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        var d = new Dictionary<string, string>(700, StringComparer.Ordinal);
        for (var i = 0; i + 1 < words.Length; i += 2) d[words[i]] = words[i + 1];
        foreach (var (name, text) in Invisible) d[name] = text;
        for (var c = 'A'; c <= 'z'; c++)
        {
            if (!char.IsAsciiLetter(c)) continue;
            d.TryAdd("double" + c, Drawn(c, MathAlphabet.DoubleStruck));
            d.TryAdd("script" + c, Drawn(c, MathAlphabet.Script));
            d.TryAdd("fraktur" + c, Drawn(c, MathAlphabet.Fraktur));
        }
        return d;
    }

    private static string Drawn(char c, MathAlphabet a) => char.ConvertFromUtf32(MathLetters.Map(c, new MathRunStyle { Alphabet = a, Face = MathFace.Plain }));

    /// <summary>The symbol for a name without its backslash ("alpha" → "α"), null when there is none.</summary>
    public static string? Named(string name) => Names.GetValueOrDefault(name);

    /// <summary>All names with their symbols, for a list of suggestions.</summary>
    public static IReadOnlyDictionary<string, string> AllNames => Names;

    private static Dictionary<string, string>? _nameOf;

    /// <summary>The LaTeX name of a symbol, null when it has none.</summary>
    public static string? NameOf(string symbol)
    {
        if (_nameOf is null)
        {
            var d = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var (name, text) in Names) d.TryAdd(text, name);
            (string, string)[] preferred = [("→", "to"), ("⊥", "perp"), ("□", "square"), ("⇌", "rightleftharpoons"), ("⇋", "leftrightharpoons"), ("ο", "omicron"), ("ℏ", "hbar"), ("⟨", "langle"), ("⟩", "rangle"), ("‖", "Vert"), ("∐", "coprod")];
            foreach (var (text, name) in preferred) d[text] = name;
            _nameOf = d;
        }
        return _nameOf.GetValueOrDefault(symbol);
    }

    // ───────────── typed shortcuts ─────────────

    /// <summary>
    /// Two characters typed after each other that become one ("&lt;=" → "≤"). "&lt;-" is not among them: "x&lt;-1" is typed more
    /// often than an arrow to the left.
    /// </summary>
    public static string? Pair(char first, char second) => (first, second) switch
    {
        ('<', '=') => "≤", ('>', '=') => "≥", ('!', '=') => "≠", ('/', '=') => "≠", (':', '=') => "≔", ('=', '=') => "≡", ('~', '=') => "≅", ('~', '~') => "≈",
        ('-', '>') => "→", ('=', '>') => "⇒", ('≤', '>') => "⇔", ('+', '-') => "±", ('-', '+') => "∓", ('<', '<') => "≪", ('>', '>') => "≫", ('≪', '<') => "⋘", ('≫', '>') => "⋙",
        ('′', '\'') => "″", ('″', '\'') => "‴", ('‴', '\'') => "⁗",
        _ => null,
    };

    /// <summary>The relation with a stroke through it ("∈" → "∉"), null when there is no such character.</summary>
    public static string? Negated(char c)
    {
        var s = (c + "\u0338").Normalize(System.Text.NormalizationForm.FormC);
        return s.Length == 1 ? s : null;
    }

    /// <summary>Characters that hold an operand of "/", "^"… together: everything but operators, spaces, brackets and punctuation.</summary>
    internal static bool IsOperand(int c) => (ClassOf(c) is MathClass.Ordinary or MathClass.Inner or MathClass.Mark || c == '.') && c is not ('/' or '^' or '_' or '&' or '@' or '\\' or '"' or '~' or '#')
        && !IsBuildSymbol(c);

    /// <summary>Operators of the linear format that are not on a keyboard: never part of a finished equation.</summary>
    internal static bool IsBuildSymbol(int c) => c is '√' or '∛' or '∜' or '■' or '█' or '▒' or '┬' or '┴' or '¦' or '⒞' or '▭' or '¯' or '▁' or '⏞' or '⏟' or '⏜' or '⏝' or '⏠' or '⏡' or '⎴' or '⎵' or '□' or '⟡'
        or '⬄' or '⇳' or '⬆' or '⬇' or '⬌' or '⬍' or '│' or '⒨' or '⒩' or '⒱' or 'Ⓢ' or 'ⓢ' or 'Ⓒ' or '\u2061' or '⁄' or '∕' or '⊘';
}
