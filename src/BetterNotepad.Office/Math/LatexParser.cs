using System.Collections.Immutable;
using System.Text;

namespace BetterNotepad.Office.Equations;

/// <summary>
/// Reads LaTeX: whole formulas that are pasted, and single commands typed into the linear format. Covers what papers and web
/// pages use in formulas; a command it does not know stays as text.
/// </summary>
public sealed class LatexParser
{
    private readonly MathTokens _t;
    private MathRunStyle _style = MathRunStyle.Default;
    private int _depth;

    internal LatexParser(MathTokens tokens) => _t = tokens;

    /// <summary>A formula from its LaTeX text, with or without $…$, \[…\], \(…\).</summary>
    public static MathRow Parse(string text)
    {
        text = Strip(text);
        var p = new LatexParser(new MathTokens(MathRow.Of(text), MathTextProps.Default));
        var list = new NodeList();
        while (!p._t.AtEnd)
        {
            var before = p._t.Position;
            p.List(list, Until.End);
            // what closes nothing is text
            if (!p._t.AtEnd && p._t.Position == before) list.Add(p._t.Text(p._t[p._t.Position++]));
        }
        return p.Over(list.ToRow());
    }

    private static string Strip(string s)
    {
        s = s.Trim();
        foreach (var (a, b) in new[] { ("$$", "$$"), ("\\[", "\\]"), ("\\(", "\\)"), ("$", "$") })
            if (s.Length >= a.Length + b.Length && s.StartsWith(a, StringComparison.Ordinal) && s.EndsWith(b, StringComparison.Ordinal)) return s[a.Length..^b.Length].Trim();
        return s;
    }

    /// <summary>Whether a pasted text is meant as LaTeX rather than as the linear format.</summary>
    public static bool LooksLikeLatex(string s)
    {
        if (s.AsSpan().IndexOfAny("■█√▒┬┴") >= 0) return false;
        var t = s.Trim();
        if (t.Length > 2 && (t[0] == '$' && t[^1] == '$' || t.StartsWith("\\[", StringComparison.Ordinal) || t.StartsWith("\\(", StringComparison.Ordinal))) return true;
        if (s.Contains("^{", StringComparison.Ordinal) || s.Contains("_{", StringComparison.Ordinal)) return true;
        for (var i = s.IndexOf('\\'); i >= 0 && i + 1 < s.Length; i = s.IndexOf('\\', i + 1))
        {
            var end = i + 1;
            while (end < s.Length && char.IsAsciiLetter(s[end])) end++;
            var name = s[(i + 1)..end];
            if (name.Length > 1 && (TakesArguments(name) || MathSymbols.Named(name) is not null || MathSymbols.IsFunction(name))) return true;
        }
        return false;
    }

    private static readonly Dictionary<string, string> Accents = new(StringComparer.Ordinal)
    {
        ["hat"] = "\u0302", ["widehat"] = "\u0302", ["tilde"] = "\u0303", ["widetilde"] = "\u0303", ["bar"] = "\u0305", ["vec"] = "\u20D7", ["dot"] = "\u0307", ["ddot"] = "\u0308", ["dddot"] = "\u20DB",
        ["acute"] = "\u0301", ["grave"] = "\u0300", ["check"] = "\u030C", ["breve"] = "\u0306", ["overrightarrow"] = "\u20D7", ["overleftarrow"] = "\u20D6", ["overleftrightarrow"] = "\u20E1", ["mathring"] = "\u030A",
    };

    private static readonly Dictionary<string, MathRunStyle> Fonts = new(StringComparer.Ordinal)
    {
        ["mathrm"] = MathRunStyle.Upright, ["mathbf"] = new() { Face = MathFace.Bold }, ["mathit"] = MathRunStyle.Default, ["boldsymbol"] = new() { Face = MathFace.BoldItalic }, ["bm"] = new() { Face = MathFace.BoldItalic },
        ["mathbb"] = new() { Alphabet = MathAlphabet.DoubleStruck, Face = MathFace.Plain }, ["mathcal"] = new() { Alphabet = MathAlphabet.Script, Face = MathFace.Plain }, ["mathscr"] = new() { Alphabet = MathAlphabet.Script, Face = MathFace.Plain },
        ["mathfrak"] = new() { Alphabet = MathAlphabet.Fraktur, Face = MathFace.Plain }, ["mathsf"] = new() { Alphabet = MathAlphabet.SansSerif, Face = MathFace.Plain }, ["mathtt"] = new() { Alphabet = MathAlphabet.Monospace, Face = MathFace.Plain },
        ["operatorname"] = MathRunStyle.Upright,
    };

    private static readonly HashSet<string> Commands = new(StringComparer.Ordinal)
    {
        "frac", "dfrac", "tfrac", "cfrac", "sfrac", "binom", "dbinom", "tbinom", "sqrt", "text", "textrm", "textbf", "textit", "mbox", "hbox", "overline", "underline", "overbrace", "underbrace", "overset", "underset",
        "stackrel", "begin", "left", "boxed", "fbox", "phantom", "hphantom", "vphantom", "xrightarrow", "xleftarrow", "pmod", "substack", "cancel", "bcancel", "mathop", "not", "textcolor", "color",
    };

    /// <summary>Commands followed by "{", "[" or a bracket; the linear format uses some of the names otherwise.</summary>
    internal static bool TakesArguments(string name) => Commands.Contains(name) || Accents.ContainsKey(name) || Fonts.ContainsKey(name);

    /// <summary>How many {…} groups a command waits for (typed text is built when the last one closes); 0 = it is not built that way.</summary>
    internal static int GroupsOf(string name) => name switch
    {
        "frac" or "dfrac" or "tfrac" or "cfrac" or "sfrac" or "binom" or "dbinom" or "tbinom" or "overset" or "underset" or "stackrel" or "textcolor" => 2,
        "begin" or "end" or "left" or "not" => 0,
        _ => TakesArguments(name) ? 1 : 0,
    };

    private enum Until { End, Brace, Cell, Right, Bracket, Square }

    private T New<T>(T s) where T : MathStructure => _t.New(s);

    private MathToken Next => _t.Current;

    private void SkipSpaces()
    {
        while (_t.At(' ') || _t.At('\n') || _t.At('\r') || _t.At('\t')) _t.Position++;
    }

    // ───────────── lists ─────────────

    private bool Ends(Until until)
    {
        if (_t.AtEnd) return true;
        if (Next.Node is not null) return false;
        if (_t.At('}')) return true;
        if (_t.At('\\'))
        {
            var name = _t.LettersAt(_t.Position + 1);
            if (name is "end" or "right") return true;
            if (until == Until.Cell && name.Length == 0 && _t[_t.Position + 1].Is('\\')) return true;
            if (until == Until.Cell && name == "cr") return true;
        }
        return until switch
        {
            Until.Cell => _t.At('&'),
            Until.Bracket => _t.At(')') || _t.At(']'),
            Until.Square => _t.At(']'),
            _ => false,
        };
    }

    private void List(NodeList to, Until until)
    {
        if (++_depth > 100)
        {
            _t.Position = _t.Count;
            return;
        }
        while (true)
        {
            SkipSpaces();
            if (Ends(until)) break;
            Item(to, until);
        }
        _depth--;
    }

    /// <summary>The next atom with its scripts.</summary>
    private void Item(NodeList to, Until until)
    {
        var at = to.Count;
        var t = Next;
        var big = false;
        if (t.Node is { } node)
        {
            _t.Position++;
            to.Add(node);
        }
        else if (t.Is('{'))
        {
            var inner = Group();
            if (inner is null)
            {
                to.Add(_t.Text(t));
                _t.Position++;
                return;
            }
            // "{a \over b}"
            to.Add(inner.Items);
            if (_t.At('^') || _t.At('_'))
            {
                to.RemoveFrom(at);
                Scripts(to, inner, until);
            }
            return;
        }
        else if (t.Is('\\'))
        {
            var save = _t.Position;
            if (Command() is { } made)
            {
                to.Add(made);
                big = made is [MathNary] or [MathFunction];
            }
            else
            {
                _t.Position = save + 1;
                to.Add(_t.Text("\\", _style));
                return;
            }
        }
        else if (t.Is('^') || t.Is('_') || t.Is('\'')) { }
        else if (t.Is('(') || t.Is('['))
        {
            to.Add(Bracket());
        }
        else if (t.Is('~'))
        {
            _t.Position++;
            to.Add(_t.Text("\u00A0", MathRunStyle.Default));
            return;
        }
        else if (t.Is('%'))
        {
            while (!_t.AtEnd && !_t.At('\n')) _t.Position++;
            return;
        }
        else if (t.CodePoint is >= '0' and <= '9')
        {
            var sb = new StringBuilder();
            while (Next is { Node: null, CodePoint: >= '0' and <= '9' or '.' or ',' } d && !_t.AtEnd && (d.CodePoint >= '0' || sb.Length > 0 && _t[_t.Position + 1] is { Node: null, CodePoint: >= '0' and <= '9' }))
            {
                sb.Append((char)d.CodePoint);
                _t.Position++;
            }
            to.Add(_t.Text(sb.ToString(), _style));
        }
        else
        {
            _t.Position++;
            to.Add(new MathRun(char.ConvertFromUtf32(t.CodePoint), t.Style == MathRunStyle.Default ? _style : t.Style, _t.Props));
        }
        if (!big && (_t.At('^') || _t.At('_') || _t.At('\''))) Scripts(to, NodeList.Row(to.TakeFrom(at)), until);
    }

    private void Scripts(NodeList to, MathRow b, Until until)
    {
        var (sub, sup) = ReadScripts();
        if (b.Items is [MathGroupCharacter g])
        {
            MathStructure r = g;
            if (sub is not null) r = New(new MathLimit(new MathRow(r), sub, false));
            if (sup is not null) r = New(new MathLimit(new MathRow(r), sup, true));
            to.Add(r);
        }
        else if (sub is null && sup is null) to.Add(b.Items);
        else to.Add(sub is null ? New(MathScript.Sup(b, sup!)) : sup is null ? New(MathScript.Sub(b, sub)) : New(MathScript.SubSup(b, sub, sup)));
    }

    private (MathRow? Sub, MathRow? Sup) ReadScripts()
    {
        MathRow? sub = null, sup = null;
        var primes = "";
        while (true)
        {
            SkipSpaces();
            if (_t.Take('\''))
            {
                primes += "′";
                continue;
            }
            if (_t.At('_') && sub is null)
            {
                _t.Position++;
                sub = Argument();
            }
            else if (_t.At('^') && sup is null)
            {
                _t.Position++;
                sup = Argument();
            }
            else break;
        }
        if (primes.Length > 0) sup = new MathRow([_t.Text(primes, MathRunStyle.Default), .. sup?.Items ?? []]).Joined();
        return (sub, sup);
    }

    /// <summary>{…}, or a single character or command.</summary>
    private MathRow Argument()
    {
        SkipSpaces();
        if (_t.AtEnd || _t.At('}')) return MathRow.Empty;
        if (_t.At('{')) return Group() ?? MathRow.Empty;
        if (_t.At('\\') && Command() is { } nodes) return NodeList.Row(nodes);
        var t = Next;
        _t.Position++;
        return new MathRow(t.Node ?? new MathRun(char.ConvertFromUtf32(t.CodePoint), t.Style == MathRunStyle.Default ? _style : t.Style, _t.Props));
    }

    /// <summary>{…}; null when it is not closed (and nothing is read).</summary>
    internal MathRow? Group()
    {
        if (!_t.At('{') || _t.Open.Contains(_t.Position)) return null;
        var save = _t.Position++;
        var list = new NodeList();
        while (true)
        {
            var from = _t.Position;
            List(list, Until.Brace);
            if (_t.AtEnd)
            {
                _t.Position = save;
                _t.Open.Add(save);
                return null;
            }
            if (_t.Take('}')) break;
            if (_t.Position == from) list.Add(_t.Text(_t[_t.Position++])); // a stray \right or \end
        }
        return Over(list.ToRow());
    }

    /// <summary>"a \over b" inside a group.</summary>
    private MathRow Over(MathRow row)
    {
        for (var i = 0; i < row.Length; i++)
        {
            if (row.NodeAt(i).Node is not MathRun { Style.Literal: true } r || r.Text is not ("∕∕" or "¦¦")) continue;
            var f = New(new MathFraction(new MathRow(row.Slice(0, i)), new MathRow(row.Slice(i + 2, row.Length)), r.Text == "∕∕" ? FractionKind.Bar : FractionKind.NoBar));
            return new MathRow(f);
        }
        return row;
    }

    private MathNode Bracket()
    {
        var open = _t.Current;
        var save = _t.Position++;
        if (_t.Open.Contains(save)) return _t.Text(open);
        var list = new NodeList();
        List(list, Until.Bracket);
        if (_t.At(')') || _t.At(']'))
        {
            var close = (char)_t.Current.CodePoint;
            _t.Position++;
            return New(new MathDelimiter(((char)open.CodePoint).ToString(), close.ToString(), list.ToRow()));
        }
        _t.Position = save + 1;
        _t.Open.Add(save);
        return _t.Text(open);
    }

    // ───────────── commands ─────────────

    private string? Name()
    {
        SkipSpaces();
        if (!_t.At('{')) return null;
        var sb = new StringBuilder();
        for (var i = _t.Position + 1; i < _t.Count && _t[i] is { Node: null } t; i++)
        {
            if (t.CodePoint == '}')
            {
                _t.Position = i + 1;
                return sb.ToString().Trim();
            }
            sb.Append(char.ConvertFromUtf32(t.CodePoint));
        }
        return null;
    }

    /// <summary>The text of {…} as it stands, spaces kept.</summary>
    private string? RawText()
    {
        SkipSpaces();
        if (!_t.At('{')) return null;
        var sb = new StringBuilder();
        var depth = 0;
        for (var i = _t.Position; i < _t.Count; i++)
        {
            var t = _t[i];
            if (t.Node is { } n)
            {
                if (n is MathRun r) sb.Append(r.Text);
                continue;
            }
            if (t.CodePoint == '{' && depth++ == 0) continue;
            if (t.CodePoint == '}' && --depth == 0)
            {
                _t.Position = i + 1;
                return sb.ToString();
            }
            if (t.CodePoint == '$') continue;
            sb.Append(char.ConvertFromUtf32(t.CodePoint));
        }
        return null;
    }

    private MathRow Styled(MathRunStyle style)
    {
        var before = _style;
        _style = style;
        var row = Argument();
        _style = before;
        return row;
    }

    /// <summary>At a backslash: the nodes the command stands for, null when it is unknown or not complete (nothing is read then).</summary>
    internal List<MathNode>? Command()
    {
        var save = _t.Position;
        if (_t.Open.Contains(save)) return null;
        var nodes = ReadCommand();
        if (nodes is not null) return nodes;
        _t.Position = save;
        _t.Open.Add(save);
        return null;
    }

    private List<MathNode>? ReadCommand()
    {
        var name = _t.LettersAt(_t.Position + 1);
        if (name.Length == 0)
        {
            var c = _t[_t.Position + 1];
            if (c.Node is not null || c.CodePoint == 0) return null;
            _t.Position += 2;
            return c.CodePoint switch
            {
                ',' => [_t.Text("\u2006", MathRunStyle.Default)],
                ':' or '>' => [_t.Text("\u205F", MathRunStyle.Default)],
                ';' => [_t.Text("\u2005", MathRunStyle.Default)],
                '!' => [],
                ' ' => [_t.Text(" ", MathRunStyle.Default)],
                '|' => [_t.Text("‖", MathRunStyle.Default)],
                '\\' => [_t.Text("\n", MathRunStyle.Default)],
                '{' when Braces() is { } b => [b],
                _ => [_t.Text(char.ConvertFromUtf32(c.CodePoint), _style)],
            };
        }
        _t.Position += name.Length + 1;
        if (Accents.TryGetValue(name, out var mark))
        {
            if (!HasArgument()) return null;
            return [New(new MathAccent(mark, Argument()))];
        }
        if (Fonts.TryGetValue(name, out var font))
        {
            if (!HasArgument()) return null;
            if (name == "operatorname")
            {
                _t.Take('*');
                return Function(new MathRow(_t.Text(RawText() ?? "", MathRunStyle.Upright)), "lim");
            }
            var row = Styled(font);
            // upright words are functions or names, their letters stay together
            return [.. row.Items];
        }
        switch (name)
        {
            case "frac" or "dfrac" or "tfrac" or "cfrac" or "sfrac":
            {
                if (!HasArgument()) return null;
                var num = Argument();
                if (!HasArgument()) return null;
                return [New(new MathFraction(num, Argument(), name == "sfrac" ? FractionKind.Skewed : FractionKind.Bar))];
            }
            case "binom" or "dbinom" or "tbinom":
            {
                if (!HasArgument()) return null;
                var n = Argument();
                if (!HasArgument()) return null;
                return [New(new MathDelimiter("(", ")", new MathRow(New(new MathFraction(n, Argument(), FractionKind.NoBar)))))];
            }
            case "over": return [_t.Text("∕∕", new MathRunStyle { Literal = true })];
            case "atop": return [_t.Text("¦¦", new MathRunStyle { Literal = true })];
            case "sqrt":
            {
                SkipSpaces();
                MathRow? degree = null;
                if (_t.At('['))
                {
                    _t.Position++;
                    var list = new NodeList();
                    List(list, Until.Square);
                    if (!_t.Take(']')) return null;
                    degree = list.ToRow();
                }
                if (!HasArgument()) return null;
                var content = Argument();
                return [New(degree is null ? new MathRadical(content) : new MathRadical(degree, content))];
            }
            case "text" or "textrm" or "mbox" or "hbox" or "textbf" or "textit":
            {
                if (RawText() is not { } text) return null;
                if (text.Length == 0) return [];
                var props = name is "textbf" or "textit" ? Formatted(name == "textbf") : _t.Props;
                return [new MathRun(text, MathRunStyle.Text, props)];
            }
            case "overline": return HasArgument() ? [New(new MathBar(Argument(), true))] : null;
            case "underline": return HasArgument() ? [New(new MathBar(Argument(), false))] : null;
            case "overbrace": return HasArgument() ? [New(new MathGroupCharacter("⏞", Argument(), true))] : null;
            case "underbrace": return HasArgument() ? [New(new MathGroupCharacter("⏟", Argument(), false))] : null;
            case "overset" or "stackrel" or "underset":
            {
                if (!HasArgument()) return null;
                var limit = Argument();
                if (!HasArgument()) return null;
                return [New(new MathLimit(Argument(), limit, name != "underset"))];
            }
            case "xrightarrow" or "xleftarrow":
                if (_t.At('['))
                {
                    while (!_t.AtEnd && !_t.Take(']')) _t.Position++;
                }
                return HasArgument() ? [New(new MathBox(new MathRow(New(new MathGroupCharacter(name == "xrightarrow" ? "→" : "←", Argument(), false) { JustifyTop = false }))) { OperatorEmulator = true })] : null;
            case "boxed" or "fbox": return HasArgument() ? [New(new MathBorderBox(Argument()))] : null;
            case "cancel": return HasArgument() ? [New(new MathBorderBox(Argument()) { HideTop = true, HideBottom = true, HideLeft = true, HideRight = true, StrikeRising = true })] : null;
            case "bcancel": return HasArgument() ? [New(new MathBorderBox(Argument()) { HideTop = true, HideBottom = true, HideLeft = true, HideRight = true, StrikeFalling = true })] : null;
            case "phantom": return HasArgument() ? [New(new MathPhantom(Argument()) { Show = false })] : null;
            case "hphantom": return HasArgument() ? [New(new MathPhantom(Argument()) { Show = false, ZeroAscent = true, ZeroDescent = true })] : null;
            case "vphantom": return HasArgument() ? [New(new MathPhantom(Argument()) { Show = false, ZeroWidth = true })] : null;
            case "pmod": return HasArgument() ? [_t.Text(" ", MathRunStyle.Default), New(new MathDelimiter("(", ")", new MathRow([_t.Text("mod ", MathRunStyle.Upright), .. Argument().Items])))] : null;
            case "bmod": return [_t.Text("mod", MathRunStyle.Upright)];
            case "mathop": return HasArgument() ? [.. Argument().Items] : null;
            case "substack": return HasArgument() && Rows("}") is { } stack ? [New(LinearParser.ArrayOf(stack, _t))] : null;
            case "textcolor": return Name() is not null ? [.. Argument().Items] : null;
            case "color": return Name() is not null ? [] : null;
            case "not":
            {
                SkipSpaces();
                var what = Argument();
                if (what.PlainText() is { Length: 1 } s && MathSymbols.Negated(s[0]) is { } no) return [_t.Text(no, MathRunStyle.Default)];
                return [.. what.Items];
            }
            case "left": return Delimited();
            case "begin": return Environment();
            case "displaystyle" or "textstyle" or "scriptstyle" or "scriptscriptstyle" or "limits" or "nolimits" or "nonumber" or "notag" or "bigl" or "bigr" or "Bigl" or "Bigr" or "biggl" or "biggr" or "Biggl" or "Biggr"
                or "big" or "Big" or "bigg" or "Bigg" or "bigm" or "hfill" or "centering":
                return [];
            case "label" or "tag": return Name() is not null ? [] : null;
            case "prime": return [_t.Text("′", MathRunStyle.Default)];
            case "colon": return [_t.Text(":", MathRunStyle.Default)];
            case "lt": return [_t.Text("<", MathRunStyle.Default)];
            case "gt": return [_t.Text(">", MathRunStyle.Default)];
            case "dots": return [_t.Text("…", MathRunStyle.Default)];
            case "Re" or "Im": return [_t.Text(name == "Re" ? "ℜ" : "ℑ", MathRunStyle.Default)];
        }
        if (MathSymbols.IsFunction(name)) return Function(new MathRow(_t.Text(name, MathRunStyle.Upright)), name);
        if (MathSymbols.Named(name) is not { } symbol) return null;
        var c0 = char.ConvertToUtf32(symbol, 0);
        if (MathSymbols.IsNary(c0)) return Nary(symbol, c0);
        if (c0 < 0x10000 && MathSymbols.Closing((char)c0) is not '\0' and var closing && TryPair(symbol, closing) is { } pair) return [pair];
        return [.. MathLetters.Normalize(symbol, _style, _t.Props)];
    }

    private MathTextProps Formatted(bool bold)
    {
        var raw = "<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/>" + (bold ? "<w:b/>" : "<w:i/>") + "</w:rPr>";
        return new MathTextProps { Raw = raw, Font = "Cambria Math", Bold = bold, Italic = !bold, Size = _t.Props.Size, Color = _t.Props.Color };
    }

    private bool HasArgument()
    {
        SkipSpaces();
        if (_t.AtEnd || _t.At('}') || _t.At('&')) return false;
        // an open group is still being typed
        if (!_t.At('{')) return true;
        var depth = 0;
        for (var i = _t.Position; i < _t.Count; i++)
        {
            if (_t[i].Is('\\'))
            {
                i++;
                continue;
            }
            if (_t[i].Is('{')) depth++;
            else if (_t[i].Is('}') && --depth == 0) return true;
        }
        return false;
    }

    /// <summary>\{ … \}</summary>
    private MathNode? Braces()
    {
        var save = _t.Position;
        if (_t.Open.Contains(-save - 1)) return null;
        var list = new NodeList();
        while (!_t.AtEnd)
        {
            SkipSpaces();
            if (_t.At('\\') && _t[_t.Position + 1].Is('}'))
            {
                _t.Position += 2;
                return New(new MathDelimiter("{", "}", list.ToRow()));
            }
            if (Ends(Until.Cell)) break;
            Item(list, Until.Cell);
        }
        _t.Position = save;
        _t.Open.Add(-save - 1);
        return null;
    }

    /// <summary>\langle … \rangle and the like, when the closing one follows on the same level.</summary>
    private MathNode? TryPair(string open, char close)
    {
        var save = _t.Position;
        if (_t.Open.Contains(-save - 1)) return null;
        var list = new NodeList();
        while (!_t.AtEnd)
        {
            SkipSpaces();
            if (_t.At(close))
            {
                _t.Position++;
                return New(new MathDelimiter(open, close.ToString(), list.ToRow()));
            }
            if (_t.At('\\') && MathSymbols.Named(_t.LettersAt(_t.Position + 1)) == close.ToString())
            {
                _t.Position += _t.LettersAt(_t.Position + 1).Length + 1;
                return New(new MathDelimiter(open, close.ToString(), list.ToRow()));
            }
            if (Ends(Until.Cell)) break;
            Item(list, Until.Cell);
        }
        _t.Position = save;
        _t.Open.Add(-save - 1);
        return null;
    }

    /// <summary>The bracket after \left or \right: a character, \{, \|, \langle…; "." is none.</summary>
    private string? BracketName()
    {
        SkipSpaces();
        if (_t.AtEnd || Next.Node is not null) return null;
        if (_t.Take('\\'))
        {
            var name = _t.LettersAt(_t.Position);
            if (name.Length == 0)
            {
                var c = _t.Current.CodePoint;
                _t.Position++;
                return c == '|' ? "‖" : c == 0 ? null : char.ConvertFromUtf32(c);
            }
            _t.Position += name.Length;
            return MathSymbols.Named(name);
        }
        var s = char.ConvertFromUtf32(_t.Current.CodePoint);
        _t.Position++;
        return s switch { "." => "", "<" => "⟨", ">" => "⟩", _ => s };
    }

    private List<MathNode>? Delimited()
    {
        if (BracketName() is not { } begin) return null;
        var parts = ImmutableArray.CreateBuilder<MathRow>();
        var list = new NodeList();
        while (true)
        {
            var from = _t.Position;
            List(list, Until.Right);
            if (_t.AtEnd) return null;
            if (_t.At('\\') && _t.LettersAt(_t.Position + 1) == "right") break;
            if (_t.Position == from) list.Add(_t.Text(_t[_t.Position++]));
        }
        _t.Position += 6;
        if (BracketName() is not { } end) return null;
        parts.Add(list.ToRow());
        return [New(new MathDelimiter(begin, end, parts.ToImmutable()))];
    }

    // ───────────── operators and functions ─────────────

    private List<MathNode> Nary(string symbol, int c)
    {
        bool integral = MathSymbols.IsIntegral(c);
        bool? stacked = null;
        SkipSpaces();
        if (_t.At('\\') && _t.LettersAt(_t.Position + 1) is "limits" or "nolimits")
        {
            stacked = _t.LettersAt(_t.Position + 1) == "limits";
            _t.Position += stacked == true ? 7 : 9;
        }
        var (sub, sup) = ReadScripts();
        return
        [
            New(new MathNary(symbol, sub ?? MathRow.Empty, sup ?? MathRow.Empty, Operand(integral))
            {
                HideSub = sub is null, HideSup = sup is null, LimitsUnderOver = stacked ?? !integral,
            }),
        ];
    }

    private List<MathNode> Function(MathRow name, string word)
    {
        var (sub, sup) = ReadScripts();
        if (sub is not null && MathSymbols.TakesLimit(word)) name = new MathRow(New(new MathLimit(name, sub, false)));
        else if (sub is not null) name = new MathRow(sup is null ? New(MathScript.Sub(name, sub)) : New(MathScript.SubSup(name, sub, sup)));
        if (sup is not null && (sub is null || MathSymbols.TakesLimit(word))) name = new MathRow(New(MathScript.Sup(name, sup)));
        var argument = Operand(false, true);
        return argument.IsEmpty ? [.. name.Items] : [New(new MathFunction(name, argument))];
    }

    /// <summary>
    /// What an operator applies to. LaTeX does not say, so it is what a reader takes it for: up to the next relation, plus or
    /// minus; an integral goes on to its differential, a function has one bracket or one product.
    /// </summary>
    private MathRow Operand(bool integral, bool function = false)
    {
        var list = new NodeList();
        while (true)
        {
            SkipSpaces();
            if (_t.AtEnd || Ends(Until.Cell) || _t.At(')') || _t.At(']') || _t.At(',') || _t.At(';')) break;
            var t = Next;
            if (t.Node is null)
            {
                var c = t.CodePoint;
                if (c == '\\')
                {
                    var name = _t.LettersAt(_t.Position + 1);
                    if (name.Length == 0 && function && _t[_t.Position + 1].CodePoint is ',' or ';' or ':' or ' ' && list.Count > 0) break;
                    if (function && list.Count > 0 && MathSymbols.IsFunction(name)) break;
                    c = MathSymbols.Named(name) is { } s ? char.ConvertToUtf32(s, 0) : 0;
                    if (name is "quad" or "qquad" or "right" or "end") break;
                }
                var kind = MathSymbols.ClassOf(c);
                if (kind == MathClass.Relation) break;
                if (c is '+' or '-' or '−' or 0xB1 or 0x2213 && !integral && list.Count > 0) break;
                if (function && list.Count > 0 && c is '(' or '[' && list.Last is not MathRun) break;
            }
            var bracket = t.Is('(') || t.Is('[') || t.Is('{') || t.Is('\\') && _t.LettersAt(_t.Position + 1) == "left";
            var first = list.Count == 0;
            var differential = integral && t.Is('d') && _t[_t.Position + 1] is { Node: null } v && (MathSymbols.IsOperand(v.CodePoint) || v.CodePoint == '\\');
            Item(list, Until.Cell);
            if (function && first && bracket) break;
            if (differential)
            {
                Item(list, Until.Cell);
                // dx dy
                SkipSpaces();
                if (!(_t.At('d') || _t.At('\\') && _t[_t.Position + 1].Is(',') && _t[_t.Position + 2].Is('d'))) break;
            }
        }
        return list.ToRow();
    }

    // ───────────── environments ─────────────

    /// <summary>Cells up to \end or the end of a group.</summary>
    private List<List<MathRow>>? Rows(string until)
    {
        if (until == "}" && !_t.Take('{')) return null;
        List<List<MathRow>> rows = [[]];
        while (true)
        {
            var list = new NodeList();
            List(list, Until.Cell);
            rows[^1].Add(list.ToRow());
            if (_t.Take('&')) continue;
            if (_t.At('\\') && (_t[_t.Position + 1].Is('\\') || _t.LettersAt(_t.Position + 1) == "cr"))
            {
                _t.Position += _t[_t.Position + 1].Is('\\') ? 2 : 3;
                SkipSpaces();
                if (_t.At('['))
                {
                    while (!_t.AtEnd && !_t.Take(']')) _t.Position++; // \\[2pt]
                }
                rows.Add([]);
                continue;
            }
            break;
        }
        if (until == "}")
        {
            if (!_t.Take('}')) return null;
        }
        // a line break after the last line makes no line
        if (rows.Count > 1 && rows[^1].All(c => c.IsEmpty)) rows.RemoveAt(rows.Count - 1);
        return rows;
    }

    private List<MathNode>? Environment()
    {
        if (Name() is not { } name) return null;
        string? columns = null;
        if (name is "array" or "tabular" or "alignedat" or "alignat") columns = Name();
        if (Rows("end") is not { } rows) return null;
        if (!(_t.At('\\') && _t.LettersAt(_t.Position + 1) == "end")) return null;
        _t.Position += 4;
        if (Name() != name) return null;
        MathStructure Matrix()
        {
            var m = LinearParser.MatrixOf(rows);
            if (columns is not null)
            {
                m = m with { ColumnAlign = [.. columns.Where(c => c is 'l' or 'c' or 'r').Select(c => c switch { 'l' => MathAlign.Left, 'r' => MathAlign.Right, _ => MathAlign.Center })] };
                if (m.ColumnAlign.All(a => a == MathAlign.Center)) m = m with { ColumnAlign = [] };
            }
            return New(m);
        }
        MathNode Around(string a, string b, MathStructure s) => New(new MathDelimiter(a, b, new MathRow(s)));
        MathStructure Lines() => New(LinearParser.ArrayOf(rows, _t));
        return name.TrimEnd('*') switch
        {
            "pmatrix" => [Around("(", ")", Matrix())],
            "bmatrix" => [Around("[", "]", Matrix())],
            "Bmatrix" => [Around("{", "}", Matrix())],
            "vmatrix" => [Around("|", "|", Matrix())],
            "Vmatrix" => [Around("‖", "‖", Matrix())],
            "matrix" or "smallmatrix" or "array" => [Matrix()],
            "cases" => [Around("{", "", Lines())],
            "aligned" or "align" or "alignedat" or "alignat" or "split" or "gathered" or "gather" or "eqnarray" or "multline" or "equation" or "displaymath" or "math" =>
                rows is [[var only]] ? [.. only.Items] : [Lines()],
            _ => null,
        };
    }
}
