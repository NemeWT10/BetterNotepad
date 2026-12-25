using System.Windows.Media;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.Typesetting;

/// <summary>Everything besides the paragraph itself that decides what its glyphs are.</summary>
/// <param name="FontScale">What autofit makes of all font sizes.</param>
/// <param name="SpacingReduction">What autofit takes off line spacing in percent.</param>
/// <param name="Number">The paragraph's automatic number.</param>
/// <param name="Fields">The current texts of its fields, put together; null without fields.</param>
/// <param name="Stacked">Letters stand one below the other.</param>
/// <param name="EmptyMath">Empty places of its equations are drawn; always false without objects.</param>
internal readonly record struct ShapeKey(TextStyles Styles, double FontScale, double SpacingReduction, int? Number, string? Fields, bool Stacked, bool EmptyMath);

/// <summary>Turns a paragraph into glyphs with widths: picks fonts by script, applies scale, capitals, raising, spacing and kerning, puts in the current text of fields.</summary>
internal sealed class Shaper(TextRequest request, MathFactory math)
{
    private enum Script : byte { Latin, EastAsian, Complex, Symbol }

    /// <summary>The last letter or digit was set in the font for Arabic, Hebrew or the like.</summary>
    private bool _afterComplex;

    /// <summary>The last character was a sign that keeps the Latin font in such text, or a space behind one.</summary>
    private bool _afterSign;

    /// <summary>The current texts of a paragraph's fields; part of the key its result is kept under.</summary>
    public string? FieldsOf(TextParagraph p, TextStyles styles)
    {
        string? all = null;
        foreach (var (offset, o) in p.Objects)
            if (o is FieldObject f) all += TextOf(f, styles.Of(p, p.PropsAt(offset))) + "\n";
        return all;
    }

    private string TextOf(FieldObject f, RunLook look) => FieldText.Of(f, request.SlideNumber, request.Now, look.Language);

    public ShapedParagraph Shape(TextParagraph p, ShapeKey key)
    {
        var styles = key.Styles;
        var look = styles.Of(p);
        var text = p.Text;
        var glyphs = new ushort[text.Length];
        var advances = new float[text.Length];
        float[]? kerning = null;
        byte[]? levels = null;
        bool[]? breaks = null;
        if (NeedsBidi(text, look)) (levels, breaks) = Directions.Of(text, look.RightToLeft, [.. p.Spans.Select(s => (s.End, styles.Of(p, s.Props).Language))]);
        var pieces = new List<Piece>(p.Spans.Length + 2);
        var start = 0;
        (_afterComplex, _afterSign) = (look.RightToLeft, false);
        foreach (var span in p.Spans)
        {
            Run(p, styles, styles.Of(p, span.Props), start, span.End, text, glyphs, advances, ref kerning, levels, breaks, pieces, key);
            start = span.End;
        }
        var end = styles.OfEnd(p);
        var spacing = look.LineSpacing;
        if (spacing.IsShare && key.SpacingReduction > 0) spacing = TextSpacing.Share(Math.Max(0.1, spacing.Value - key.SpacingReduction));
        return new ShapedParagraph
        {
            Paragraph = p, Look = look, Pieces = [.. pieces], Glyphs = glyphs, Advances = advances, Kerning = kerning, Levels = levels, Breaks = breaks, LineSpacing = spacing,
            Mark = Make(end, FaceOf(styles, end, _afterComplex && IsComplex(end.Language) ? Script.Complex : Script.Latin, 'א'), PieceKind.Text, Scaled(end.Size, key.FontScale), Scaled(end.Size, key.FontScale)),
            Bullet = text.Length == 0 || look.Bullet is NoBullet ? null : BulletOf(p, look, key),
        };
    }

    private static bool NeedsBidi(string text, ParaLook look)
    {
        if (look.RightToLeft) return true;
        foreach (var c in text)
            if (c >= '\u0590' && Bidi.IsRightToLeft(c)) return true;
        return false;
    }

    /// <summary>Font sizes in fitted text are whole points.</summary>
    public static double Scaled(double size, double scale) => scale == 1 ? size : Math.Max(1, Math.Floor(size * scale + 0.5 + 1e-6));

    /// <summary>Raised and lowered letters and small capitals are smaller than their font size says.</summary>
    private const double SmallCapsSize = 0.8;

    private void Run(TextParagraph p, TextStyles styles, RunLook look, int from, int to, string text, ushort[] glyphs, float[] advances, ref float[]? kerning, byte[]? levels, bool[]? breaks, List<Piece> pieces, ShapeKey key)
    {
        Piece? cur = null;
        double full = Scaled(look.Size, key.FontScale), raise = look.Baseline * full, usual = look.Baseline != 0 ? full * LineRules.RaisedSize : full;
        // kerning from size 0 means none at all here
        var kerns = look.Kerning is > 0 and var least && full >= least && !key.Stacked;
        bool all = look.Caps == "all", small = look.Caps == "small", complex = IsComplex(look.Language);
        for (var i = from; i < to; i++)
        {
            var c = text[i];
            var level = levels?[i] ?? 0;
            if (breaks?[i] == true) cur = null;
            switch (c)
            {
                case TextParagraph.Tab:
                    Begin(FaceOf(styles, look, Script.Latin, c), PieceKind.Tab, usual, level, i);
                    continue;
                case TextParagraph.LineBreak:
                    Begin(FaceOf(styles, look, Script.Latin, c), PieceKind.Break, usual, level, i);
                    continue;
                case TextParagraph.Object:
                    Begin(FaceOf(styles, look, Script.Latin, c), PieceKind.Object, usual, level, i);
                    Object(p, look, cur!, i, advances, key);
                    cur = null;
                    continue;
            }
            int code = c;
            var wide = char.IsHighSurrogate(c) && i + 1 < to && char.IsLowSurrogate(text[i + 1]);
            if (wide) code = char.ConvertToUtf32(c, text[i + 1]);
            if (Emoji.Begins(text, i, code) && Emoji.Font is { } pictures && pictures.GlyphOf(code) != 0)
            {
                var end = Math.Min(to, BreakRules.NextCharacter(text, i));
                if (cur is null || cur.Kind != PieceKind.Text || !ReferenceEquals(cur.Face, pictures) || cur.Size != usual || cur.Level != level) Begin(pictures, PieceKind.Text, usual, level, i);
                cur!.Pictures = true;
                if (Emoji.Whole(pictures, text, i, end) is not 0 and var whole)
                {
                    Put(i, end, whole);
                    i = end - 1;
                }
                else
                {
                    Put(i, i + (wide ? 2 : 1), pictures.GlyphOf(code));
                    if (wide) i++;
                }
                cur.End = i + 1;
                continue;

                void Put(int at, int after, ushort glyph)
                {
                    glyphs[at] = glyph;
                    advances[at] = (float)(key.Stacked ? LineRules.StackedAdvance(pictures) * usual : LineRules.Advance(pictures, glyph, usual) + look.Spacing);
                    for (var k = at + 1; k < after; k++) glyphs[k] = ShapedParagraph.Joined;
                }
            }
            var size = usual;
            if ((all || small) && !wide)
            {
                var upper = char.ToUpperInvariant(c);
                if (small && upper != c) size = usual * SmallCapsSize;
                code = upper;
            }
            if (c is '\u00AD' or '\u200B' or '\u200C' or '\u200D' or '\u200E' or '\u200F' or '\u2060' or '\uFEFF' or >= '\uFE00' and <= '\uFE0F')
            {
                // without width; a soft hyphen shows only where a line ends behind it
                if (cur is null || cur.Kind != PieceKind.Text) Begin(FaceOf(styles, look, Script.Latin, c), PieceKind.Text, size, level, i);
                cur!.End = i + 1;
                continue;
            }
            var script = ScriptOf(c, look);
            if (script == Script.Latin && !char.IsLetter(c))
            {
                // in the language of a complex script the spaces, signs and digits that belong to its letters are set in their font,
                // but not the middle dot, dashes, the ellipsis, bullets and the euro, nor the space behind them
                _afterSign = c is '\u00B7' or >= '\u2010' || c == ' ' && _afterSign;
                if (complex && !_afterSign && (levels is null && !Directions.IsRightToLeft(look.Language) || (level & 1) != 0 || _afterComplex || char.IsAsciiDigit(c)) && !LeansOnLatin(text, i, from, to)) script = Script.Complex;
                if (char.IsAsciiDigit(c)) _afterComplex = script == Script.Complex;
            }
            else (_afterComplex, _afterSign) = (script == Script.Complex, false);
            var face = FaceOf(styles, look, script, c);
            var pair = false;
            if (c is >= '\u0621' and <= '\u064A' && ArabicLetters.Shape(text, i, out pair) is var form && form != c && face.GlyphOf(form) != 0) code = form;
            else pair = false;
            // brackets open the other way in text from right to left
            if ((level & 1) != 0 && "()[]{}<>«»‹›".IndexOf(c) is >= 0 and var bracket) code = "()[]{}<>«»‹›"[bracket ^ 1];
            var g = face.GlyphOf(code);
            if (g == 0)
            {
                if (c is '\u00A0' or '\u202F') g = face.GlyphOf(' ');
                else if (c == '\u2011') g = face.GlyphOf('-');
                else
                {
                    var other = Substitute(face, code);
                    if (!ReferenceEquals(other, face)) (face, g) = (other, other.GlyphOf(code));
                }
            }
            var ideographs = script == Script.EastAsian;
            if (cur is null || cur.Kind != PieceKind.Text || !ReferenceEquals(cur.Face, face) || cur.Size != size || cur.Level != level || cur.Ideographs != ideographs)
            {
                Begin(face, PieceKind.Text, size, level, i);
                cur!.Ideographs = ideographs;
            }
            glyphs[i] = g;
            advances[i] = (float)(key.Stacked ? LineRules.StackedAdvance(face) * size : LineRules.Advance(face, g, size) + look.Spacing);
            // over the border of two runs too, when they differ in color only, but never before a hyphen
            if (kerns && c is not ('-' or '\u2011') && (i > cur.Start || Continues(pieces, cur)) && glyphs[i - 1] is not 0 and not ShapedParagraph.Joined && face.KernOld(glyphs[i - 1], g) is not 0 and var kern) (kerning ??= new float[text.Length])[i - 1] = (float)(kern * (i > cur.Start ? size : pieces[^2].Size));
            if (wide || pair && i + 1 < to) glyphs[++i] = ShapedParagraph.Joined;
            cur.End = i + 1;
        }

        void Begin(FontFace face, PieceKind kind, double size, byte level, int at)
        {
            cur = Make(look, face, kind, size, full);
            cur.Raise = raise;
            if (key.Stacked) cur.Single = LineRules.StackedAdvance(face);
            cur.Start = at;
            cur.End = at + 1;
            cur.Level = level;
            pieces.Add(cur);
        }
    }

    /// <summary>In text from right to left: a sign between a number and a Latin word, or a bracket that opens before one.</summary>
    private static bool LeansOnLatin(string text, int at, int from, int to)
    {
        if (char.IsAsciiDigit(text[at])) return false;
        int next = at + 1, last = at - 1;
        while (next < to && !char.IsLetterOrDigit(text[next])) next++;
        if (next == to || !char.IsLetter(text[next]) || text[next] >= '\u0590') return false;
        while (last >= from && !char.IsLetterOrDigit(text[last])) last--;
        return next == at + 1 && text[at] is '(' or '[' or '{' || last >= from && char.IsAsciiDigit(text[last]);
    }

    /// <summary>The piece before is of the same font and ends where this one begins: small and full capitals are kerned too.</summary>
    private static bool Continues(List<Piece> pieces, Piece p) => pieces.Count > 1 && pieces[^2] is { Kind: PieceKind.Text } before && before.End == p.Start && ReferenceEquals(before.Face, p.Face) && before.Full == p.Full && before.Raise == p.Raise && before.Level == p.Level;

    private static Piece Make(RunLook look, FontFace face, PieceKind kind, double size, double full) => new() { Look = look, Face = face, Kind = kind, Size = size, Full = full };

    // ───────────── objects ─────────────

    private void Object(TextParagraph p, RunLook look, Piece piece, int at, float[] advances, ShapeKey key)
    {
        switch (p.ObjectAt(at))
        {
            case FieldObject f:
                piece.Shown = Plain(key.Styles, look, TextOf(f, look), piece);
                advances[at] = (float)piece.Shown.Width;
                break;
            case EquationObject { Math: { } element } e:
                // size and color stand in the letters of the equation, all of them the same
                if (element.Descendant("a:rPr") is { } own) look = key.Styles.Of(RunProps.From(new Fragment(e.Xml, e.Element).Slice(own)), p.Level);
                piece.Look = look;
                piece.Full = piece.Size = Scaled(look.Size, key.FontScale);
                var color = look.Color.ToColor();
                // alone on its line an equation is set large and in the middle, whatever the file calls it; behind a bullet it is like text
                if (IsAlone(p.Text, at) && key.Styles.Of(p).Bullet is NoBullet) piece.Fit = width => math.Create(element, piece.Full, color, true, width);
                else
                {
                    piece.Drawing = math.Create(element, piece.Full, color, false, double.PositiveInfinity);
                    advances[at] = (float)piece.Drawing.Width;
                    if (piece.Drawing is MathPiece whole && math.CreateSegments(whole.Equation, piece.Full, color) is { Count: > 1 } parts) piece.Segments = parts;
                }
                break;
        }
    }

    private static bool IsAlone(string text, int at) => (at == 0 || text[at - 1] == TextParagraph.LineBreak) && (at + 1 == text.Length || text[at + 1] == TextParagraph.LineBreak);

    /// <summary>A short text in one font: a field.</summary>
    private static Substitute Plain(TextStyles styles, RunLook look, string s, Piece piece)
    {
        if (look.Caps is "all" or "small") s = s.ToUpperInvariant();
        var face = piece.Face;
        foreach (var c in s)
            if (face.GlyphOf(c) == 0) face = ScriptOf(c, look) is var script && script != Script.Latin ? FaceOf(styles, look, script, c) : FontLibrary.For(face, c);
        piece.Face = face;
        var glyphs = new ushort[s.Length];
        var advances = new float[s.Length];
        var kerns = look.Kerning is > 0 and var least && piece.Full >= least;
        for (var i = 0; i < s.Length; i++)
        {
            glyphs[i] = face.GlyphOf(s[i]);
            advances[i] = (float)(LineRules.Advance(face, glyphs[i], piece.Size) + look.Spacing);
            if (kerns && i > 0) advances[i - 1] += (float)(face.KernOld(glyphs[i - 1], glyphs[i]) * piece.Size);
        }
        return new Substitute(s, glyphs, advances);
    }

    // ───────────── bullets ─────────────

    /// <summary>The bullet looks like the paragraph's first text, with its own font, color and size where the paragraph names them.</summary>
    private ShapedBullet? BulletOf(TextParagraph p, ParaLook para, ShapeKey key)
    {
        var first = key.Styles.Of(p, p.PropsAt(0));
        var size = para.BulletSize.IsShare ? Scaled(first.Size, key.FontScale) * para.BulletSize.Value : para.BulletSize.Value;
        if (para.Bullet is PictureBullet picture)
        {
            if (BulletPictures.Create(request.Package, picture, picture.Part ?? request.Part, size) is not { } drawing) return null;
            var holder = Make(first, FaceOf(key.Styles, first, Script.Latin, 'x'), PieceKind.Object, size, size);
            holder.End = 1;
            holder.Drawing = drawing;
            return new ShapedBullet { Pieces = [holder], Glyphs = [0], Advances = [(float)drawing.Width], Text = "•", Width = drawing.Width };
        }
        var text = para.Bullet switch { CharBullet c => c.Char, NumberBullet n when key.Number is { } number => Numbering.Write(n.Scheme, number), _ => "" };
        if (text.Length == 0) return null;
        // numbers keep the font of the text whatever the file says
        var font = para.Bullet is NumberBullet ? null : para.BulletFont;
        var look = first with
        {
            Latin = font ?? first.Latin, EastAsian = font ?? first.EastAsian, Complex = font ?? first.Complex, Symbol = font ?? first.Symbol, Size = size, Baseline = 0, Spacing = 0, Kerning = null,
            Caps = "none", Underline = "none", Strike = "noStrike", Highlight = null, Click = null, Hover = null, Fill = para.BulletColor is { } own ? new Office.Drawing.SolidFill(own) : first.OwnFill ?? first.Fill,
        };
        var glyphs = new ushort[text.Length];
        var advances = new float[text.Length];
        float[]? kerning = null;
        var pieces = new List<Piece>();
        Run(p, key.Styles, look, 0, text.Length, text, glyphs, advances, ref kerning, null, null, pieces, key with { FontScale = 1 });
        return new ShapedBullet { Pieces = [.. pieces], Glyphs = glyphs, Advances = advances, Text = text, Width = advances.Sum(static a => (double)a) };
    }

    // ───────────── fonts ─────────────

    /// <summary>The font for a character the text's own lacks: squares, circles and triangles come from Arial.</summary>
    private static FontFace Substitute(FontFace face, int code)
    {
        if (code is >= 0x2500 and <= 0x25FF && FontLibrary.Get("Arial", face.Glyphs.Weight.ToOpenTypeWeight() >= 600, face.SimulateItalic || face.Glyphs.Style != System.Windows.FontStyles.Normal) is { IsSubstitute: false } arial && arial.GlyphOf(code) != 0) return arial;
        return FontLibrary.For(face, code);
    }

    private static Script ScriptOf(char c, RunLook look)
    {
        if (c < '\u0590') return Script.Latin;
        if (Bidi.IsRightToLeft(c) || c is >= '\u0900' and <= '\u109F' or >= '\u1780' and <= '\u17FF') return Script.Complex;
        if (BreakRules.IsIdeograph(c)) return Script.EastAsian;
        if (c is >= '\uE000' and <= '\uF8FF' && look.Symbol is not null) return Script.Symbol;
        // signs both have are set with the Asian font in Asian text
        return c is >= '\u2010' and <= '\u2E7F' && BreakRules.IsAsian(look.Language) && c is not ('\u2013' or '\u2014' or '\u2011') ? Script.EastAsian : Script.Latin;
    }

    // letters of a font nobody has are set in Calibri, as measured on PowerPoint
    private static FontFace FaceOf(TextStyles styles, RunLook look, Script script, char c) => script == Script.Latin ? FontLibrary.Get(look.Latin, look.Bold, look.Italic, "Calibri") : FontLibrary.Get(script switch
    {
        Script.EastAsian => look.EastAsian ?? (BreakRules.IsAsian(look.Language) ? styles.ScriptFont(look, EastAsianScript(c, look.Language)) : null) ?? (EastAsianScript(c, look.Language) == "Hang" ? "Malgun Gothic" : "MS Gothic"),
        Script.Complex => look.Complex ?? styles.ScriptFont(look, ComplexScript(c)) ?? (ComplexScript(c) is "Arab" or "Hebr" ? "Arial" : look.Latin),
        Script.Symbol => look.Symbol!,
        _ => look.Latin,
    }, look.Bold, look.Italic);

    /// <summary>Languages written in Arabic, Hebrew, Thai or an Indian script.</summary>
    private static bool IsComplex(string? language) => language is { Length: >= 2 } && language.AsSpan(0, 2) is "ar" or "he" or "fa" or "ur" or "yi" or "ps" or "sd" or "ug" or "dv" or "th" or "hi" or "mr" or "ne" or "bn" or "pa" or "gu" or "ta" or "te" or "kn" or "ml" or "si";

    private static string EastAsianScript(char c, string? language) => c is >= '\u1100' and <= '\u11FF' or >= '\u3130' and <= '\u318F' or >= '\uAC00' and <= '\uD7FF' ? "Hang"
        : c is >= '\u3040' and <= '\u30FF' || language is null ? "Jpan"
        : language.StartsWith("ko", StringComparison.Ordinal) ? "Hang" : language is "zh-TW" or "zh-HK" or "zh-MO" ? "Hant" : language.StartsWith("zh", StringComparison.Ordinal) ? "Hans" : "Jpan";

    private static string ComplexScript(char c) => c switch
    {
        >= '\u0590' and <= '\u05FF' or >= '\uFB1D' and <= '\uFB4F' => "Hebr", <= '\u08FF' or >= '\uFB50' => "Arab", <= '\u097F' => "Deva", <= '\u09FF' => "Beng", <= '\u0A7F' => "Guru", <= '\u0AFF' => "Gujr", <= '\u0B7F' => "Orya",
        <= '\u0BFF' => "Taml", <= '\u0C7F' => "Telu", <= '\u0CFF' => "Knda", <= '\u0D7F' => "Mlym", <= '\u0DFF' => "Sinh", <= '\u0E7F' => "Thai", <= '\u0EFF' => "Laoo", <= '\u0FFF' => "Tibt", _ => "Khmr",
    };
}
