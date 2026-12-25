using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Word.Model;
using WpfColor = System.Windows.Media.Color;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>Turns a paragraph into glyphs with widths: picks fonts per script, applies capitals, sizes, spacing, puts in the current values of fields and notes.</summary>
internal static class TextShaper
{
    private enum Script : byte { Ascii, High, EastAsian, Complex }

    public static ShapedText Shape(LayoutContext x, Paragraph p, TableContext? table)
    {
        var format = x.Styles.Resolve(p.Props, table);
        var label = format.NumId > 0 ? x.Labels.Of(p) : null;
        return x.Cache.Get(p, new ShapeCache.Entry.Key(x.Styles, table, label, FieldsOf(x, p), x.Story.Id, x.Hyphens), () => ShapeNew(x, p, format, table, label));
    }

    /// <summary>The current values of everything in a paragraph that is not its own text.</summary>
    private static string? FieldsOf(LayoutContext x, Paragraph p)
    {
        string? s = null;
        foreach (var m in p.Marks)
            if (m.Mark.Kind == MarkKind.FieldStart && ValueOf(x, m.Mark) is { } v) s += m.Offset + "=" + v + ";";
        var notes = p.Objects.Length > 0 ? x.Notes.Key(p, x.Story.Id) : "";
        return notes.Length > 0 ? s + notes : s;
    }

    private static string? ValueOf(LayoutContext x, InlineMark field)
    {
        if (field.Locked) return null;
        if (field.FieldType is "NUMPAGES" or "SECTIONPAGES") x.UsedTotals = true;
        switch (field.FieldType)
        {
            case "PAGE": return Formatted(field.Value!, x.Page.Page, null);
            case "NUMPAGES": return Formatted(field.Value!, null, x.Page.Pages);
            case "SECTIONPAGES": return Formatted(field.Value!, null, x.Page.SectionPages);
            case "SECTION": return Formatted(field.Value!, null, x.Page.Section);
            default: return null;
        }

        static string Formatted(string code, string? text, int? number)
        {
            var at = code.IndexOf("\\*", StringComparison.Ordinal);
            var how = at < 0 ? "" : code[(at + 2)..].Trim().Split(' ')[0];
            var format = how switch { "roman" => "lowerRoman", "ROMAN" or "Roman" => "upperRoman", "alphabetic" => "lowerLetter", "ALPHABETIC" => "upperLetter", "Arabic" => "decimal", "ArabicDash" => "numberInDash", _ => null };
            if (number is null && format is not null && int.TryParse(text, out var n)) number = n;
            return number is { } v ? Numbering.FormatNumber(v, format) : text ?? "";
        }
    }

    // ───────────── paragraph ─────────────

    private static ShapedText ShapeNew(LayoutContext x, Paragraph p, ParaFormat format, TableContext? table, string? label)
    {
        var text = p.Text;
        var glyphs = new ushort[text.Length];
        var advances = new float[text.Length];
        var levels = NeedsBidi(p, format, x.Styles, table) ? Bidi.Levels(text, format.RightToLeft, i => x.Styles.Resolve(p.PropsAt(i), format.StyleId, table).Props.RightToLeft == true) : null;
        var pieces = new List<Piece>(p.Runs.Length + 4);
        var fields = Fields(x, p);
        int start = 0, nextField = 0;
        foreach (var run in p.Runs)
        {
            var f = x.Styles.Resolve(run.Props, format.StyleId, table);
            var i = start;
            while (i < run.End)
            {
                while (nextField < fields.Count && fields[nextField].End <= i && fields[nextField].Start < i) nextField++;
                if (nextField < fields.Count && fields[nextField] is var fd && fd.Start <= i && i < fd.End)
                {
                    // the whole result is one piece in the format of its first character
                    var shown = Substituted(f, fd.Value, out var piece);
                    piece.Start = i;
                    piece.End = fd.End;
                    piece.Shown = shown;
                    piece.Level = levels?[i] ?? 0;
                    advances[i] = (float)shown.Width;
                    pieces.Add(piece);
                    i = fd.End;
                    nextField++;
                    continue;
                }
                var stop = nextField < fields.Count && fields[nextField].Start > i ? Math.Min(run.End, fields[nextField].Start) : run.End;
                ShapeRun(x, p, f, i, stop, glyphs, advances, levels, pieces);
                i = stop;
            }
            start = Math.Max(start, i);
        }
        BorderRoom(pieces, advances);
        var markFormat = x.Styles.Resolve(p.MarkProps, format.StyleId, table);
        return new ShapedText
        {
            Paragraph = p, Format = format, Table = table, Pieces = [.. pieces], Glyphs = glyphs, Advances = advances, Mark = PieceFor(markFormat, Faces.Of(markFormat, Script.Ascii), PieceKind.Text, markFormat.Size),
            Label = label is null || format.List is null ? null : ShapeLabel(x, label, format, p, table), Bidi = levels is not null, Levels = levels, Hyphens = format.Props.SuppressHyphens == true ? null : x.Hyphens,
        };
    }

    /// <summary>A border around characters takes room on its left and right; neighbors with the same border share one box.</summary>
    private static void BorderRoom(List<Piece> pieces, float[] advances)
    {
        for (var i = 0; i < pieces.Count; i++)
        {
            if (pieces[i].Format.Props.Border is not { Visible: true } b) continue;
            var room = (float)(BorderMath.Thickness(b) + b.Space);
            if ((i == 0 || pieces[i - 1].Format.Props.Border != b) && pieces[i].Start > 0) advances[pieces[i].Start - 1] += room;
            if (i + 1 == pieces.Count || pieces[i + 1].Format.Props.Border != b) advances[pieces[i].End - 1] += room;
        }
    }

    private static bool NeedsBidi(Paragraph p, ParaFormat f, StyleSheet styles, TableContext? table)
    {
        if (f.RightToLeft) return true;
        foreach (var c in p.Text)
            if (c >= '\u0590' && Bidi.IsRightToLeft(c)) return true;
        return false;
    }

    /// <summary>Fields with a value of our own: from where to where their stored result stands (may be empty).</summary>
    private static List<(int Start, int End, string Value)> Fields(LayoutContext x, Paragraph p)
    {
        List<(int, int, string)>? list = null;
        for (var i = 0; i < p.Marks.Length; i++)
        {
            if (p.Marks[i].Mark.Kind != MarkKind.FieldStart || ValueOf(x, p.Marks[i].Mark) is not { } v) continue;
            for (var j = i + 1; j < p.Marks.Length; j++)
                if (p.Marks[j].Mark.Kind == MarkKind.FieldEnd && p.Marks[j].Mark.Id == p.Marks[i].Mark.Id)
                {
                    (list ??= []).Add((p.Marks[i].Offset, p.Marks[j].Offset, v));
                    break;
                }
        }
        return list ?? [];
    }

    private static void ShapeRun(LayoutContext x, Paragraph p, RunFormat f, int from, int to, ushort[] glyphs, float[] advances, byte[]? levels, List<Piece> pieces)
    {
        var text = p.Text;
        var faces = new Faces(f);
        Piece? cur = null;
        double spacing = f.Spacing, scale = f.Scale;
        var joins = f.Props.Ligatures is { } mode && (mode.StartsWith("standard", StringComparison.Ordinal) || mode == "all");
        for (var i = from; i < to; i++)
        {
            var c = text[i];
            var level = levels?[i] ?? 0;
            var kind = f.Hidden ? PieceKind.Hidden : c switch
            {
                Paragraph.Tab => PieceKind.Tab,
                Paragraph.LineBreak or Paragraph.PageBreak or Paragraph.ColumnBreak => PieceKind.Break,
                Paragraph.Object => PieceKind.Object,
                _ => PieceKind.Text,
            };
            if (kind != PieceKind.Text)
            {
                if (kind == PieceKind.Object)
                {
                    var o = ObjectPiece(x, p, f, faces, i, advances);
                    o.Start = i;
                    o.End = i + 1;
                    o.Level = level;
                    pieces.Add(o);
                    cur = null;
                    continue;
                }
                if (cur is null || cur.Kind != kind || cur.Level != level) Begin(faces[Script.Ascii], kind, f.Size, level, i);
                cur!.End = i + 1;
                continue;
            }
            int code = c;
            var wide = char.IsHighSurrogate(c) && i + 1 < to && char.IsLowSurrogate(text[i + 1]);
            if (wide) code = char.ConvertToUtf32(c, text[i + 1]);
            var size = SizeOf(f, out var small);
            if (f.Caps || f.SmallCaps)
            {
                var upper = wide ? code : char.ToUpperInvariant(c);
                // spaces are made smaller with the letters, digits and signs are not
                if (f.SmallCaps && !f.Caps && (upper != code || c == ' ')) size = small;
                code = upper;
            }
            if (c is Paragraph.NoBreakHyphen) code = '-';
            if (c is Paragraph.SoftHyphen or '\u200B' or '\u200C' or '\u200D' or '\u200E' or '\u200F' or '\u2060' or '\uFEFF')
            {
                // without width; a soft hyphen shows only where a line breaks at it
                if (cur is null || cur.Kind != PieceKind.Text) Begin(faces[Script.Ascii], PieceKind.Text, size, level, i);
                cur!.End = i + 1;
                continue;
            }
            var script = ScriptOf(c, f);
            var face = faces[script];
            var pair = false;
            if (c is >= '\u0621' and <= '\u064A' && ArabicLetters.Shape(text, i, out pair) is var form && form != c && face.GlyphOf(form) != 0) code = form;
            else pair = false;
            if (script == Script.Complex) size = f.SizeComplex * size / f.Size;
            var g = face.GlyphOf(code);
            if (g == 0)
            {
                if (c is '\u00A0' or '\u202F') g = face.GlyphOf(' ');
                else
                {
                    var other = FontLibrary.For(face, code);
                    if (!ReferenceEquals(other, face)) (face, g) = (other, other.GlyphOf(code));
                }
            }
            if (cur is null || cur.Kind != PieceKind.Text || !ReferenceEquals(cur.Face, face) || cur.Size != size || cur.Level != level) Begin(face, PieceKind.Text, size, level, i);
            glyphs[i] = g;
            advances[i] = (float)(face.Advance(g) * size * scale + spacing);
            if (f.Kerning && i > cur!.Start && i > 0 && (c != ' ' && text[i - 1] != ' ' || face.KernsSpaces(joins)) && glyphs[i - 1] is not 0 and not ShapedText.Joined)
                advances[i - 1] += (float)(face.Kern(glyphs[i - 1], g, joins) * size * scale);
            if (wide || pair && i + 1 < to) glyphs[++i] = ShapedText.Joined;
            cur!.End = i + 1;
        }
        if (joins && spacing == 0 && levels is null) Join(f, glyphs, advances, pieces, from, to);

        void Begin(FontFace face, PieceKind kind, double size, byte level, int at)
        {
            cur = PieceFor(f, face, kind, size);
            cur.Start = at;
            cur.Level = level;
            pieces.Add(cur);
        }
    }

    /// <summary>Puts ligatures in for the letters of a run; the caret still goes between the letters, each has an equal part of the width.</summary>
    private static void Join(RunFormat f, ushort[] glyphs, float[] advances, List<Piece> pieces, int from, int to)
    {
        for (var k = pieces.Count - 1; k >= 0 && pieces[k].End > from; k--)
        {
            var p = pieces[k];
            if (p.Kind != PieceKind.Text || p.Shown is not null) continue;
            for (var i = Math.Max(p.Start, from); i < Math.Min(p.End, to) - 1; i++)
            {
                var n = p.Face.Ligature(glyphs.AsSpan(i, Math.Min(p.End, to) - i), out var g);
                if (n < 2) continue;
                double scale = p.Size * f.Scale;
                var part = (float)(p.Face.Advance(g) * scale / n);
                var after = 0f;
                if (f.Kerning)
                {
                    // the neighbors are kerned with the ligature instead of its letters
                    if (i > p.Start && glyphs[i - 1] is not 0 and not ShapedText.Joined) advances[i - 1] += (float)((p.Face.Kern(glyphs[i - 1], g, true) - p.Face.Kern(glyphs[i - 1], glyphs[i], true)) * scale);
                    if (i + n < p.End && glyphs[i + n] is not 0 and not ShapedText.Joined) after = (float)(p.Face.Kern(g, glyphs[i + n], true) * scale);
                }
                for (var j = i; j < i + n; j++) (glyphs[j], advances[j]) = (j == i ? g : ShapedText.Joined, part);
                advances[i + n - 1] += after;
                i += n - 1;
            }
        }
    }

    /// <summary>The size letters are drawn with: 65 % for superscript, 80 % for small capitals, both to half a point (as Word does).</summary>
    private static double SizeOf(RunFormat f, out double smallCaps)
    {
        var size = f.Superscript || f.Subscript ? Half(f.Size * 0.65) : f.Size;
        smallCaps = Half(size * 0.8);
        return size;

        static double Half(double v) => Math.Max(0.5, Math.Round(v * 2, MidpointRounding.AwayFromZero) / 2);
    }

    private static Piece PieceFor(RunFormat f, FontFace face, PieceKind kind, double size)
    {
        double raise = f.Raise, full = f.Size;
        // superscript does not make the line higher: its letters count with their full size on the baseline
        double asc = (face.Ascent + face.LineGap) * full, desc = face.Descent * full;
        if (face.IsEastAsian)
        {
            // three tenths more height, half of it above, instead of the font's own line gap
            var more = 0.15 * (face.Ascent + face.Descent) * full;
            (asc, desc) = (face.Ascent * full + more, desc + more);
        }
        var script = f.Superscript ? Math.Min(0.35, face.SuperscriptOffset) * full : f.Subscript ? -Math.Min(0.09, face.SubscriptOffset) * full : 0;
        var border = f.Props.Border is { Visible: true } b ? BorderMath.Thickness(b) + b.Space : 0;
        return new Piece { Format = f, Face = face, Kind = kind, Size = size, Raise = raise + script, Ascent = asc + raise + border, Descent = desc - raise + border };
    }

    // ───────────── objects ─────────────

    private static Piece ObjectPiece(LayoutContext x, Paragraph p, RunFormat f, Faces faces, int at, float[] advances)
    {
        var piece = PieceFor(f, faces[Script.Ascii], PieceKind.Object, SizeOf(f, out _));
        switch (p.ObjectAtOffset(at))
        {
            case NoteReference r when !r.CustomMark: return Shown(x.Notes.Of(r.Endnote, r.Id));
            case NoteNumber n: return Shown(int.TryParse(x.Story.Id.Key, out var id) ? x.Notes.Of(n.Endnote, id) : "");
            case UnknownObject u when u.Shown.Length > 0: return Shown(u.Shown);
            case MathObject m:
                // alone in its paragraph an equation is set like one of its own line, whatever the file calls it
                if (m.Display || p.Text.AsSpan().Trim(' ').Length == 1) piece.Fit = width => x.Math.Create(m.Xml, f.Size, ColorOf(f.Color), true, width);
                else
                {
                    piece.Drawing = x.Math.Create(m.Xml, f.Size, ColorOf(f.Color), false, double.PositiveInfinity);
                    if (x.Math is MathFactory factory && piece.Drawing is MathPiece { } whole && factory.CreateSegments(whole.Equation, f.Size, ColorOf(f.Color)) is { Count: > 1 } parts) piece.Segments = parts;
                }
                break;
            case DrawingObject d when DrawingPlace.Of(d) is { Inline: true } place:
                piece.Drawing = DrawingPlace.Create(x, d, place);
                break;
        }
        if (piece.Drawing is { } g)
        {
            piece.Raise = f.Raise;
            piece.Ascent = g.Baseline + f.Raise;
            piece.Descent = g.Height - g.Baseline - f.Raise;
            advances[at] = (float)g.Width;
        }
        return piece;

        Piece Shown(string s)
        {
            var sub = Substituted(f, s, out var q);
            q.Shown = sub;
            advances[at] = (float)sub.Width;
            return q;
        }
    }

    internal static WpfColor ColorOf(Rgba? c) => c is { } v ? WpfColor.FromArgb(v.A, v.R, v.G, v.B) : WpfColor.FromRgb(0, 0, 0);

    internal static Substitute Substituted(RunFormat f, string s, out Piece piece)
    {
        var size = SizeOf(f, out _);
        var faces = new Faces(f);
        var face = faces[Script.Ascii];
        foreach (var c in s)
            if (face.GlyphOf(c) == 0) face = FontLibrary.For(face, c);
        piece = PieceFor(f, face, PieceKind.Text, size);
        var glyphs = new ushort[s.Length];
        var advances = new float[s.Length];
        for (var i = 0; i < s.Length; i++)
        {
            glyphs[i] = face.GlyphOf(f.Caps ? char.ToUpperInvariant(s[i]) : s[i]);
            advances[i] = (float)(face.Advance(glyphs[i]) * size * f.Scale + f.Spacing);
        }
        return new Substitute(s, glyphs, advances);
    }

    // ───────────── lists ─────────────

    /// <summary>The number in the format of the paragraph mark with the level's own format on top.</summary>
    private static ShapedLabel ShapeLabel(LayoutContext x, string label, ParaFormat format, Paragraph p, TableContext? table)
    {
        var level = format.List!;
        // underlines of the paragraph mark do not go over to the number
        var under = p.MarkProps with { Underline = null, UnderlineColor = null };
        var f = x.Styles.Resolve(under.With(level.Run), format.StyleId, table);
        var glyphs = new ushort[label.Length];
        var advances = new float[label.Length];
        var pieces = new List<Piece>();
        if (level.PictureBullet is { } picture && x.Document.Numbering.Pictures.GetValueOrDefault(picture) is { } bullet && DrawingPlace.Of(bullet) is { Width: > 0, Height: > 0 } place)
        {
            // as high as a capital letter with some room, whatever size the file gives it
            double h = f.Size * 0.83, w = h * place.Width / place.Height;
            var before = x.Story;
            x.Story = new Story { Id = before.Id, Part = x.Document.Numbering.Part, Blocks = [] };
            var piece = PieceFor(f, Faces.Of(f, Script.Ascii), PieceKind.Object, f.Size);
            piece.End = label.Length;
            piece.Drawing = DrawingPlace.Create(x, bullet, place, new Size(w, h));
            x.Story = before;
            return new ShapedLabel { Text = label, Pieces = [piece], Glyphs = glyphs, Advances = [(float)w], Width = w, Level = level };
        }
        var temp = new Paragraph { Text = label, Runs = [new RunSpan(label.Length, RunProps.Empty)] };
        if (label.Length > 0) ShapeRun(x, temp, f, 0, label.Length, glyphs, advances, null, pieces);
        return new ShapedLabel { Text = label, Pieces = [.. pieces], Glyphs = glyphs, Advances = advances, Width = advances.Sum(a => (double)a), Level = level };
    }

    // ───────────── fonts ─────────────

    private static Script ScriptOf(char c, RunFormat f)
    {
        // digits in text from right to left are set in the Latin font
        if (f.Props.RightToLeft == true && c is >= '0' and <= '9') return Script.Ascii;
        if (f.Props.RightToLeft == true || f.Props.ComplexScript == true) return Script.Complex;
        if (c < 0x80) return Script.Ascii;
        if (c < 0x0590) return f.Props.Fonts?.Hint == "eastAsia" && IsAmbiguous(c) ? Script.EastAsian : Script.High;
        if (Bidi.IsRightToLeft(c) || c is >= '\u0900' and <= '\u109F' or >= '\u1780' and <= '\u17FF') return Script.Complex;
        if (c is >= '\u1100' and <= '\u11FF' or >= '\u2E80' and <= '\uD7FF' or >= '\uF900' and <= '\uFAFF' or >= '\uFE30' and <= '\uFE4F' or >= '\uFF00' and <= '\uFFEF') return Script.EastAsian;
        if (c is >= '\uE000' and <= '\uF8FF') return Script.Ascii;
        return f.Props.Fonts?.Hint == "eastAsia" && c is >= '\u2000' and <= '\u2E7F' ? Script.EastAsian : Script.High;
    }

    /// <summary>Latin-1 signs and Greek / Cyrillic, which East Asian fonts also have (drawn with them only when the run asks for it).</summary>
    private static bool IsAmbiguous(char c) => c is '\u00A1' or '\u00A4' or '\u00A7' or '\u00A8' or '\u00AA' or '\u00AD' or '\u00AF' or >= '\u00B0' and <= '\u00B4' or >= '\u00B6' and <= '\u00BA' or >= '\u00BC' and <= '\u00BF'
        or '\u00D7' or '\u00F7' or >= '\u02B0' and <= '\u04FF';

    /// <summary>The font files a run uses, looked up when a script first appears.</summary>
    private struct Faces(RunFormat f)
    {
        private FontFace? _ascii, _high, _east, _complex;

        public FontFace this[Script s] => s switch
        {
            Script.Ascii => _ascii ??= Of(f, s), Script.High => _high ??= Of(f, s), Script.EastAsian => _east ??= Of(f, s), _ => _complex ??= Of(f, s),
        };

        public static FontFace Of(RunFormat f, Script s) => s switch
        {
            Script.Ascii => FontLibrary.Get(f.Ascii, f.Bold, f.Italic),
            Script.High => FontLibrary.Get(f.HAnsi, f.Bold, f.Italic),
            Script.EastAsian => FontLibrary.Get(f.EastAsia, f.Bold, f.Italic),
            _ => FontLibrary.Get(f.Complex, f.BoldComplex, f.ItalicComplex),
        };
    }
}
