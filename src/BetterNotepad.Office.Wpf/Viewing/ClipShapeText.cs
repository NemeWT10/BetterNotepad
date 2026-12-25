using System.Globalization;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>Between the text of a shape and what is on the clipboard.</summary>
internal static class ClipShapeText
{
    /// <summary>A part of a shape's text with the looks one sees, for other programs.</summary>
    public static ClipContent Of(DrawingText text, IEditableText layout, TextSpot from, TextSpot to)
    {
        var content = new ClipContent { Inline = from.Paragraph == to.Paragraph };
        var looks = layout.LooksOf(from, to);
        for (var i = from.Paragraph; i <= to.Paragraph; i++)
        {
            var p = new ClipParagraph { Align = layout.AlignOf(i) switch { "ctr" => ClipAlign.Center, "r" => ClipAlign.Right, "just" => ClipAlign.Justify, _ => ClipAlign.Left } };
            if (text.HasBullet(i)) (p.List, p.Level) = (text.IsNumbered(i) ? ClipList.Number : ClipList.Bullet, Math.Clamp(text.LevelOf(i), 0, 8));
            foreach (var (a, b, l) in looks)
                if (a.Paragraph == i && b.Offset > a.Offset)
                    p.Runs.Add(new ClipRun(text.Paragraphs[i].Text[a.Offset..b.Offset], new ClipLook
                    {
                        Bold = l.Bold, Italic = l.Italic, Underline = l.Underline != "none", Strike = l.Strike, Superscript = l.Baseline > 0, Subscript = l.Baseline < 0, Font = l.Font, Size = l.Size,
                        // white letters of a dark shape would not be seen on the white page of another program
                        Color = l.Color.Luma > 0.92 ? null : l.Color,
                    }));
            content.Blocks.Add(p);
        }
        return content;
    }

    /// <summary>
    /// Text from elsewhere as a piece for a shape. It takes the look of its place, only bold, italic and the like and colors that mean
    /// something stay; with <paramref name="keep"/> fonts, sizes and all colors stay too. Code always keeps its look. Tables become lines with
    /// tabs, pictures stay behind.
    /// </summary>
    /// <param name="look">The look at the place it goes to.</param>
    public static IReadOnlyList<ShapeTextParagraph> PieceOf(ClipContent content, DrawingText target, string look, bool keep)
    {
        var made = new List<ShapeTextParagraph>();
        foreach (var b in content.Blocks)
            if (b is ClipParagraph p) made.Add(Paragraph(p));
            else if (b is ClipTable t)
                foreach (var row in t.Rows) made.Add(new ShapeTextParagraph("", Parts(string.Join('\t', row.Cells.Select(static c => Flat(c.Blocks))), look), ""));
        // the empty line many programs put behind the last paragraph
        while (made.Count > 1 && made[^1].Text.Length == 0) made.RemoveAt(made.Count - 1);
        return made;

        ShapeTextParagraph Paragraph(ClipParagraph p)
        {
            var parts = new List<ShapeTextPart>();
            foreach (var r in p.Runs)
            {
                var l = r.Look;
                var all = keep || l.Code;
                bool? Set(bool on) => on || all ? on : null;
                var changed = target.Changed(look, new LetterChange
                {
                    Bold = Set(l.Bold), Italic = Set(l.Italic), Underline = l.Underline && l.Link is null ? "sng" : all ? "none" : null, Strike = Set(l.Strike),
                    Baseline = l.Superscript ? 0.3 : l.Subscript ? -0.25 : all ? 0 : null, Font = all ? l.Font ?? (l.Code ? "Consolas" : null) : null, Size = all ? l.Size : null,
                    Color = l.Color is { } c && l.Link is null && (all || c.Luma is > 0.16 and < 0.92) ? new ObjectColor(c) : null,
                });
                parts.AddRange(Parts(r.Text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Replace('\v', '\n'), changed));
            }
            return new ShapeTextParagraph(Properties(p, keep), parts, "");
        }
    }

    /// <summary>Text of one look; "\n" is a line break.</summary>
    private static List<ShapeTextPart> Parts(string text, string look)
    {
        var parts = new List<ShapeTextPart>();
        foreach (var (i, line) in text.Split('\n').Index())
        {
            if (i > 0) parts.Add(new ShapeTextPart(ShapeTextPartKind.Break, "\n", look));
            var clean = new string([.. line.Where(static c => c >= ' ' || c == '\t')]);
            if (clean.Length > 0) parts.Add(new ShapeTextPart(ShapeTextPartKind.Run, clean, look));
        }
        return parts;
    }

    private static string Properties(ClipParagraph p, bool keep)
    {
        var inside = p.List switch
        {
            ClipList.Bullet => "<a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/>",
            ClipList.Number => "<a:buFont typeface=\"+mj-lt\"/><a:buAutoNum type=\"" + p.NumberFormat switch { "lowerLetter" => "alphaLcPeriod", "upperLetter" => "alphaUcPeriod", "lowerRoman" => "romanLcPeriod", "upperRoman" => "romanUcPeriod", _ => "arabicPeriod" }
                + (p.Start > 1 ? string.Create(CultureInfo.InvariantCulture, $"\" startAt=\"{p.Start}\"/>") : "\"/>"),
            _ => "",
        };
        var tag = "";
        if (p.List != ClipList.None) tag = string.Create(CultureInfo.InvariantCulture, $" marL=\"{(p.Level + 1) * 171450}\"{(p.Level > 0 ? $" lvl=\"{Math.Clamp(p.Level, 0, 8)}\"" : "")} indent=\"-171450\"");
        if (p.Align is { } align && (keep || align != ClipAlign.Left)) tag += " algn=\"" + align switch { ClipAlign.Center => "ctr", ClipAlign.Right => "r", ClipAlign.Justify => "just", _ => "l" } + "\"";
        return tag.Length + inside.Length == 0 ? "" : inside.Length == 0 ? $"<a:pPr{tag}/>" : $"<a:pPr{tag}>{inside}</a:pPr>";
    }

    private static string Flat(IEnumerable<ClipBlock> blocks) => string.Join(' ', blocks.Select(static b => b switch
    {
        ClipParagraph p => string.Concat(p.Runs.Select(static r => r.Text)).Replace('\n', ' '), ClipTable t => string.Join(' ', t.Rows.SelectMany(static r => r.Cells).Select(static c => Flat(c.Blocks))), _ => "",
    }));
}
