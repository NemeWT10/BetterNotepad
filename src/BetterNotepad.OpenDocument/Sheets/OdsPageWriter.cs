using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>Print settings of the sheets as page layouts and master pages.</summary>
internal sealed class OdsPageWriter(OdsWriter book)
{
    private readonly OdfAutoStyles _auto = new("M");
    private readonly StringBuilder _masters = new();
    private readonly Dictionary<(PageSetup, int), string> _known = [];

    public string LayoutsXml => _auto.Xml;

    public string MastersXml => _masters.ToString();

    /// <summary>The master page of a sheet.</summary>
    public string Of(Worksheet s)
    {
        var page = s.Page;
        if (_known.TryGetValue((page, 0), out var known)) return known;
        var name = _known.Count == 0 ? "Default" : "PageStyle_5f_" + _known.Count.ToString(CultureInfo.InvariantCulture);
        _masters.Append($"<style:master-page style:name=\"{name}\"{(_known.Count == 0 ? "" : $" style:display-name=\"{OdfStyle.Decode(name)}\"")} style:page-layout-name=\"{Layout(page)}\">")
            .Append(Part("header", page.OddHeader, true)).Append(Part("header-left", page.EvenHeader, page.DifferentOddEven)).Append(page.DifferentFirst ? Part("header-first", page.FirstHeader, true) : "")
            .Append(Part("footer", page.OddFooter, true)).Append(Part("footer-left", page.EvenFooter, page.DifferentOddEven)).Append(page.DifferentFirst ? Part("footer-first", page.FirstFooter, true) : "").Append("</style:master-page>");
        return _known[(page, 0)] = name;
    }

    private string Layout(PageSetup p)
    {
        static string Pt(double inches) => OdfUnits.Pt(Math.Max(0, inches) * 72);
        bool header = p.OddHeader is { Length: > 0 } || p.EvenHeader is { Length: > 0 } || p.FirstHeader is { Length: > 0 }, footer = p.OddFooter is { Length: > 0 } || p.EvenFooter is { Length: > 0 } || p.FirstFooter is { Length: > 0 };
        // the header takes the room between its own margin and that of the cells
        double top = header ? Math.Min(p.Header, p.Top) : p.Top, bottom = footer ? Math.Min(p.Footer, p.Bottom) : p.Bottom;
        var size = "";
        var paper = Array.Find(OdsPage.Papers, x => x.Id == p.Paper);
        if (paper.Id > 0 && !p.IsDefaultPaper)
        {
            var (w, h) = p.Landscape ? (paper.Height, paper.Width) : (paper.Width, paper.Height);
            size = $" fo:page-width=\"{OdfUnits.N(w)}mm\" fo:page-height=\"{OdfUnits.N(h)}mm\"";
        }
        var scale = !p.FitToPage ? p.Scale == 100 ? " style:scale-to=\"100%\"" : $" style:scale-to=\"{p.Scale}%\"" : $" style:scale-to-X=\"{p.FitWidth}\" style:scale-to-Y=\"{p.FitHeight}\"";
        var print = string.Join(' ', new[] { p.Headings ? "headers" : "", p.GridLines ? "grid" : "", p.Notes is null ? "" : "annotations", "objects", "charts", "drawings", "zero-values" }.Where(static x => x.Length > 0));
        var center = (p.CenterHorizontally, p.CenterVertically) switch { (true, true) => " style:table-centering=\"both\"", (true, false) => " style:table-centering=\"horizontal\"", (false, true) => " style:table-centering=\"vertical\"", _ => "" };
        if (p.BlackAndWhite || p.Draft || p.Errors != PrintedErrors.Displayed) book.Losses.Add(LossKind.PrintSettings);
        var inside = $"<style:page-layout-properties{size} style:print-orientation=\"{(p.Landscape ? "landscape" : "portrait")}\" fo:margin-top=\"{Pt(top)}\" fo:margin-bottom=\"{Pt(bottom)}\" fo:margin-left=\"{Pt(p.Left)}\" fo:margin-right=\"{Pt(p.Right)}\""
            + $" style:print-page-order=\"{(p.OverThenDown ? "ltr" : "ttb")}\" style:first-page-number=\"{(p.FirstPage is { } first and >= 0 ? first.ToString(CultureInfo.InvariantCulture) : "continue")}\"{scale}{center} style:print=\"{print}\"/>"
            + $"<style:header-style>{(header ? $"<style:header-footer-properties fo:min-height=\"{Pt(p.Top - top)}\" fo:margin-left=\"0pt\" fo:margin-right=\"0pt\" fo:margin-bottom=\"0pt\"/>" : "")}</style:header-style><style:footer-style>{(footer ? $"<style:header-footer-properties fo:min-height=\"{Pt(p.Bottom - bottom)}\" fo:margin-left=\"0pt\" fo:margin-right=\"0pt\" fo:margin-top=\"0pt\"/>" : "")}</style:footer-style>";
        return _auto.Add("pm", inside, name => $"<style:page-layout style:name=\"{name}\">{inside}</style:page-layout>");
    }

    // ───────────── header and footer ─────────────

    /// <summary>Letters nobody changed: no name, so that one that is named is written, whatever it is.</summary>
    private static readonly CellFont Plain = CellFont.Default with { Name = "" };

    private string Part(string element, string? text, bool on)
    {
        if (!on || string.IsNullOrEmpty(text)) return $"<style:{element} style:display=\"false\"/>";
        // text without a sign in front stands in the middle
        var parts = new[] { new StringBuilder(), new StringBuilder(), new StringBuilder() };
        var at = 1;
        var font = Plain;
        var plain = new StringBuilder();
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c != '&' || i + 1 >= text.Length)
            {
                if (c == '\n')
                {
                    Flush();
                    parts[at].Append("\n");
                }
                else if (c != '\r') plain.Append(c);
                continue;
            }
            c = text[++i];
            if (char.IsAsciiDigit(c))
            {
                var from = i;
                while (i + 1 < text.Length && i - from < 2 && char.IsAsciiDigit(text[i + 1])) i++;
                Look(font with { Size = Math.Clamp(int.Parse(text.AsSpan(from, i - from + 1), CultureInfo.InvariantCulture), 1, 409) });
                continue;
            }
            switch (char.ToUpperInvariant(c))
            {
                case '&': plain.Append('&'); break;
                case 'L': To(0); break;
                case 'C': To(1); break;
                case 'R': To(2); break;
                case 'P': Field("<text:page-number>1</text:page-number>"); break;
                case 'N': Field("<text:page-count>1</text:page-count>"); break;
                case 'D': Field("<text:date>???</text:date>"); break;
                case 'T': Field("<text:time>???</text:time>"); break;
                case 'A': Field("<text:sheet-name>???</text:sheet-name>"); break;
                case 'F': Field("<text:file-name text:display=\"name-and-extension\">???</text:file-name>"); break;
                // the folder is followed by the name
                case 'Z' when i + 2 < text.Length && text[i + 1] == '&' && text[i + 2] is 'F' or 'f':
                    Field("<text:file-name text:display=\"full\">???</text:file-name>");
                    i += 2;
                    break;
                case 'Z': Field("<text:file-name text:display=\"path\">???</text:file-name>"); break;
                case 'G': book.Losses.Add(LossKind.PrintSettings); break;
                case 'B': Look(font with { Bold = !font.Bold }); break;
                case 'I': Look(font with { Italic = !font.Italic }); break;
                case 'U': Look(font with { Underline = font.Underline == UnderlineKind.None ? UnderlineKind.Single : UnderlineKind.None }); break;
                case 'E': Look(font with { Underline = font.Underline == UnderlineKind.None ? UnderlineKind.Double : UnderlineKind.None }); break;
                case 'S': Look(font with { Strike = !font.Strike }); break;
                case 'K' when i + 6 < text.Length:
                    if (uint.TryParse(text.AsSpan(i + 1, 6), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var rgb)) Look(font with { Color = SheetColor.Rgb(rgb) });
                    i += 6;
                    break;
                case '"' when text.IndexOf('"', i + 1) is > 0 and var close:
                {
                    var name = text[(i + 1)..close];
                    var comma = name.LastIndexOf(',');
                    string family = comma < 0 ? name : name[..comma], face = comma < 0 ? "" : name[(comma + 1)..];
                    Look(font with { Name = family is "" or "-" ? font.Name : family, Bold = face.Contains("bold", StringComparison.OrdinalIgnoreCase) || face.Contains("pogrub", StringComparison.OrdinalIgnoreCase), Italic = face.Contains("italic", StringComparison.OrdinalIgnoreCase) || face.Contains("kursyw", StringComparison.OrdinalIgnoreCase) });
                    i = close;
                    break;
                }
            }
        }
        Flush();
        static string Paragraphs(StringBuilder s) => string.Concat(s.ToString().Split('\n').Select(static p => p.Length == 0 ? "<text:p/>" : $"<text:p>{p}</text:p>"));
        string Region(string name, StringBuilder s) => s.Length == 0 ? "" : $"<style:region-{name}>{Paragraphs(s)}</style:region-{name}>";
        return parts[0].Length + parts[1].Length + parts[2].Length == 0 ? $"<style:{element} style:display=\"false\"/>" : $"<style:{element}>{Region("left", parts[0])}{Region("center", parts[1])}{Region("right", parts[2])}</style:{element}>";

        void Write(string xml)
        {
            var look = (font.Name.Length > 0 ? $" fo:font-family=\"{XmlText.Attr(font.Name)}\"" : "") + (font.Size != Plain.Size ? $" fo:font-size=\"{OdfUnits.Pt(font.Size)}\"" : "") + (font.Bold ? " fo:font-weight=\"bold\"" : "") + (font.Italic ? " fo:font-style=\"italic\"" : "")
                + (font.Underline != UnderlineKind.None ? $" style:text-underline-style=\"solid\"{(font.Underline == UnderlineKind.Double ? " style:text-underline-type=\"double\"" : "")}" : "") + (font.Strike ? " style:text-line-through-style=\"solid\"" : "")
                + (font.Color.Kind == ColorKind.Rgb ? $" fo:color=\"#{font.Color.Value & 0xFFFFFF:x6}\"" : "");
            parts[at].Append(look.Length == 0 ? xml : $"<text:span text:style-name=\"{_auto.Style("text", "T", $"<style:text-properties{look}/>")}\">{xml}</text:span>");
        }

        void Flush()
        {
            if (plain.Length == 0) return;
            var sb = new StringBuilder();
            var blank = parts[at].Length == 0 || parts[at][^1] == '\n';
            OdfXml.AppendText(sb, plain.ToString(), ref blank);
            plain.Clear();
            Write(sb.ToString());
        }

        void Field(string xml)
        {
            Flush();
            Write(xml);
        }

        void Look(CellFont f)
        {
            Flush();
            font = f;
        }

        void To(int part)
        {
            Flush();
            at = part;
            font = Plain;
        }
    }
}
