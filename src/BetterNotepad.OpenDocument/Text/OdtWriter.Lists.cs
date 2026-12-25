using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtWriter
{
    /// <summary>A definition of Word as it is written: lists that change a level have a style of their own.</summary>
    private sealed class ListStyle(string name, int numId, bool shared, string? shown)
    {
        public string Name { get; } = name;
        public int NumId { get; } = numId;
        public string? Shown { get; } = shown;
        /// <summary>Used by a named style or a header: it has to stand in styles.xml.</summary>
        public bool Shared { get; set; } = shared;
    }

    private readonly Dictionary<string, ListStyle> _lists = new(StringComparer.Ordinal);

    /// <summary>Styles of headings that the outline numbers.</summary>
    private readonly HashSet<string> _outlineStyles = new(StringComparer.Ordinal);
    private int? _outlineDefinition;
    private int _outlineNum;

    /// <summary>Which lists count through the same levels: definition and changed levels.</summary>
    private string KeyOf(int numId)
    {
        var n = _document.Numbering.Lists[numId];
        return $"{_document.Numbering.DefinitionOf(numId)?.Id}|{string.Concat(n.LevelOverrides.OrderBy(o => o.Key).Select(o => o.Key + o.Value.Raw))}";
    }

    private string ListName(int numId, bool shared)
    {
        var key = KeyOf(numId);
        if (!_lists.TryGetValue(key, out var list))
        {
            // a numbering style of Word keeps its name
            var link = _document.Numbering.DefinitionOf(numId)?.StyleLink ?? _document.Numbering.DefinitionOf(numId)?.NumStyleLink;
            var shown = link is not null && _document.Styles.Get(link) is { Kind: StyleKind.Numbering } s ? s.Name : null;
            _lists[key] = list = new ListStyle(shown is null ? "WWNum" + N(_lists.Count + 1) : OdfStyle.Encode(shown), numId, shared || shown is not null, shown);
        }
        list.Shared |= shared;
        return list.Name;
    }

    private string ListsXml(bool shared)
    {
        var sb = new StringBuilder();
        // writing one may bring no others
        foreach (var l in _lists.Values.Where(l => l.Shared == shared).ToList())
        {
            sb.Append($"<text:list-style style:name=\"{A(l.Name)}\"{(l.Shown is null || l.Shown == l.Name ? "" : $" style:display-name=\"{A(l.Shown)}\"")}>");
            for (var i = 0; i < 9; i++)
                if (_document.Numbering.Level(l.NumId, i) is { } level) sb.Append(LevelXml(level, l.NumId, "text:list-level-style-"));
            sb.Append("</text:list-style>");
        }
        return sb.ToString();
    }

    // ───────────── headings ─────────────

    /// <summary>Headings numbered through one definition, each style by its own level, are what OpenDocument calls the outline.</summary>
    private void FindOutline()
    {
        for (var i = 1; i <= 9; i++)
        {
            if (_document.Styles.ByName($"heading {i}") is not { } s) continue;
            var f = _document.Styles.Resolve(ParaProps.Empty with { Style = s.Id });
            if (f.NumId <= 0 || f.NumLevel != i - 1 || f.OutlineLevel != i - 1) continue;
            var definition = _document.Numbering.DefinitionOf(f.NumId)?.Id;
            _outlineDefinition ??= definition;
            if (definition != _outlineDefinition) continue;
            _outlineNum = f.NumId;
            _outlineStyles.Add(s.Id);
        }
    }

    private string OutlineXml()
    {
        var sb = new StringBuilder("<text:outline-style style:name=\"Outline\">");
        for (var i = 1; i <= 10; i++)
        {
            var style = _document.Styles.ByName($"heading {i}");
            if ((style is null || _outlineStyles.Contains(style.Id)) && _outlineDefinition is not null && i <= 9 && _document.Numbering.Level(_outlineNum, i - 1) is { } level) sb.Append(LevelXml(level, _outlineNum, "text:outline-level-style"));
            else sb.Append($"<text:outline-level-style text:level=\"{i}\" style:num-format=\"\"><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\"><style:list-level-label-alignment text:label-followed-by=\"nothing\"/></style:list-level-properties></text:outline-level-style>");
        }
        return sb.Append("</text:outline-style>").ToString();
    }

    // ───────────── levels ─────────────

    /// <summary>style:num-format, and whether letters go aa, bb, cc.</summary>
    private static (string Format, bool Sync) NumFormat(string word) => word switch
    {
        "decimal" or "decimalZero" => ("1", false), "lowerLetter" => ("a", true), "upperLetter" => ("A", true), "lowerRoman" => ("i", false), "upperRoman" => ("I", false), "none" => ("", false), "ordinal" => ("1st", false), "cardinalText" => ("One", false),
        "ordinalText" => ("First", false), "decimalEnclosedCircle" => ("①, ②, ③, ...", false), _ => ("1", false),
    };

    private string LevelXml(NumberLevel l, int numId, string element)
    {
        var number = l.Index + 1;
        var sb = new StringBuilder();
        var outline = !element.EndsWith('-');
        var bullet = l.Format == "bullet" && !outline;
        var picture = bullet && l.PictureBullet is { } id && _document.Numbering.Pictures.TryGetValue(id, out var drawing) ? BulletPicture(drawing) : null;
        element += outline ? "" : picture is not null ? "image" : bullet ? "bullet" : "number";
        sb.Append($"<{element} text:level=\"{number}\"");
        if (picture is not null) sb.Append($" xlink:href=\"{A(picture.Value.Href)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"");
        else if (bullet) sb.Append($" text:bullet-char=\"{A(l.Text.Length == 0 ? " " : l.Text)}\"");
        else
        {
            var (format, sync) = l.Text.Contains('%') || l.Format == "none" ? NumFormat(l.Format) : ("", false);
            int first = l.Text.IndexOf('%'), last = l.Text.LastIndexOf('%');
            var prefix = first < 0 ? l.Text : l.Text[..first];
            var suffix = first < 0 || last + 2 > l.Text.Length ? "" : l.Text[(last + 2)..];
            var shown = Enumerable.Range(1, 9).Count(i => l.Text.Contains($"%{i}"));
            if (l.Text.Length > 0) sb.Append($" loext:num-list-format=\"{A(System.Text.RegularExpressions.Regex.Replace(l.Text, "%([1-9])", "%$1%"))}\"");
            if (prefix.Length > 0) sb.Append($" style:num-prefix=\"{A(prefix)}\"");
            if (suffix.Length > 0) sb.Append($" style:num-suffix=\"{A(suffix)}\"");
            sb.Append($" style:num-format=\"{format}\"{(sync ? " style:num-letter-sync=\"true\"" : "")}");
            if (l.Start != 1) sb.Append($" text:start-value=\"{Math.Max(0, l.Start)}\"");
            if (shown > 1) sb.Append($" text:display-levels=\"{Math.Min(shown, number)}\"");
        }
        var left = (l.Para.IndentStart ?? 0) / 20.0;
        var indent = (l.Para.IndentFirst ?? 0) / 20.0;
        var align = l.Align switch { ParaAlign.Center => " fo:text-align=\"center\"", ParaAlign.Right => " fo:text-align=\"end\"", _ => "" };
        var tab = l.Suffix == "tab" && l.Para.Tabs?.Items.FirstOrDefault(t => t.Kind != "clear") is { Position: > 0 } stop ? $" text:list-tab-stop-position=\"{TwipsToPt(stop.Position)}\"" : "";
        var size = picture is { } p ? $" style:vertical-pos=\"middle\" style:vertical-rel=\"line\" fo:width=\"{Pt(p.Width)}\" fo:height=\"{Pt(p.Height)}\"" : "";
        sb.Append($"><style:list-level-properties{align}{size} text:list-level-position-and-space-mode=\"label-alignment\"><style:list-level-label-alignment text:label-followed-by=\"{l.Suffix switch { "space" => "space", "nothing" => "nothing", _ => "listtab" }}\"{tab}"
            + $" fo:text-indent=\"{Pt(indent)}\" fo:margin-left=\"{Pt(left)}\"/></style:list-level-properties>");
        if (picture is null) sb.Append(TextProperties(l.Run, null, null, (l.Run.Size ?? 24) / 2.0));
        return sb.Append($"</{element}>").ToString();
    }

    private (string Href, double Width, double Height)? BulletPicture(DrawingObject drawing)
    {
        var x = drawing.Xml;
        var id = x.Descendant("v:imagedata")?["r:id"] ?? x.Descendant("a:blip")?["r:embed"];
        if (id is null || Media(_document.Numbering.Part ?? "word/numbering.xml", id) is not { } m) return null;
        double width = 10, height = 10;
        if (x.Descendant("v:shape")?["style"] is { } style)
            foreach (var part in style.Split(';'))
            {
                var pair = part.Split(':');
                if (pair.Length == 2 && Points(pair[1].Trim()) is { } v && pair[0].Trim() == "width") width = v;
                else if (pair.Length == 2 && Points(pair[1].Trim()) is { } h && pair[0].Trim() == "height") height = h;
            }
        return (_to.AddPicture(m.Data, m.Extension, m.Type), width, height);
    }
}
