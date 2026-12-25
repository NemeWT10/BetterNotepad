using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Rtf;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>What stands in a paragraph: runs, links, fields, notes, comments, marks.</summary>
internal sealed partial class RtfWriter
{
    private readonly List<int> _comments = [];
    private Dictionary<int, XElem>? _commentTexts, _footnoteTexts, _endnoteTexts;
    private Flow? _commentFlow, _footnoteFlow, _endnoteFlow;

    private static readonly HashSet<string> TextEffects = new(StringComparer.Ordinal) { "w14:glow", "w14:shadow", "w14:reflection", "w14:textOutline", "w14:textFill", "w14:scene3d", "w14:props3d" };

    private void Inline(Flow f, XElem e, ParaFormat format, RunFormat mark, XElem? change = null)
    {
        foreach (var c in e.Children)
        {
            switch (c.Name)
            {
                case "w:pPr" or "w:proofErr" or "w:permStart" or "w:permEnd" or "w:sdtPr" or "w:sdtEndPr" or "w:smartTagPr" or "w:customXmlPr" or "w:fldData": break;
                case "w:r": Run(f, c, format, mark, change); break;
                case "w:hyperlink":
                    _sb.Append("{\\field{\\*\\fldinst {HYPERLINK");
                    if (c["r:id"] is { } id && _package.RelById(f.Part, id) is { } rel)
                    {
                        _sb.Append(" \"");
                        RtfText.Append(_sb, rel.Target.Replace("\"", "%22", StringComparison.Ordinal));
                        _sb.Append('"');
                    }
                    if (c["w:anchor"] is { Length: > 0 } anchor)
                    {
                        _sb.Append(" \\\\l \"");
                        RtfText.Append(_sb, anchor);
                        _sb.Append('"');
                    }
                    _sb.Append("}}{\\fldrslt ");
                    Inline(f, c, format, mark, change);
                    _sb.Append("}}");
                    break;
                case "w:fldSimple":
                    _sb.Append("{\\field").Append(c.Bool("w:fldLock") == true ? "\\fldlock" : "").Append("{\\*\\fldinst {");
                    RtfText.Append(_sb, c["w:instr"] ?? "");
                    _sb.Append("}}{\\fldrslt ");
                    Inline(f, c, format, mark, change);
                    _sb.Append("}}");
                    break;
                case "w:ins" or "w:del" or "w:moveTo" or "w:moveFrom": Inline(f, c, format, mark, c); break;
                case "w:sdt":
                    if (c.Child("w:sdtPr") is { } control && control.Children.Any(static x => x.Name is "w:dropDownList" or "w:comboBox" or "w:date" or "w14:checkbox")) Lose(LossKind.FormControls);
                    if (c.Child("w:sdtContent") is { } inside) Inline(f, inside, format, mark, change);
                    break;
                case "w:smartTag" or "w:customXml" or "w:dir" or "w:bdo": Inline(f, c, format, mark, change); break;
                case "m:oMath" or "m:oMathPara": Equation(f, c, format); break;
                case "mc:AlternateContent":
                    if ((c.Child("mc:Choice") ?? c.Child("mc:Fallback")) is { } either) Inline(f, either, format, mark, change);
                    break;
                default: Mark(f, c); break;
            }
        }
    }

    /// <summary>Marks without width, in the text or between paragraphs.</summary>
    private void Mark(Flow f, XElem c)
    {
        switch (c.Name)
        {
            case "w:bookmarkStart" when c["w:name"] is { Length: > 0 } name:
                _bookmarks[c.Int("w:id") ?? 0] = name;
                _sb.Append("{\\*\\bkmkstart ");
                RtfText.Append(_sb, name);
                _sb.Append('}');
                break;
            case "w:bookmarkEnd" when _bookmarks.Remove(c.Int("w:id") ?? 0, out var ended):
                _sb.Append("{\\*\\bkmkend ");
                RtfText.Append(_sb, ended);
                _sb.Append('}');
                break;
            case "w:commentRangeStart" when HasComment(c.Int("w:id")): _sb.Append("{\\*\\atrfstart ").Append(c.Int("w:id")).Append('}'); break;
            case "w:commentRangeEnd" when HasComment(c.Int("w:id")): _sb.Append("{\\*\\atrfend ").Append(c.Int("w:id")).Append('}'); break;
        }
    }

    private readonly Dictionary<int, string> _bookmarks = [];

    // ───────────── runs ─────────────

    private void Run(Flow f, XElem r, ParaFormat format, RunFormat mark, XElem? change)
    {
        var rpr = r.Child("w:rPr");
        if (rpr is not null && rpr.Children.Any(static x => TextEffects.Contains(x.Name))) Lose(LossKind.TextEffects);
        var look = _doc.Styles.Resolve(f.Props.Run(rpr), format.StyleId, f.Table);
        var open = false;
        XElem? note = null;
        void Open()
        {
            if (open) return;
            _sb.Append('{');
            Look(look);
            Change(change);
            _sb.Append(' ');
            open = true;
        }
        void Close()
        {
            if (note is { } n)
            {
                note = null;
                Open();
                Note(n);
            }
            if (open) _sb.Append('}');
            open = false;
        }
        foreach (var c in r.Children)
        {
            switch (c.Name)
            {
                case "w:rPr" or "w:lastRenderedPageBreak" or "w:annotationRef": break;
                case "w:t" or "w:delText" or "w:instrText" or "w:delInstrText":
                    var text = c["xml:space"] == "preserve" ? c.Text : c.Text.Trim(' ', '\t', '\r', '\n');
                    if (text.Length == 0) break;
                    Open();
                    RtfText.Append(_sb, text.Replace("\r\n", " ", StringComparison.Ordinal).Replace('\r', ' ').Replace('\n', ' '));
                    break;
                case "w:fldChar":
                    Close();
                    FieldPart(f, c, format, mark);
                    break;
                case "w:tab": Open(); _sb.Append("\\tab "); break;
                case "w:cr": Open(); _sb.Append("\\line "); break;
                case "w:br":
                    Open();
                    _sb.Append(c["w:type"] switch { "page" => "\\page ", "column" => "\\column ", "textWrapping" when c["w:clear"] is { } clear and not "none" => clear switch { "left" => "\\lbr1 ", "right" => "\\lbr2 ", _ => "\\lbr3 " }, _ => "\\line " });
                    break;
                case "w:noBreakHyphen": Open(); _sb.Append("\\_"); break;
                case "w:softHyphen": Open(); _sb.Append("\\-"); break;
                case "w:sym" when int.TryParse(c["w:char"], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code) && code is > 0 and < 0xFFFE:
                    Open();
                    _sb.Append("{\\f").Append(_text.Font(c["w:font"] ?? "Symbol")).Append(' ');
                    RtfText.Append(_sb, [(char)code]);
                    _sb.Append('}');
                    break;
                case "w:ptab":
                    Open();
                    _sb.Append(c["w:leader"] switch { "dot" => "\\ptabldot", "hyphen" => "\\ptablminus", "underscore" => "\\ptabluscore", "middleDot" => "\\ptablmdot", _ => "\\ptablnone" })
                        .Append(c["w:relativeTo"] == "indent" ? "\\pindtabq" : "\\pmartabq").Append(c["w:alignment"] switch { "center" => 'c', "right" => 'r', _ => 'l' }).Append(' ');
                    break;
                case "w:footnoteReference" or "w:endnoteReference":
                    Open();
                    if (c.Bool("w:customMarkFollows") == true) note = c; // its mark is typed, and has to stand in front of it
                    else
                    {
                        _sb.Append("\\chftn ");
                        Note(c);
                    }
                    break;
                case "w:footnoteRef" or "w:endnoteRef": Open(); _sb.Append("\\chftn "); break;
                case "w:separator": Open(); _sb.Append("\\chftnsep "); break;
                case "w:continuationSeparator": Open(); _sb.Append("\\chftnsepc "); break;
                case "w:commentReference" when HasComment(c.Int("w:id")): Open(); Comment(c.Int("w:id")!.Value); break;
                case "w:drawing" or "w:pict" or "w:object": Open(); Drawing(f, c); break;
                case "mc:AlternateContent":
                    if (c.Child("mc:Choice")?.Children.FirstOrDefault(static x => x.Name is "w:drawing" or "w:pict") is { } drawing || (drawing = c.Child("mc:Fallback")?.Children.FirstOrDefault(static x => x.Name is "w:drawing" or "w:pict")) is not null)
                    {
                        Open();
                        Drawing(f, drawing!);
                    }
                    break;
                case "w:ruby":
                    if (c.Child("w:rubyBase") is not { } under) break;
                    Close();
                    Inline(f, under, format, mark, change);
                    break;
            }
        }
        Close();
    }

    // ───────────── fields ─────────────

    /// <summary>Begin, separate and end of a field may stand in different paragraphs; here it is one group around them.</summary>
    private void FieldPart(Flow f, XElem c, ParaFormat format, RunFormat mark)
    {
        switch (c["w:fldCharType"])
        {
            case "begin":
                f.Fields.Push(new Field { Paragraph = f.Paragraph });
                if (c.Child("w:ffData") is not null) Lose(LossKind.FormControls);
                _sb.Append("{\\field").Append(c.Bool("w:fldLock") == true ? "\\fldlock" : "").Append("{\\*\\fldinst ");
                break;
            case "separate" when f.Fields.TryPeek(out var open) && open.InCode:
                open.InCode = false;
                _sb.Append("}{\\fldrslt ");
                break;
            case "end" when f.Fields.Count > f.OuterFields:
                EndField(f, format, mark);
                break;
        }
    }

    private void EndField(Flow f, ParaFormat format, RunFormat mark)
    {
        var field = f.Fields.Pop();
        _sb.Append(field.InCode ? "}{\\fldrslt }}" : "}}");
        // the end of the group brings back the paragraph it began in
        if (field.Paragraph != f.Paragraph) Begin(f, format, mark);
    }

    // ───────────── notes and comments ─────────────

    private static Dictionary<int, XElem> ById(XElem root, string name) => root.ChildrenNamed(name).Where(static x => x["w:type"] is null or "normal").GroupBy(static x => x.Int("w:id") ?? 0).ToDictionary(static g => g.Key, static g => g.First());

    private Dictionary<int, XElem> Texts(string kind, ref Dictionary<int, XElem>? texts, ref Flow? flow)
    {
        if (texts is not null) return texts;
        if (_package.PartByKind(_doc.Part, kind) is not { } part) return texts = [];
        flow = Open(part, kind == "comments" ? RtfStoryKind.Comment : RtfStoryKind.Footnote);
        return texts = ById(XmlParser.Parse(flow.Source.Text), "w:" + kind[..^1]);
    }

    private void Note(XElem reference)
    {
        var end = reference.Name == "w:endnoteReference";
        var texts = end ? Texts("endnotes", ref _endnoteTexts, ref _endnoteFlow) : Texts("footnotes", ref _footnoteTexts, ref _footnoteFlow);
        if (!texts.TryGetValue(reference.Int("w:id") ?? 0, out var note)) return;
        _sb.Append(end ? "{\\footnote\\ftnalt " : "{\\footnote ");
        Text((end ? _endnoteFlow : _footnoteFlow)!, [.. Blocks(note)], "");
        _sb.Append('}');
    }

    private bool HasComment(int? id) => id is { } n && _doc.Comments.ContainsKey(n);

    private void Comment(int id)
    {
        var info = _doc.Comments[id];
        if (!Texts("comments", ref _commentTexts, ref _commentFlow).TryGetValue(id, out var text)) return;
        _sb.Append("{\\*\\atnid ");
        RtfText.Append(_sb, info.Initials);
        _sb.Append("}{\\*\\atnauthor ");
        RtfText.Append(_sb, info.Author);
        _sb.Append("}\\chatn {\\*\\annotation{\\*\\atnref ").Append(id).Append("}{\\*\\atndate ").Append(info.Date is { } d ? Date(d.ToString("s", CultureInfo.InvariantCulture)) : 0).Append('}');
        // an answer says how many comments back the one stands it belongs to
        if (info.ReplyTo is { } parent && _comments.IndexOf(parent) is >= 0 and var at) _sb.Append("{\\*\\atnparent -").Append(_comments.Count - at).Append('}');
        else if (info.ReplyTo is not null) Lose(LossKind.CommentReplies);
        if (info.Resolved) Lose(LossKind.CommentReplies);
        _comments.Add(id);
        Text(_commentFlow!, [.. Blocks(text)], "");
        _sb.Append('}');
    }

    // ───────────── equations ─────────────

    /// <summary>Elements of Office Math become groups of the same name with an m in front.</summary>
    private void Equation(Flow f, XElem e, ParaFormat format)
    {
        _sb.Append("{\\mmath{\\*\\m").Append(e.Local);
        foreach (var c in e.Children) Formula(f, c, format, false);
        _sb.Append("}}");
    }

    private void Formula(Flow f, XElem e, ParaFormat format, bool property)
    {
        if (e.Name == "m:r")
        {
            var how = e.Child("m:rPr");
            var normal = how?.Child("m:nor") is { } nor && nor.Bool("m:val") != false;
            // what the file does not say has to be said here: letters lean
            var style = how?.Child("m:sty")?["m:val"] switch { "p" => 0, "b" => 1, "bi" => 3, _ => 2 };
            var direct = f.Props.Run(e.Child("w:rPr"));
            if (!normal) direct = direct with { Italic = style >= 2, Bold = style is 1 or 3 };
            _sb.Append('{');
            Look(_doc.Styles.Resolve(direct, format.StyleId, f.Table));
            _sb.Append(" {\\mr");
            if (how?.Child("m:lit") is { } literal && literal.Bool("m:val") != false) W("mlit");
            if (normal) W("mnor");
            else W("mscr", how?.Child("m:scr")?["m:val"] switch { "script" => 1, "fraktur" => 2, "double-struck" => 3, "sans-serif" => 4, "monospace" => 5, _ => 0 }).Append("\\msty").Append(style);
            if (how?.Child("m:aln") is { } align && align.Bool("m:val") != false) W("maln");
            _sb.Append(' ');
            foreach (var t in e.ChildrenNamed("m:t")) RtfText.Append(_sb, t.Text);
            _sb.Append("}}");
            return;
        }
        if (e.Prefix != "m")
        {
            // changes and the like around parts of an equation
            foreach (var c in e.Children) Formula(f, c, format, property);
            return;
        }
        if (e.Local is "ctrlPr" or "argPr") return;
        _sb.Append("{\\m").Append(e.Local);
        if (property)
        {
            _sb.Append(' ');
            RtfText.Append(_sb, e["m:val"] ?? (e.Children.Count == 0 && e.Local is "degHide" or "subHide" or "supHide" or "plcHide" or "noBreak" or "diff" or "opEmu" or "transp" or "show" ? "on" : ""));
        }
        foreach (var c in e.Children) Formula(f, c, format, e.Local.EndsWith("Pr", StringComparison.Ordinal) && !(c.Local is "mcs" or "mc" or "mcPr"));
        _sb.Append('}');
    }
}
