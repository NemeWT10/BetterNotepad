using BetterNotepad.Word.Model;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Word.Editing;

/// <summary>
/// Text from elsewhere in the looks of the document it goes to: fonts, sizes, colors and spacing are those around the caret. What
/// means something stays: bold, italic, links, lists, headings (as headings of the target), tables.
/// </summary>
internal sealed class PasteMatch
{
    private readonly WordDocument _from;
    private readonly ParaProps _paragraph;
    private readonly RunProps _text;
    private WordDocument _into;

    private PasteMatch(WordDocument from, WordDocument into, DocPosition at, RunProps typing)
    {
        _from = from;
        _into = into;
        var p = into.ParagraphAt(at);
        var f = into.Styles.Resolve(p.Props);
        // behind a heading or in a list ordinary text is ordinary text of the document
        var plain = p.Text.Length == 0 && p.Props.Style is null || (f.OutlineLevel > 8 && f.NumId == 0 && into.Styles.Get(f.StyleId)?.Name is not ("Title" or "Subtitle" or "caption"));
        _paragraph = plain ? p.Props with { PageBreakBefore = null, KeepNext = null, Frame = null, Extra = null } : ParaProps.Empty;
        _text = plain || p.Text.Length > 0 ? typing : RunProps.Empty;
    }

    /// <summary>The blocks of the fragment naming styles of the target, and the target with the styles they need.</summary>
    public static (IReadOnlyList<Block> Blocks, WordDocument Into) Run(WordFragment fragment, WordDocument into, DocPosition at, RunProps typing)
    {
        var m = new PasteMatch(fragment.Document, into, at, typing);
        // one piece of text goes into the paragraph and looks like it; paragraphs of their own do not take over a heading's looks
        var blocks = fragment.Blocks.Select(b => m.Block(b, fragment.Blocks.Count == 1 && fragment.EndsInside, null, null)).ToList();
        return (blocks, m._into);
    }

    private Block Block(Block b, bool inline, TableContext? context, WShading? cell) => b switch
    {
        Paragraph p => Paragraph(p, inline, context, cell),
        Table t => Table(t),
        _ => b,
    };

    private Table Table(Table t)
    {
        var props = _from.Styles.ResolveTable(t.Props);
        var grid = new TableGrid(t);
        return new Table
        {
            Props = t.Props, Grid = t.Grid,
            Rows = [.. t.Rows.Select((r, i) => new TableRow
            {
                Props = r.Props,
                Cells = [.. r.Cells.Select((c, k) =>
                {
                    var context = _from.Styles.CellContext(t.Props.Style, StyleSheet.PartsOf(props.Look ?? TableLook.None, i, t.Rows.Length, grid[i, k].Column, grid.Columns, props.RowBandSize ?? 1, props.ColumnBandSize ?? 1));
                    return new TableCell { Props = c.Props, Blocks = [.. c.Blocks.Select(b => Block(b, false, context, c.Props.Shading))] };
                })],
            })],
        };
    }

    private string Ensure(string name)
    {
        _into = DocumentEditor.WithBuiltIn(_into, name, out var id);
        return id;
    }

    /// <summary>Styles that say what a paragraph is, not only how it looks.</summary>
    private static readonly HashSet<string> Meaning = new(StringComparer.OrdinalIgnoreCase) { "Title", "Subtitle", "Quote", "Intense Quote", "caption", "TOC Heading" };

    private Paragraph Paragraph(Paragraph p, bool inline, TableContext? context, WShading? cell)
    {
        var f = _from.Styles.Resolve(p.Props, context);
        var style = _from.Styles.Get(f.StyleId);
        var inCell = context is not null;
        ParaProps props;
        var basis = inCell ? RunProps.Empty : _text;
        var own = f.OutlineLevel < 9 && style is not null;
        if (inline) props = _paragraph;
        else if (own)
        {
            props = new ParaProps { Style = Ensure($"heading {f.OutlineLevel + 1}") };
            basis = RunProps.Empty;
        }
        else if (style is not null && Meaning.Contains(style.Name))
        {
            props = new ParaProps { Style = Ensure(style.Name), KeepNext = p.Props.KeepNext };
            basis = RunProps.Empty;
            own = true;
        }
        else if (f.NumId > 0) props = new ParaProps { Style = Ensure("List Paragraph"), NumId = f.NumId, NumLevel = f.NumLevel };
        else props = inCell ? ParaProps.Empty : _paragraph;
        if (own && f.NumId > 0 && p.Props.NumId is > 0) props = props with { NumId = f.NumId, NumLevel = f.NumLevel };
        if (inCell && f.Align != ParaAlign.Left) props = props with { Align = f.Align };
        // a heading that is bold by its style is not bold text
        var usual = _from.Styles.Resolve(RunProps.Empty, f.StyleId, context);
        var from = 0;
        var spans = new ParaEdit.Spans(p.Runs.Length);
        foreach (var r in p.Runs)
        {
            spans.Add(r.End - from, Text(r.Props, p.Text.AsSpan(from, r.End - from), basis, own || inCell ? usual : null, f.StyleId, context, cell));
            from = r.End;
        }
        var q = p.With(runs: spans.ToArray(), props: props, markProps: inline ? p.MarkProps : basis);
        return q.Fresh().WithSection(p.Section);
    }

    private RunProps Text(RunProps r, ReadOnlySpan<char> text, RunProps basis, RunFormat? usual, string? paragraphStyle, TableContext? context, WShading? cell)
    {
        var look = _from.Styles.Resolve(r, paragraphStyle, context);
        var name = _from.Styles.Get(r.Style)?.Name;
        var p = basis;
        if (name is "Hyperlink" or "Strong" or "Emphasis" or "footnote reference" or "endnote reference" or "annotation reference") p = p with { Style = Ensure(name) };
        if (look.Bold && usual?.Bold != true && name != "Strong") p = p with { Bold = true, BoldComplex = true };
        if (look.Italic && usual?.Italic != true && name != "Emphasis") p = p with { Italic = true, ItalicComplex = true };
        if (look.Underline is { } u && usual?.Underline is null && name != "Hyperlink") p = p with { Underline = u };
        if (look.Strike) p = p with { Strike = true };
        if (look.DoubleStrike) p = p with { DoubleStrike = true };
        if (look.SmallCaps && usual?.SmallCaps != true) p = p with { SmallCaps = true };
        if (look.Hidden) p = p with { Hidden = true };
        if (name is not ("footnote reference" or "endnote reference")) p = p with { VertAlign = look.Superscript ? "superscript" : look.Subscript ? "subscript" : basis.VertAlign };
        // characters of symbol fonts are only what they are in that font
        if (text.IndexOfAnyInRange('\uF000', '\uF0FF') >= 0 || look.Ascii is "Symbol" or "Wingdings" or "Wingdings 2" or "Wingdings 3" or "Webdings") p = p with { Fonts = WFonts.All(look.Ascii) };
        // on a colored cell the text needs its own color to be read
        if (cell is { Fill.Auto: false } && r.Color is not null) p = p with { Color = r.Color };
        return p with { Lang = r.Lang ?? p.Lang, NoProof = r.NoProof ?? p.NoProof };
    }
}
