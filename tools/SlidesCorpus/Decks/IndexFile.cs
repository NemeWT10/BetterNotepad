using System.Text;
using SlidesCorpus.Xml;

namespace SlidesCorpus.Decks;

/// <summary>Writes the list of files with what each is for.</summary>
public static class IndexFile
{
    public static string Write(List<Deck> full, List<Deck> micro)
    {
        var sb = new StringBuilder("# Slides test corpus (all content invented; written by tools/SlidesCorpus, authors \"Autor Testowy\" / \"Test Author\")\n\n");
        sb.Append("ref\\<name>\\ (when present): slides.pdf, slide-N.png (1920 px wide), lines.json (every text line: slide, shape id, text, left, top, width, height, font size as shown; points, top left origin, before the shape is turned; for table cells with row and column), pdf-lines.json (the same text from the PDF: y = baseline, words with x and width).\nref\\<name>-refit\\: the same after PowerPoint resized the shapes that grow with their text (it does so only when a text is edited; plain refs show the size stored in the file); the copies: ref\\refit-copies. Shrinking text is never worked out anew by PowerPoint without a window: refs show the fontScale stored in the file.\nref\\connection-sites\\sites.json: connection sites of all presets (idx as in a:stCxn, x and y as parts of width and height).\nref\\effects\\: how PowerPoint itself writes things, made from micro\\effects-base: animations.json (every effect, its exit, every direction it takes, starts, times, text levels: presetID / class / subtype, usual duration, p:timing in animations\\), transitions.json (every ppEntryEffect value), styles.json (ShapeStyle 1-77 of shapes and lines), inserted\\ (fresh rectangle, text box, line, connectors, table, WordArt), new-theme1.xml (theme of a new presentation).\nref\\behaviour\\: slides duplicated, given each other layout, followed by a new one (Slide.Duplicate, CustomLayout, Slides.AddSlide); behaviour.json lists every placeholder (type, idx, box or inherited, text), notes and comments of each result, the slide name says what was done. In short: a duplicate takes notes and comments along; a new layout puts filled placeholders into the best fitting ones of the new layout and drops their own boxes, also when the layout is the same; what finds no place keeps its text as a placeholder with idx 4294967295 and a box of its own, empty ones disappear; a slide added after one with date, footer and number has none of them. The boxes of those leftovers are pushed to the left or right edge of the slide: seen without a window only, so do not copy that without another look.\nref\\ui-labels.json: names of PowerPoint commands in Polish by idMso, and the ids it does not know.\nAutomatic dates (13-sections-hidden) show the day the reference was made.\nFor an arc PowerPoint reports the box of the visible part, not that of the file.\nMeasures in the notes are points; a 16:9 slide is 960 x 540.\n\n## pptx\n");
        foreach (var d in full) sb.Append($"- pptx\\{d.Name}.{d.Kind}: {d.About} ({d.Slides.Count} slides)\n");
        sb.Append("\n## micro (one rule each, refs ref\\<name>)\n");
        foreach (var d in micro) sb.Append($"- micro\\{d.Name}.{d.Kind}: {d.About} ({d.Slides.Count} slides)\n");
        return sb.ToString();
    }
}
