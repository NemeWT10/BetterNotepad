using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

/// <summary>
/// Reads the small package Office programs exchange drawings in ("Art::GVML ClipFormat"): a drawing whose lc:lockedCanvas holds shapes in
/// the general form of DrawingML (a:sp, a:pic, a:graphicFrame…), beside it the parts they need and the theme of the source. The format has
/// no public description, so parts are found by what is in them and not by their names. The shapes come onto the slide of a small
/// presentation, from which they are pasted like those of any other.
/// </summary>
internal static class OfficeClip
{
    public static SlideFragment? Read(byte[] bytes)
    {
        using var from = OfficePackage.Open(bytes);
        string? drawing = null, theme = null;
        Fragment? canvas = null;
        foreach (var part in from.PartNames.Where(static n => n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) && n != "[Content_Types].xml").ToList())
        {
            var text = from.ReadText(part);
            if (canvas is null && text.Contains("lockedCanvas", StringComparison.Ordinal))
            {
                text = PartNormalizer.Normalize(text);
                var root = XmlParser.Parse(text);
                if (root.Descendants().Prepend(root).FirstOrDefault(static x => x.Local == "lockedCanvas") is { } found) (drawing, canvas) = (part, new Fragment(text, found));
            }
            else if (theme is null && from.ContentTypeOf(part) == ContentTypes.Theme) theme = part;
        }
        if (canvas is null || drawing is null) return null;
        var shapes = canvas.Element.Children.Select(c => Shape(canvas, c)).OfType<string>().ToList();
        if (shapes.Count == 0) return null;
        var mini = NewPresentation.Create();
        return new PresentationEditor(PresentationReader.Read(mini), mini).Take(shapes, Scale(canvas.Element), from, drawing, from.PartByKind(drawing, "theme") ?? theme);
    }

    /// <summary>How much larger the canvas shows its shapes than their own measures say; nearly always 1.</summary>
    private static (double X, double Y) Scale(XElem canvas)
    {
        var x = canvas.Child("a:grpSpPr")?.Child("a:xfrm");
        return (Of("cx"), Of("cy"));

        double Of(string side) => x?.Child("a:ext")?.Double(side) is { } shown && x.Child("a:chExt")?.Double(side) is { } own && shown > 0 && own > 0 ? shown / own : 1;
    }

    /// <summary>A shape as a slide has it: the same elements under names of the slide, the texts one level higher. Null for anything else.</summary>
    private static string? Shape(Fragment f, XElem e)
    {
        switch (e.Name)
        {
            case "a:sp":
                var text = e.Child("a:txSp")?.Child("a:txBody") ?? e.Child("a:txBody");
                return $"<p:sp>{Names("a:nvSpPr", "a:cNvSpPr", "p:nvSpPr", "p:cNvSpPr")}{Renamed("a:spPr", "p:spPr", "<p:spPr/>")}{Renamed("a:style", "p:style", "")}{(text is null ? "" : Inside(f, text, "p:txBody"))}</p:sp>";
            case "a:cxnSp":
                return $"<p:cxnSp>{Names("a:nvCxnSpPr", "a:cNvCxnSpPr", "p:nvCxnSpPr", "p:cNvCxnSpPr")}{Renamed("a:spPr", "p:spPr", "<p:spPr/>")}{Renamed("a:style", "p:style", "")}</p:cxnSp>";
            case "a:pic":
                return $"<p:pic>{Names("a:nvPicPr", "a:cNvPicPr", "p:nvPicPr", "p:cNvPicPr")}{Renamed("a:blipFill", "p:blipFill", "<p:blipFill/>")}{Renamed("a:spPr", "p:spPr", "<p:spPr/>")}{Renamed("a:style", "p:style", "")}</p:pic>";
            case "a:graphicFrame" when e.Child("a:graphic") is { } graphic:
                return $"<p:graphicFrame>{Names("a:nvGraphicFramePr", "a:cNvGraphicFramePr", "p:nvGraphicFramePr", "p:cNvGraphicFramePr")}{Renamed("a:xfrm", "p:xfrm", "<p:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"4572000\" cy=\"2743200\"/></p:xfrm>")}{f.Slice(graphic)}</p:graphicFrame>";
            case "a:grpSp":
                var members = new StringBuilder();
                foreach (var c in e.Children) members.Append(Shape(f, c));
                return members.Length == 0 ? null : $"<p:grpSp>{Names("a:nvGrpSpPr", "a:cNvGrpSpPr", "p:nvGrpSpPr", "p:cNvGrpSpPr")}{Renamed("a:grpSpPr", "p:grpSpPr", "<p:grpSpPr/>")}{members}</p:grpSp>";
            default:
                return null;
        }

        string Renamed(string name, string to, string otherwise) => e.Child(name) is { } x ? Inside(f, x, to) : otherwise;

        string Names(string outer, string inner, string outerTo, string innerTo)
        {
            var nv = e.Child(outer);
            return $"<{outerTo}>{(nv?.Child("a:cNvPr") is { } n ? Inside(f, n, "p:cNvPr") : "<p:cNvPr id=\"2\" name=\"\"/>")}{(nv?.Child(inner) is { } i ? Inside(f, i, innerTo) : $"<{innerTo}/>")}<p:nvPr/></{outerTo}>";
        }
    }

    /// <summary>The element under another name; what is in it stays word for word.</summary>
    private static string Inside(Fragment f, XElem e, string name)
    {
        var attributes = string.Concat(e.Attrs.Where(static a => !a.Name.StartsWith("xmlns", StringComparison.Ordinal)).Select(static a => $" {a.Name}=\"{XmlText.Attr(a.Value)}\""));
        return e.Children.Count == 0 ? $"<{name}{attributes}/>" : $"<{name}{attributes}>{f.Source[e.ContentStart..e.ContentEnd]}</{name}>";
    }
}

public sealed partial class PresentationEditor
{
    /// <summary>Puts shapes of a clipboard package on the slide of this (new, small) presentation and copies them from there.</summary>
    internal SlideFragment? Take(IReadOnlyList<string> shapes, (double X, double Y) scale, OfficePackage from, string drawing, string? theme)
    {
        SelectPage(Presentation.Slides[0].Part);
        if (theme is not null)
            try
            {
                SetTheme(from, theme);
            }
            catch (InvalidDataException)
            {
                // half a theme: the usual one does
            }
        AddSlide(1, Presentation.Masters[0].Layouts.First(static l => l.LayoutType == "blank").Part);
        var page = FrontPage;
        var link = new Relinker(from, drawing, Package, page.Part);
        var made = ShapeCopies.Fresh(shapes.Select(x => ShapeReader.Read(link.Move(x))), page.FreeId());
        // charts of the newer kinds we can only show as a box: the picture beside them on the clipboard is better
        if (made.SelectMany(static s => s.Descendants()).Any(static s => s is ChartShape { IsExtended: true })) return null;
        if (scale != (1, 1)) made = [.. made.Select(s => s.OwnBox is not { } b ? s : Placement.WithBox(s, new ShapeBox((long)(b.X * scale.X), (long)(b.Y * scale.Y), (long)(b.Width * scale.X), (long)(b.Height * scale.Y), b.Rotation, b.FlipH, b.FlipV)))];
        // from wherever it stood in its source to the middle
        var box = Placement.Union(made.Select(static s => s.OwnBox ?? default));
        var (w, h) = Presentation.SlideSize;
        made = [.. made.Select(s => s.OwnBox is { } b ? Placement.WithBox(s, b with { X = b.X + (w - box.Width) / 2 - box.X, Y = b.Y + (h - box.Height) / 2 - box.Y }) : s).Select(WithBooks)];
        Apply(SlideEditKind.Paste, page.With(page.Shapes.AddRange(made)), Shapes([.. made.Select(static s => s.Id)]));
        return Copy();

        Shape WithBooks(Shape s) => s switch { ChartShape c => WithOwnWorkbook(c, page.Part), GroupShape g => g.With([.. g.Children.Select(WithBooks)]), _ => s };
    }
}
