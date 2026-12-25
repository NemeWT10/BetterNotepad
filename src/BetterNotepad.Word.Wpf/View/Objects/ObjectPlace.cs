using System.Windows;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.Layout;

namespace BetterNotepad.Word.Wpf.View.Objects;

/// <summary>Where the selected object is on the pages. <see cref="Bounds"/> in points, before its rotation; <see cref="Turn"/> = how far the text around it is turned.</summary>
internal readonly record struct ObjectPlace(DocPosition At, InlineObject Object, int Page, Rect Bounds, FloatBox? Float, double Turn = 0)
{
    public static ObjectPlace? Find(DocumentLayout l, DocPosition at, int near)
    {
        // in a line of text
        var line = l.Find(at, false, near);
        if (line is { } found)
            foreach (var o in found.Line.Objects())
                if (o.Offset == at.Offset && o.Object is DrawingObject or MathObject) return InLine(at, o, found.Page, found.Line.Paragraph);
        // beside it: normally on the same page
        var start = Math.Clamp(line?.Page ?? near, 0, Math.Max(0, l.Pages.Count - 1));
        for (var i = 0; i < l.Pages.Count; i++)
        {
            var page = (start + i) % l.Pages.Count;
            foreach (var f in l.Pages[page].Floats)
                if (f.Anchor == at) return new ObjectPlace(at, f.Object, page, f.Bounds, f);
            if (i > 3 && line is not null) break;
        }
        return null;
    }

    private static ObjectPlace InLine(DocPosition at, ObjectBox o, int page, ParagraphBox text)
    {
        if (text.Map is not { } m) return new ObjectPlace(at, o.Object, page, o.Bounds, null);
        // as large as it is around its middle on the page, and turned with the text
        var middle = m.Transform(new Point(o.Bounds.X + o.Bounds.Width / 2, o.Bounds.Y + o.Bounds.Height / 2));
        return new ObjectPlace(at, o.Object, page, new Rect(middle.X - o.Bounds.Width / 2, middle.Y - o.Bounds.Height / 2, o.Bounds.Width, o.Bounds.Height), null, Math.Atan2(m.M12, m.M11) * 180 / Math.PI);
    }
}

internal enum ObjectKind { Picture, Shape, Chart, Equation }

internal static class ObjectKinds
{
    public static ObjectKind Of(InlineObject o)
    {
        if (o is MathObject) return ObjectKind.Equation;
        var raw = o.Raw;
        // the look at the text is enough and does not parse anything
        if (raw.Contains("/drawingml/2006/chart", StringComparison.Ordinal) || raw.Contains("/chartex", StringComparison.Ordinal)) return ObjectKind.Chart;
        int picture = raw.IndexOf("<pic:pic", StringComparison.Ordinal), shape = raw.IndexOf("<wps:", StringComparison.Ordinal), group = raw.IndexOf("<wpg:", StringComparison.Ordinal);
        if (picture >= 0 && (shape < 0 || picture < shape) && group < 0) return ObjectKind.Picture;
        return raw.Contains("<v:imagedata", StringComparison.Ordinal) ? ObjectKind.Picture : ObjectKind.Shape;
    }

    /// <summary>The relationship id of the picture file; null = not a simple picture.</summary>
    public static string? PictureId(DrawingObject d) => Of(d) == ObjectKind.Picture ? First(d.Xml, "a:blip")?["r:embed"] ?? First(d.Xml, "v:imagedata")?["r:id"] : null;

    private static XElem? First(XElem e, string name)
    {
        if (e.Name == name) return e;
        foreach (var c in e.Children)
            if (First(c, name) is { } found) return found;
        return null;
    }
}

/// <summary>The five places of the picture bar: how text and picture stand together, said in one word.</summary>
public enum ObjectSpot { Inline, Left, Center, Right, Free, Behind, Other }
