using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>Comments on paper: a small number on the slide where each stands, and what they say on pages behind the slides.</summary>
internal static class CommentPages
{
    private static readonly Brush Paper = new SolidColorBrush(Color.FromRgb(0xFF, 0xE8, 0x9A)).Frozen();
    private static readonly Pen Edge = new Pen(new SolidColorBrush(Color.FromRgb(0x40, 0x40, 0x40)).Frozen(), 1).Frozen();

    /// <summary>In the slide's own measures.</summary>
    public static void DrawMarks(DrawingContext dc, PrintSource source, Slide slide, PrintInk ink)
    {
        var places = Marks(source, slide);
        for (var i = 0; i < places.Count; i++)
        {
            var (at, size) = (places[i].Location, places[i].Width);
            dc.DrawRoundedRectangle(ink == PrintInk.Color ? Paper : Brushes.White, Edge, places[i], size * 0.25, size * 0.25);
            var number = source.Write(PrintSource.Paragraph(PrintSource.Run((i + 1).ToString(source.Labels.Culture), size * 0.58, true), "ctr"), size * 3, size, "ctr");
            dc.PushTransform(new TranslateTransform(at.X - size, at.Y).Frozen());
            number.Draw(dc);
            dc.Pop();
        }
    }

    /// <summary>Where the mark of every comment stands: at its place, at its shape, else in the corner; never on another one.</summary>
    internal static List<Rect> Marks(PrintSource source, Slide slide)
    {
        var marks = new List<Rect>();
        var size = Math.Min(source.SlideSize.Width, source.SlideSize.Height) * 0.055;
        var free = 0;
        for (var i = 0; i < slide.Comments.Length; i++)
        {
            var c = slide.Comments[i];
            Point at;
            if (c.Position is var (x, y)) at = new Point(x / Units.EmuPerPoint, y / Units.EmuPerPoint);
            else if (c.Shape is { } id && slide.Find(id) is { } shape && Resolve.PageResolver.Of(source.Presentation, slide).BoxOf(shape) is { Width: > 0 } box) at = new Point(box.Right / Units.EmuPerPoint - size, box.Y / Units.EmuPerPoint);
            else at = new Point(size * 0.3 + size * 1.15 * free++, size * 0.3);
            at = new Point(Math.Clamp(at.X, 1, source.SlideSize.Width - size - 1), Math.Clamp(at.Y, 1, source.SlideSize.Height - size - 1));
            while (marks.Exists(m => m.IntersectsWith(new Rect(at, new Size(size, size)))))
                if (at.X >= size * 1.15 + 1) at.X -= size * 1.15;
                else if (at.Y + 2.15 * size < source.SlideSize.Height) at = new Point(source.SlideSize.Width - size - 1, at.Y + size * 1.15);
                else break; // more comments than room
            marks.Add(new Rect(at, new Size(size, size)));
        }
        return marks;
    }

    public static void Write(PrintSource source, IReadOnlyList<int> slides, TextColumn to, double left, double width)
    {
        var l = source.Labels;
        var names = source.Presentation.Authors.GroupBy(static a => a.Id).ToDictionary(static g => g.Key, static g => g.First().Name);
        to.Add(source.Write(PrintSource.Paragraph(PrintSource.Run(l["slides.comments.title"], 16, true)), width), left, 0, 1);
        foreach (var index in slides)
        {
            var slide = source.Presentation.Slides[index];
            if (slide.Comments.IsEmpty) continue;
            var head = l.Format("slides.slide", source.NumberOf(index)) + (slide.TitleText.Length > 0 ? ": " + slide.TitleText : "");
            to.Add(source.Write(PrintSource.Paragraph(PrintSource.Run(head, 12, true)), width), left, 16, 1);
            for (var i = 0; i < slide.Comments.Length; i++)
            {
                var c = slide.Comments[i];
                var text = One((i + 1).ToString(l.Culture) + ".  ", c.AuthorId, c.Time, c.Text, c.Resolved, 18, -18);
                foreach (var r in c.Replies) text += One("", r.AuthorId, r.Time, r.Text, false, 36, 0);
                to.Add(source.Write(text, width), left, 8, 1);
            }
        }

        string One(string number, string author, DateTime? time, string text, bool resolved, double margin, double indent)
        {
            var who = names.GetValueOrDefault(author) is { Length: > 0 } name ? name : l["slides.comments.unsigned"];
            var when = (time is { } t ? ", " + t.ToString("g", l.Culture) : "") + (resolved ? " (" + l["slides.comments.resolved"] + ")" : "");
            return PrintSource.Paragraph(PrintSource.Run(number + who, 10, true) + PrintSource.Run(when, 9, false, "595959"), "l", margin, indent, 5) + PrintSource.Paragraph(PrintSource.Run(text, 10.5), "l", margin, 0, 1);
        }
    }
}
