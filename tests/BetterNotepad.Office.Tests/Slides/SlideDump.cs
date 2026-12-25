using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>A presentation as text, so that two can be compared: every shape's XML, what the pages say besides, what hangs on them.</summary>
internal static class SlideDump
{
    public static string Of(Presentation p)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"{p.SlideSize} {p.FirstNumber}");
        foreach (var s in p.Sections) sb.AppendLine($"section {s.Name}: {string.Join(' ', s.Slides)}");
        foreach (var s in p.Slides)
        {
            sb.AppendLine($"slide {s.Id} {s.Part} {s.LayoutPart} hidden={s.Hidden}");
            Page(sb, s);
            foreach (var c in s.Comments) sb.AppendLine($"  comment {c.Id} {c.AuthorId} {c.Text} {c.Resolved} {c.Shape} {string.Join('|', c.Replies.Select(static r => r.Id + r.Text))}");
            if (s.Notes is { } n) Page(sb.AppendLine($"  notes {n.Part}"), n);
        }
        foreach (var m in p.Masters)
        {
            sb.AppendLine($"master {m.Part} {m.Theme.Name}");
            Page(sb, m);
            foreach (var l in m.Layouts) Page(sb.AppendLine($"layout {l.Part} {l.Name}"), l);
        }
        return sb.ToString();
    }

    private static void Page(StringBuilder sb, SlidePage page)
    {
        // everything but the shapes; the list of layouts in a master is made anew on saving
        var frame = page.Content.With([]).Compose();
        sb.AppendLine("  " + Plain(Regex.Replace(frame[frame.IndexOf("<p:cSld", StringComparison.Ordinal)..], "<p:sldLayoutIdLst>.*?</p:sldLayoutIdLst>", "")));
        foreach (var s in page.Shapes) sb.AppendLine("  " + (page is Slide or NotesPage ? WithoutShown(Plain(s.Xml)) : Plain(s.Xml)));
    }

    /// <summary>What fields for numbers and dates showed last is brought up to date by saving: in memory it is still the old text.</summary>
    private static string WithoutShown(string xml) => Regex.Replace(xml, "(<a:fld [^>]*type=\"(?:slidenum|datetime\\w*)\"[^>]*(?<!/)>.*?)(?:<a:t>[^<]*</a:t>|<a:t ?/>)", "$1<a:t>…</a:t>", RegexOptions.Singleline);

    /// <summary>Declarations stand where the file needs them.</summary>
    private static string Plain(string xml) => Regex.Replace(xml, " xmlns(:\\w+)?=\"[^\"]*\"", "");

    /// <summary>Saves, checks the file, reads it again and compares; gives the saved bytes.</summary>
    public static byte[] RoundTrip(PresentationEditor editor)
    {
        var bytes = PresentationWriter.Save(editor.Presentation, editor.Package);
        PptxCheck.Valid(bytes);
        using var package = OfficePackage.Open(bytes);
        var again = PresentationReader.Read(package);
        Assert.Equal(Of(editor.Presentation), Of(again));
        NumbersAreRight(again);
        return bytes;
    }

    /// <summary>Every slide number in the file is that of its slide, in the notes too.</summary>
    private static void NumbersAreRight(Presentation p)
    {
        var wrong = new List<string>();
        for (var i = 0; i < p.Slides.Length; i++)
            foreach (var page in new SlidePage?[] { p.Slides[i], p.Slides[i].Notes })
                if (page is { Problem: null })
                    foreach (var f in PresentationEditor.TextsOf(page).SelectMany(static t => t.Body.Paragraphs).SelectMany(static x => x.Objects).Select(static o => o.Object).OfType<FieldObject>())
                        if (f.IsSlideNumber && f.Shown != p.NumberOf(i).ToString(System.Globalization.CultureInfo.InvariantCulture)) wrong.Add($"{page.Part}: \"{f.Shown}\" on slide {p.NumberOf(i)}");
        Assert.Empty(wrong);
    }
}
