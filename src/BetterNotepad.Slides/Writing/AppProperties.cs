using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Writing;

/// <summary>Keeps the counts and the list of slide titles in docProps/app.xml right.</summary>
internal static class AppProperties
{
    /// <summary>The new text; null when nothing in it changes.</summary>
    public static string? Update(Fragment app, Presentation now, Presentation was)
    {
        var edit = new XmlEdit(app);
        var root = app.Element;
        Number("ep:Slides", now.Slides.Length);
        Number("ep:HiddenSlides", now.Slides.Count(static s => s.Hidden));
        Number("ep:Notes", now.Slides.Count(static s => s.Notes is not null));
        Titles();
        return edit.Any ? edit.Apply(0, app.Source.Length) : null;

        void Number(string name, int value)
        {
            var text = value.ToString(CultureInfo.InvariantCulture);
            if (root.Child(name) is { } e && e.Text.Trim() != text && e.ContentStart < e.ContentEnd) edit.Replace(e.ContentStart, e.ContentEnd, text);
        }

        void Titles()
        {
            if (root.Child("ep:HeadingPairs") is not { } pairs || root.Child("ep:TitlesOfParts") is not { } titles) return;
            // pairs of a name (in the language of the program that wrote it) and a count; the slides are the last ones, or stand before custom shows
            var counts = pairs.Descendants().Where(static d => d.Name == "vt:i4").ToList();
            var entries = titles.Child("vt:vector")?.ChildrenNamed("vt:lpstr").ToList() ?? [];
            int before = 0, at = -1, first = 0;
            for (var i = 0; i < counts.Count; i++)
            {
                var n = int.TryParse(counts[i].Text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var c) ? c : 0;
                if (n == was.Slides.Length) (at, first) = (i, before);
                before += n;
            }
            if (at < 0 || before != entries.Count || was.Slides.IsEmpty)
            {
                // not to be understood, and not needed: better gone than wrong
                edit.Remove(pairs);
                edit.Remove(titles);
                return;
            }
            var text = string.Concat(now.Slides.Select(static s => "<vt:lpstr>" + XmlText.Content(s.TitleText.Length > 0 ? s.TitleText : "PowerPoint Presentation") + "</vt:lpstr>"));
            if (text == app.Source[entries[first].Start..entries[first + was.Slides.Length - 1].End]) return;
            edit.Replace(entries[first].Start, entries[first + was.Slides.Length - 1].End, text);
            edit.Replace(counts[at].ContentStart, counts[at].ContentEnd, now.Slides.Length.ToString(CultureInfo.InvariantCulture));
            edit.SetAttribute(titles.Child("vt:vector")!, "size", (entries.Count - was.Slides.Length + now.Slides.Length).ToString(CultureInfo.InvariantCulture));
        }
    }
}
