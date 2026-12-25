using System.Text.RegularExpressions;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Editing;

// Find and replace.
public sealed partial class DocumentEditor
{
    private static readonly TimeSpan PatternTimeout = TimeSpan.FromSeconds(2);

    /// <summary>The pattern as a regular expression. Throws <see cref="ArgumentException"/> for a wrong one.</summary>
    private static Regex PatternOf(FindOptions o)
    {
        var options = RegexOptions.CultureInvariant | (o.MatchCase ? 0 : RegexOptions.IgnoreCase);
        return new Regex(o.Regex ? o.Pattern : Regex.Escape(o.Pattern), options, PatternTimeout);
    }

    /// <summary>Everything that matches, in document order (body, headers, notes, comments). Works on a snapshot: may run in the background.</summary>
    public static IReadOnlyList<DocRange> Find(WordDocument d, FindOptions options, CancellationToken cancel = default)
    {
        var found = new List<DocRange>();
        if (options.Pattern.Length == 0) return found;
        var pattern = PatternOf(options);
        if (options.Within is { IsEmpty: false } within)
        {
            foreach (var part in d.PartsOf(within)) InParagraph(within.Story, part.Path, part.Paragraph, part.From, part.To);
            return found;
        }
        foreach (var s in options.AllStories ? d.AllStories() : [d.Body])
        {
            if (s.NoteType is not null) continue;
            foreach (var (path, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
            {
                cancel.ThrowIfCancellationRequested();
                InParagraph(s.Id, path, p, 0, p.Text.Length);
            }
        }
        return found;

        void InParagraph(StoryId story, BlockPath path, Paragraph p, int from, int to)
        {
            foreach (var m in Matches(pattern, options, p.Text))
                if (m.Index >= from && m.Index + m.Length <= to) found.Add(new DocRange(new DocPosition(story, path, m.Index), new DocPosition(story, path, m.Index + m.Length)));
        }
    }

    public IReadOnlyList<DocRange> Find(FindOptions options, CancellationToken cancel = default) => Find(Document, options, cancel);

    private static IEnumerable<Match> Matches(Regex pattern, FindOptions o, string text)
    {
        for (var m = pattern.Match(text); m.Success; m = m.NextMatch())
            if (m.Length > 0 && (!o.WholeWords || (!Joins(text, m.Index) && !Joins(text, m.Index + m.Length)))) yield return m;

        // letters on both sides of a place: inside a word
        static bool Joins(string s, int at) => at > 0 && at < s.Length && Word(s[at - 1]) && Word(s[at]);
        static bool Word(char c) => char.IsLetterOrDigit(c) || c is '_' or Paragraph.SoftHyphen;
    }

    /// <summary>Selects the next match from the selection on (or the one before it), going round at the end. False when there is none.</summary>
    public bool FindNext(FindOptions options, bool back = false)
    {
        var all = Find(options);
        if (all.Count == 0) return false;
        var order = Document.AllStories().Select((s, i) => (s.Id, i)).ToDictionary(x => x.Id, x => x.i);
        DocRange? next = null;
        if (back)
        {
            for (var i = all.Count - 1; i >= 0 && next is null; i--)
                if (Compare(all[i].Start, Selection.Start) < 0) next = all[i];
        }
        else
            foreach (var r in all)
                if (Compare(r.Start, Selection.IsEmpty ? Selection.Start : Selection.End) >= 0)
                {
                    next = r;
                    break;
                }
        Select(next ?? (back ? all[^1] : all[0]));
        return true;

        int Compare(DocPosition a, DocPosition b) => a.Story == b.Story ? a.CompareTo(b) : order[a.Story].CompareTo(order.GetValueOrDefault(b.Story));
    }

    /// <summary>Replaces the selection when it is a match, then goes to the next one. False when there is nothing (more) to replace.</summary>
    public bool Replace(FindOptions options, string with)
    {
        var selected = new DocRange(Selection.Start, Selection.End);
        if (!Selection.IsEmpty && selected.Start.Path == selected.End.Path && Find(options with { Within = null }).Contains(selected))
        {
            var p = Document.ParagraphAt(selected.Start);
            var m = Matches(PatternOf(options), options, p.Text).First(x => x.Index == selected.Start.Offset);
            var text = Replacement(options, m, with);
            var d = Document.WithBlock(selected.Story, selected.Start.Path, Replaced(p, m.Index, m.Index + m.Length, text));
            Apply(EditKind.Replace, d, selected.Start.At(m.Index + text.Length));
        }
        return FindNext(options);
    }

    /// <summary>Replaces every match in one undo step; the new text looks like the first character of the old. Returns how many.</summary>
    public int ReplaceAll(FindOptions options, string with)
    {
        if (options.Pattern.Length == 0) return 0;
        var pattern = PatternOf(options);
        var count = 0;
        var d = Document;
        foreach (var g in Find(options).GroupBy(r => r.Story))
        {
            var places = g.GroupBy(r => r.Start.Path).ToDictionary(x => x.Key, x => x.Select(r => r.Start.Offset).ToHashSet());
            var parts = places.Keys.Select(path => (Path: path, P: (Paragraph)d.BlockAt(g.Key, path))).Select(x => new RangePart(x.Path, x.P, 0, x.P.Text.Length, true)).ToList();
            d = Change(d, g.Key, parts, part =>
            {
                var p = part.Paragraph;
                // from the end, so that the places in front stay right
                foreach (var m in Matches(pattern, options, p.Text).Where(m => places[part.Path].Contains(m.Index)).Reverse().ToList())
                {
                    var text = Replacement(options, m, with);
                    count++;
                    if (text != m.Value) p = Replaced(p, m.Index, m.Index + m.Length, text);
                }
                return p;
            });
        }
        Apply(EditKind.Replace, d, new DocRange(d.Nearest(Selection.Anchor), d.Nearest(Selection.Focus)));
        return count;
    }

    /// <summary>In a regular expression "$1" stands for a group; "\t" and "\n" for a tab and a line break.</summary>
    private static string Replacement(FindOptions o, Match m, string with) =>
        Clean(o.Regex ? m.Result(with.Replace("\\t", "\t", StringComparison.Ordinal).Replace("\\n", "\n", StringComparison.Ordinal)) : with);

    /// <summary>Other text in a paragraph. Bookmarks, links and comments around it stay, however much of them is replaced.</summary>
    private static Paragraph Replaced(Paragraph p, int from, int to, string text)
    {
        var props = p.PropsAt(from);
        // in front of the marks that end inside or behind, behind those that begin at the start
        var slot = ParaEdit.FirstMarkAt(p.Marks, from + 1);
        for (var i = slot - 1; i >= 0 && p.Marks[i].Offset == from && ParaEdit.IsEnd(p.Marks[i].Mark) && ParaEdit.Partner(p.Marks, i, 0, p.Marks.Length) is >= 0 and var s
            && p.Marks[s].Offset == from; i--) slot = i;
        return ParaEdit.Insert(ParaEdit.Remove(p, from, to), from, text, props, slot);
    }
}
