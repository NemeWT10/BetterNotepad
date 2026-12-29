using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;

namespace BetterNotepad.Markdown;

/// <summary>
/// What a selection of the page puts on the clipboard. WPF leaves out everything that is an element of its own (code blocks, task
/// boxes, pictures) and takes the colors of the theme along; here the code and the marks are written into a copy of the selection,
/// dark on light like any document, from which the text and the RTF are made.
/// </summary>
internal static class SelectionCopy
{
    /// <summary>Around code in a line: room for its background, nothing somebody wrote.</summary>
    private const string Pad = "\u202F";

    private static readonly FontFamily Body = new("Segoe UI"), Mono = new("Consolas"), Formula = new("Cambria Math");

    /// <summary>Completes what WPF has made of the selection.</summary>
    /// <param name="size">Of the letters of the page.</param>
    public static void Complete(TextSelection selection, IDataObject data, double size)
    {
        if (data.GetData(DataFormats.Xaml) is not string xaml || data.GetData(DataFormats.UnicodeText) is not string words) return;
        var marks = new List<Mark>();
        var written = Characters(selection, marks, null);

        // the text stays as WPF writes it, with its bullets and numbers
        var text = Filled(words, written, marks);
        Set(DataFormats.UnicodeText, text);
        Set(DataFormats.Text, text);
        if (data.GetDataPresent(DataFormats.StringFormat, false)) Set(DataFormats.StringFormat, text);

        var copy = new FlowDocument { Foreground = Brushes.Black, FontFamily = Body, FontSize = size };
        var all = new TextRange(copy.ContentStart, copy.ContentEnd);
        using (var ms = new MemoryStream(Encoding.UTF8.GetBytes(xaml))) all.Load(ms, DataFormats.Xaml);
        // the same characters in the same order as on the page
        var places = new List<TextPointer>();
        if (!Characters(all, null, places).StartsWith(written, StringComparison.Ordinal)) throw new InvalidOperationException("the copy of the selection differs from it");
        for (var i = marks.Count - 1; i >= 0; i--) Replace(places[marks[i].At], marks[i].Element);
        Unlisted(copy.Blocks);
        Plain(copy.Blocks);
        all = new TextRange(copy.ContentStart, copy.ContentEnd);
        all.ApplyPropertyValue(TextElement.ForegroundProperty, Brushes.Black);
        Set(DataFormats.Rtf, Saved(DataFormats.Rtf));
        Set(DataFormats.Xaml, Saved(DataFormats.Xaml));

        void Set(string format, string value) => data.SetData(format, value, false);

        string Saved(string format)
        {
            using var ms = new MemoryStream();
            all.Save(ms, format);
            return Encoding.UTF8.GetString(ms.ToArray());
        }
    }

    /// <param name="Element">null = the room around code in a line.</param>
    private readonly record struct Mark(int At, UIElement? Element);

    /// <summary>What an element says in words.</summary>
    private static string Said(UIElement? element) => element switch
    {
        CodeBlockView code => code.Code.ReplaceLineEndings(),
        CheckBox box => box.IsChecked == true ? "☑ " : "☐ ",
        ImageHost image => image.Alt,
        _ => "",
    };

    /// <summary>The text WPF has made, with words in the places of the marks. What it adds (bullets, tabs, line ends) has no spaces in it.</summary>
    private static string Filled(string text, string written, List<Mark> marks)
    {
        var s = new StringBuilder(text.Length);
        int at = 0, next = 0;
        for (var i = 0; i < written.Length && next < marks.Count; i++)
        {
            var found = text.IndexOf(written[i], at);
            if (found < 0) throw new InvalidOperationException("the text of the selection differs from it");
            s.Append(text, at, found - at);
            if (marks[next].At == i) s.Append(Said(marks[next++].Element));
            else s.Append(written[i]);
            at = found + 1;
        }
        return s.Append(text, at, text.Length - at).ToString();
    }

    /// <summary>The characters of a range, a space for every element among them.</summary>
    /// <param name="marks">Characters that stand for something else.</param>
    /// <param name="places">Where each of the characters stands.</param>
    private static string Characters(TextRange range, List<Mark>? marks, List<TextPointer>? places)
    {
        var s = new StringBuilder();
        var to = range.End;
        for (var p = range.Start; p is not null && p.CompareTo(to) < 0; p = p.GetNextContextPosition(LogicalDirection.Forward))
        {
            var kind = p.GetPointerContext(LogicalDirection.Forward);
            if (kind is not (TextPointerContext.EmbeddedElement or TextPointerContext.Text)) continue;
            // some columns of a table: what stands between them is not selected (its first place still counts as the end of the cell before it)
            if (!range.Contains(p) || !range.Contains(p.GetPositionAtOffset(1)!)) continue;
            switch (kind)
            {
                case TextPointerContext.EmbeddedElement:
                    marks?.Add(new Mark(s.Length, p.GetAdjacentElement(LogicalDirection.Forward) as UIElement));
                    places?.Add(p);
                    s.Append(' ');
                    break;
                case TextPointerContext.Text:
                    var run = p.GetTextInRun(LogicalDirection.Forward);
                    if (p.GetPositionAtOffset(run.Length) is { } end && end.CompareTo(to) > 0) run = run[..p.GetOffsetToPosition(to)];
                    if (run == Pad) marks?.Add(new Mark(s.Length, null));
                    if (places is not null)
                        for (var i = 0; i < run.Length; i++) places.Add(p.GetPositionAtOffset(i)!);
                    s.Append(run);
                    break;
            }
        }
        return s.ToString();
    }

    /// <summary>Writes what an element says in place of the character that stands for it.</summary>
    private static void Replace(TextPointer at, UIElement? element)
    {
        if (element is not CodeBlockView code || at.Paragraph is not { } p)
        {
            new TextRange(at, at.GetPositionAtOffset(1)!).Text = Said(element);
            return;
        }
        p.Inlines.Clear();
        (p.FontFamily, p.TextAlignment, p.LineHeight, p.Margin) = (Mono, TextAlignment.Left, double.NaN, new Thickness(0, 0, 0, 10));
        var lines = code.Code.ReplaceLineEndings("\n").Split('\n');
        for (var i = 0; i < lines.Length; i++)
        {
            if (i > 0) p.Inlines.Add(new LineBreak());
            if (lines[i].Length > 0) p.Inlines.Add(new Run(lines[i]) { FontFamily = Mono });
        }
    }

    /// <summary>Lists without bullets (tasks) become paragraphs: Word would number them.</summary>
    private static void Unlisted(BlockCollection blocks)
    {
        foreach (var b in blocks.ToList())
        {
            if (b is Section s) Unlisted(s.Blocks);
            if (b is not List list) continue;
            foreach (var item in list.ListItems) Unlisted(item.Blocks);
            if (list.MarkerStyle != TextMarkerStyle.None) continue;
            foreach (var inner in list.ListItems.SelectMany(static i => i.Blocks).ToList())
            {
                inner.SiblingBlocks!.Remove(inner);
                blocks.InsertBefore(list, inner);
            }
            blocks.Remove(list);
        }
    }

    /// <summary>Takes the look of the theme away: its colors, and lists of fonts, which other programs cannot read.</summary>
    private static void Plain(System.Collections.IEnumerable elements)
    {
        foreach (var e in elements.OfType<TextElement>())
        {
            e.ClearValue(TextElement.BackgroundProperty);
            e.ClearValue(TextElement.ForegroundProperty);
            if (e is Block { BorderBrush: not null } b) b.BorderBrush = Brushes.Silver;
            if (e is TableCell c) (c.BorderBrush, c.BorderThickness) = (Brushes.Silver, new Thickness(1));
            if (e is ListItem { BorderBrush: not null } i) i.BorderBrush = Brushes.Silver;
            if (e.ReadLocalValue(TextElement.FontWeightProperty) is FontWeight w && w == FontWeights.SemiBold) e.FontWeight = FontWeights.Bold; // RTF knows no other
            if (e.ReadLocalValue(TextElement.FontFamilyProperty) is FontFamily f && f.Source.Contains(','))
                e.FontFamily = f.Source.StartsWith("Segoe", StringComparison.OrdinalIgnoreCase) ? Body : f.Source.StartsWith("Cambria", StringComparison.OrdinalIgnoreCase) ? Formula : Mono;
            Plain(LogicalTreeHelper.GetChildren(e));
        }
    }
}
