using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.View;

// Paper, margins, columns, headers and page numbers.
public sealed partial class WordView
{
    // millimeters as Word's own menus have them
    private static readonly Dictionary<string, (double Top, double Bottom, double Left, double Right)> Margins = new()
    {
        ["normal"] = (25, 25, 25, 25), ["narrow"] = (12.7, 12.7, 12.7, 12.7), ["moderate"] = (25.4, 25.4, 19.1, 19.1), ["wide"] = (25.4, 25.4, 50.8, 50.8),
    };

    private static readonly Dictionary<string, (int Width, int Height)> Papers = new()
    {
        ["a4"] = (11906, 16838), ["a5"] = (8391, 11906), ["a3"] = (16838, 23811), ["b5"] = (10319, 14571), ["letter"] = (12240, 15840), ["legal"] = (12240, 20160),
    };

    private SectionProps Section => Editor.SectionAt(BodyPlace);

    /// <summary>The caret, or for one in a header or note the page it is on.</summary>
    private DocPosition BodyPlace => Around == StoryKind.Body || _page >= _host.Pages.Count ? Around == StoryKind.Body ? Document.Outside(Editor.Caret) : Document.Start(StoryId.Body)
        : Document.Nearest(new DocPosition(StoryId.Body, BlockPath.Of(_host.Pages[_page].FirstBlock), 0));

    private static int Mm(double mm) => (int)Math.Round(mm / 25.4 * 1440);

    private void SetMargins(string v)
    {
        if (!Margins.TryGetValue(v, out var m)) return;
        Editor.ChangeSection(s => s with { MarginTop = Mm(m.Top), MarginBottom = Mm(m.Bottom), MarginLeft = Mm(m.Left), MarginRight = Mm(m.Right), Raw = null });
    }

    private static string? MarginsName(SectionProps s)
    {
        foreach (var (name, m) in Margins)
            if (Near(s.MarginTop, m.Top) && Near(s.MarginBottom, m.Bottom) && Near(s.MarginLeft, m.Left) && Near(s.MarginRight, m.Right)) return name;
        return null;

        static bool Near(int twips, double mm) => Math.Abs(twips - Mm(mm)) <= 12;
    }

    /// <summary>Turning the paper turns the margins with it, as Word does.</summary>
    private void SetOrientation(string v)
    {
        var wide = v == "landscape";
        Editor.ChangeSection(s => s.PageWidth > s.PageHeight == wide ? s : s with
        {
            PageWidth = s.PageHeight, PageHeight = s.PageWidth, Landscape = wide, Raw = null,
            MarginTop = wide ? s.MarginLeft : s.MarginRight, MarginBottom = wide ? s.MarginRight : s.MarginLeft, MarginLeft = wide ? s.MarginBottom : s.MarginTop, MarginRight = wide ? s.MarginTop : s.MarginBottom,
        });
    }

    private void SetPaper(string v)
    {
        if (!Papers.TryGetValue(v, out var p)) return;
        Editor.ChangeSection(s => s.PageWidth > s.PageHeight ? s with { PageWidth = p.Height, PageHeight = p.Width, Raw = null } : s with { PageWidth = p.Width, PageHeight = p.Height, Raw = null });
    }

    private static string? PaperName(SectionProps s)
    {
        int w = Math.Min(s.PageWidth, s.PageHeight), h = Math.Max(s.PageWidth, s.PageHeight);
        foreach (var (name, p) in Papers)
            if (Math.Abs(p.Width - w) <= 15 && Math.Abs(p.Height - h) <= 15) return name;
        return null;
    }

    private static string? ColumnsName(SectionProps s) => s.ColumnSizes is { Count: 2 } c ? c[0].Width < c[1].Width ? "left" : c[0].Width > c[1].Width ? "right" : "two" : s.Columns switch { <= 1 => "one", 2 => "two", 3 => "three", _ => null };

    private void SetColumns(string v) => Editor.ChangeSection(s =>
    {
        const int gap = 708;
        var room = s.PageWidth - s.MarginLeft - s.MarginRight - s.Gutter;
        s = s with { Raw = null, ColumnSizes = null, ColumnSpace = gap };
        if (v is not ("left" or "right")) return s with { Columns = v switch { "two" => 2, "three" => 3, _ => 1 } };
        // the narrow one has about half of the other's width
        int narrow = (room - gap) * 317 / 1000, wide = room - gap - narrow;
        return s with { Columns = 2, ColumnSizes = v == "left" ? [new ColumnSize(narrow, gap), new ColumnSize(wide, 0)] : [new ColumnSize(wide, gap), new ColumnSize(narrow, 0)] };
    });

    private void OpenColumnsForm()
    {
        var s = Section;
        Form("columns.title", v => Editor.ChangeSection(x => x with { Columns = (int)(double)v["count"], ColumnSpace = Twips((double)v["space"]), ColumnLine = (bool)v["line"], ColumnSizes = null, Raw = null }, (bool)v["all"]),
            Number("count", "columns.count", Math.Max(1, s.Columns), 1, 12), Cm("space", "columns.space", s.ColumnSpace / 20.0, 0, 20), new Office.Wpf.Controls.FormCheck("line", Labels["columns.line"], s.ColumnLine), new Office.Wpf.Controls.FormCheck("all", Labels["page.all"], false));
    }

    /// <summary>Whether the words of the selected paragraphs stay whole although the document divides words.</summary>
    private void SuppressHyphens(bool on) => Editor.Group(EditKind.ParagraphFormat, () =>
    {
        Editor.FormatParagraphs(p => p with { SuppressHyphens = on ? true : null });
        // the style may ask for it as well
        if (!on && Editor.GetFormat().Paragraph.Props.SuppressHyphens == true) Editor.FormatParagraphs(p => p with { SuppressHyphens = false });
    });

    private void OpenHyphenationForm()
    {
        var s = Document.Settings;
        var fields = new List<Office.Wpf.Controls.FormField>
        {
            new Office.Wpf.Controls.FormCheck("auto", Labels["hyphenation.auto"], s.AutoHyphenation), new Office.Wpf.Controls.FormCheck("caps", Labels["hyphenation.caps"], !s.DoNotHyphenateCaps),
            Number("limit", "hyphenation.limit", s.ConsecutiveHyphenLimit, 0, 99), Cm("zone", "hyphenation.zone", s.HyphenationZone / 20.0, 0, 10), new Office.Wpf.Controls.FormNote(Labels["hyphenation.note"]),
        };
        Form("hyphenation.title", v => Editor.ChangeSettings(x => x with
        {
            AutoHyphenation = (bool)v["auto"], DoNotHyphenateCaps = !(bool)v["caps"], ConsecutiveHyphenLimit = (int)(double)v["limit"], HyphenationZone = Twips((double)v["zone"]),
        }), [.. fields]);
    }

    private void OpenPageForm()
    {
        var s = Section;
        Form("page.title", v => Editor.ChangeSection(x => x with
        {
            PageWidth = Twips((double)v["width"]), PageHeight = Twips((double)v["height"]), Landscape = (double)v["width"] > (double)v["height"], MarginTop = Twips((double)v["top"]), MarginBottom = Twips((double)v["bottom"]), MarginLeft = Twips((double)v["left"]),
            MarginRight = Twips((double)v["right"]), HeaderDistance = Twips((double)v["header"]), FooterDistance = Twips((double)v["footer"]), Raw = null,
        }, (bool)v["all"]), Cm("top", "page.top", Math.Abs(s.MarginTop) / 20.0), Cm("bottom", "page.bottom", Math.Abs(s.MarginBottom) / 20.0), Cm("left", "page.left", s.MarginLeft / 20.0), Cm("right", "page.right", s.MarginRight / 20.0),
            Cm("width", "page.width", s.PageWidth / 20.0, 1), Cm("height", "page.height", s.PageHeight / 20.0, 1), Cm("header", "page.header", s.HeaderDistance / 20.0), Cm("footer", "page.footer", s.FooterDistance / 20.0),
            new Office.Wpf.Controls.FormCheck("all", Labels["page.all"], Editor.SectionNumber(Document.End(StoryId.Body)) == 0));
    }

    // ───────────── headers and page numbers ─────────────

    private void InsertHeader(bool footer, string kind)
    {
        OpenHeader(CurrentPage, footer);
        var story = Editor.Caret.Story;
        if (story.Kind != (footer ? StoryKind.Footer : StoryKind.Header)) return;
        Editor.Group(EditKind.HeaderFooter, () =>
        {
            Editor.Select(new DocRange(Document.Start(story), Document.End(story)));
            Editor.DeleteSelection();
            if (kind == "three")
            {
                // left, middle, right: Word's own tab stops of the header style
                Editor.TypeText(Labels["hf.text"] + "\t" + Labels["hf.text"] + "\t" + Labels["hf.text"]);
                Editor.Select(new DocRange(Document.Start(story), Document.Start(story).At(Labels["hf.text"].Length)));
            }
            else if (kind == "title")
            {
                Editor.TypeText(Labels["hf.title"]);
                Editor.SetParagraphBorders(footer ? BorderSides.Top : BorderSides.Bottom, new WBorder("single", WColor.Automatic, 4, 4));
                Editor.Select(new DocRange(Document.Start(story), Document.End(story)));
            }
        });
    }

    private void InsertPageNumber(string where)
    {
        var parts = where.Split('.');
        if (parts.Length == 2)
        {
            OpenHeader(CurrentPage, parts[0] == "bottom");
            var story = Editor.Caret.Story;
            if (story.Kind is not (StoryKind.Header or StoryKind.Footer)) return;
            Editor.Group(EditKind.HeaderFooter, () =>
            {
                // text that is there already keeps its line
                var end = Document.End(story);
                if (Document.ParagraphAt(end).Text.Length > 0)
                {
                    Editor.Select(end);
                    Editor.InsertParagraph();
                }
                Editor.SetAlign(parts[1] switch { "center" => ParaAlign.Center, "right" => ParaAlign.Right, _ => ParaAlign.Left });
                Editor.InsertPageNumber();
            });
        }
        else Editor.InsertPageNumber();
    }

    /// <summary>Takes PAGE fields out of all headers and footers.</summary>
    private void RemovePageNumbers() => Editor.Group(EditKind.HeaderFooter, () =>
    {
        foreach (var story in Document.AllStories().Where(s => Document.Outside(s.Id).Kind is StoryKind.Header or StoryKind.Footer).ToList())
            foreach (var (path, p) in Document.Paragraphs(story.Id).ToList())
                foreach (var m in p.Marks.Where(static m => m.Mark.FieldType == "PAGE").Reverse())
                {
                    var end = p.Marks.FirstOrDefault(x => x.Mark.Kind == MarkKind.FieldEnd && x.Mark.Id == m.Mark.Id);
                    if (end.Mark is not null) Editor.Delete(new DocRange(new DocPosition(story.Id, path, m.Offset), new DocPosition(story.Id, path, end.Offset)), EditKind.HeaderFooter);
                }
    });

    private void ConnectHeader(RibbonCommands c)
    {
        bool In() => InHeader;
        Set<string>("word.field.insert", f => Editor.InsertField(f, FieldPreview(f)));
        c.Choices("word.field.insert", () => [.. new[] { "PAGE", "NUMPAGES", "SECTION", "TITLE", "AUTHOR", "FILENAME", "DATE" }.Select(f => new RibbonChoice(f, Labels["field." + f.ToLowerInvariant()]))]);
        c.Add("word.hf.header", () => OpenHeader(_page, false), () => CanEdit && In()).Add("word.hf.footer", () => OpenHeader(_page, true), () => CanEdit && In());
        c.Add("word.hf.prev", () => StepSection(-1), In).Add("word.hf.next", () => StepSection(1), In).Add("word.hf.close", () => LeaveHeader(), In);
        Switch("word.hf.linked", () =>
        {
            if (HeaderHere() is not { Section: > 0 } h) return;
            Editor.LinkHeaderToPrevious(h.Section, h.Kind, h.Footer, !IsLinked(h));
        }, () => HeaderHere() is { } h && IsLinked(h), () => HeaderHere() is { Section: > 0 });
        Check("word.hf.first", v => { if (Writable()) Edit(() => Editor.SetDifferentFirstPage(v)); }, () => Section.TitlePage, () => CanEdit);
        Check("word.hf.oddeven", v => { if (Writable()) Edit(() => Editor.SetDifferentOddEven(v)); }, () => Document.Settings.EvenAndOddHeaders, () => CanEdit);
        Check("word.hf.body", v => { _hidesBody = !v; _surface.RedrawOver(); }, () => !_hidesBody);
        Set<double>("word.hf.top", v => Editor.ChangeSection(s => s with { HeaderDistance = Twips(v), Raw = null }), () => Section.HeaderDistance / 20.0);
        Set<double>("word.hf.bottom", v => Editor.ChangeSection(s => s with { FooterDistance = Twips(v), Raw = null }), () => Section.FooterDistance / 20.0);
    }

    /// <summary>While a header is edited the text of the page can be hidden altogether.</summary>
    private bool _hidesBody;

    private string FieldPreview(string field) => field switch { "PAGE" => PageTextOf(BodyPlace) ?? "1", "NUMPAGES" => _host.Pages.Count.ToString(Labels.Culture), "SECTION" => (Editor.SectionNumber(BodyPlace) + 1).ToString(Labels.Culture), "DATE" => DateTime.Now.ToString("d", Labels.Culture), _ => Labels["field." + field.ToLowerInvariant()] };

    /// <summary>A section without a header of its own shows the one before.</summary>
    private bool IsLinked((int Section, HeaderKind Kind, bool Footer) h) => h.Section > 0 && Editor.HeaderOf(h.Section, h.Kind, h.Footer) == Editor.HeaderOf(h.Section - 1, h.Kind, h.Footer);
}
