using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>The text stored in fields: right for programs that only show it, and nothing else is touched for it.</summary>
public sealed class StoredFieldTests
{
    private static readonly DateTime Monday = new(2026, 12, 21, 12, 0, 0, DateTimeKind.Utc), Friday = new(2026, 12, 25, 12, 0, 0, DateTimeKind.Utc);

    /// <summary>Five slides with number and date, a number in a group, one in a table, and notes with a number; stored on a Monday.</summary>
    private static byte[] Deck()
    {
        using var package = NewPresentation.Create();
        var e = new PresentationEditor(PresentationReader.Read(package), package);
        var layout = e.Presentation.Masters[0].Layouts.First(static l => l.LayoutType == "obj").Part;
        for (var i = 1; i < 5; i++) e.AddSlide(i, layout);
        e.SetHeaderFooter(new HeaderFooter { Number = true, Date = true, DateType = "datetime1" }, all: true, exceptTitleSlides: false);
        foreach (var s in e.Presentation.Slides) e.EnsureNotes(s.Part);
        e.SetHeaderFooter(new HeaderFooter { Number = true }, all: true, exceptTitleSlides: false);
        // the last slide: numbers in other places too
        e.SelectPage(e.Presentation.Slides[4].Part);
        var a = e.AddShape("rect", new ShapeBox(0, 0, 1000000, 500000));
        e.InsertField("slidenum");
        var b = e.AddShape("rect", new ShapeBox(2000000, 0, 1000000, 500000));
        e.SelectShapes(a, b);
        e.GroupShapes();
        var table = e.AddTable(1, 1);
        e.Select(new TextPosition(new TextRef(e.Selection.Page, table, 0, 0), 0, 0));
        e.TypeText("Slide ");
        e.InsertField("slidenum");
        return PresentationWriter.Save(e.Presentation, package, Monday);
    }

    private static string Fields(OfficePackage p, string part, string type) => string.Join(' ', Regex.Matches(p.ReadText(part), $"<a:fld [^>]*type=\"{type}\"[^>]*>.*?<a:t>([^<]*)</a:t>.*?</a:fld>", RegexOptions.Singleline).Select(static m => m.Groups[1].Value));

    /// <summary>For every slide in order its stored numbers, those of its notes and its date.</summary>
    private static List<string> Stored(OfficePackage p) => [.. PresentationReader.Read(p).Slides.Select(s => $"{Fields(p, s.Part, "slidenum")} | {(s.Notes is { } n ? Fields(p, n.Part, "slidenum") : "-")} | {Fields(p, s.Part, "datetime1")}")];

    private static OfficePackage Changed(byte[] file, Action<PresentationEditor> change)
    {
        using var package = OfficePackage.Open(file);
        var e = new PresentationEditor(PresentationReader.Read(package), package);
        change(e);
        var saved = PresentationWriter.Save(e.Presentation, package, Friday);
        PptxCheck.Valid(saved);
        return OfficePackage.Open(saved);
    }

    [Fact]
    public void NumbersFollowTheirSlides()
    {
        var file = Deck();
        using var before = OfficePackage.Open(file);
        const string monday = "12/21/2026", friday = "12/25/2026";
        Assert.Equal([$"1 | 1 | {monday}", $"2 | 2 | {monday}", $"3 | 3 | {monday}", $"4 | 4 | {monday}", $"5 5 5 | 5 | {monday}"], Stored(before));
        var parts = PresentationReader.Read(before).Slides.Select(static s => (s.Part, Notes: s.Notes!.Part)).ToList();

        // the last slide in front of the fourth: only these two have another number
        using (var p = Changed(file, e => { e.SelectSlides([parts[4].Part]); e.MoveSlides(3); }))
        {
            Assert.Equal([$"1 | 1 | {monday}", $"2 | 2 | {monday}", $"3 | 3 | {monday}", $"4 4 4 | 4 | {friday}", $"5 | 5 | {friday}"], Stored(p));
            foreach (var (slide, notes) in parts.Take(3))
            {
                Assert.Equal(before.ReadBytes(slide), p.ReadBytes(slide));
                Assert.Equal(before.ReadBytes(notes), p.ReadBytes(notes));
            }
            // in the others nothing but the texts of fields is different
            foreach (var part in parts.Skip(3).SelectMany(static x => new[] { x.Part, x.Notes })) Assert.Equal(WithoutTexts(before.ReadText(part)), WithoutTexts(p.ReadText(part)));
            Handout.Give("stored-numbers", p.ToBytes());
        }
        using (var p = Changed(file, e => { e.SelectSlides([parts[1].Part]); e.DeleteSlides(); }))
        {
            Assert.Equal(["1 | 1", "2 | 2", "3 | 3", "4 4 4 | 4"], Stored(p).Select(static s => s[..s.LastIndexOf(" | ", StringComparison.Ordinal)]));
            Assert.Equal(before.ReadBytes(parts[0].Part), p.ReadBytes(parts[0].Part));
        }
        using (var p = Changed(file, e => { e.SelectSlides([parts[0].Part]); e.DuplicateSlides(); })) Assert.Equal(["1 | 1", "2 | 2", "3 | 3", "4 | 4", "5 | 5", "6 6 6 | 6"], Stored(p).Select(static s => s[..s.LastIndexOf(" | ", StringComparison.Ordinal)]));
        using (var p = Changed(file, static e => e.SetFirstNumber(10))) Assert.Equal(["10 | 10", "11 | 11", "12 | 12", "13 | 13", "14 14 14 | 14"], Stored(p).Select(static s => s[..s.LastIndexOf(" | ", StringComparison.Ordinal)]));

        static string WithoutTexts(string xml) => Regex.Replace(xml, "(?<=<a:t>)[^<]*(?=</a:t>)", "");
    }

    /// <summary>A date is written anew with its slide, not in all others.</summary>
    [Fact]
    public void DatesChangeOnlyWithTheirSlide()
    {
        var file = Deck();
        using var before = OfficePackage.Open(file);
        var parts = PresentationReader.Read(before).Slides.Select(static s => s.Part).ToList();
        using var p = Changed(file, e => { e.SelectPage(parts[2]); e.AddTextBox(new ShapeBox(0, 0, 1000000, 500000)); });
        Assert.Equal(["12/21/2026", "12/21/2026", "12/25/2026", "12/21/2026", "12/21/2026"], Stored(p).Select(static s => s.Split(" | ")[2]));
        foreach (var part in parts.Where((_, i) => i != 2)) Assert.Equal(before.ReadBytes(part), p.ReadBytes(part));
        // nothing changed: nothing written
        using var same = Changed(file, static _ => { });
        foreach (var part in before.PartNames) Assert.Equal(before.ReadBytes(part), same.ReadBytes(part));
    }

    /// <summary>Moving slides in a large deck does not read those whose number stays, nor those without one.</summary>
    [Fact]
    public void OnlySlidesWithAnotherNumberAreRead()
    {
        using var package = OfficePackage.Open(Deck());
        var p = PresentationReader.Read(package);
        var e = new PresentationEditor(p, package);
        e.SelectSlides([p.Slides[4].Part]);
        e.MoveSlides(3);
        var fields = StoredFields.HasNumber(p.Slides[0], package);
        Assert.True(fields);
        Assert.False(p.Slides[0].IsLoaded);
        PresentationWriter.Save(e.Presentation, package);
        Assert.False(p.Slides[0].IsLoaded);
    }

    [Fact]
    public void OddFieldsAreLeftWhole()
    {
        static string Now(string inside) => StoredFields.Current(PageContent.Read(Fragment.Parse($"<p:sld><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"x\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p>{inside}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>")), 7, Friday).Shapes[0].Xml is var x
            ? x[(x.IndexOf("<a:p>", StringComparison.Ordinal) + 5)..x.IndexOf("</a:p>", StringComparison.Ordinal)] : "";
        // one without content does not swallow the next, a kind nobody knows and a date without a language stay
        Assert.Equal("<a:fld id=\"1\" type=\"slidenum\"/><a:fld id=\"2\" type=\"slidenum\"><a:rPr/><a:t>7</a:t></a:fld>", Now("<a:fld id=\"1\" type=\"slidenum\"/><a:fld id=\"2\" type=\"slidenum\"><a:rPr/><a:t>‹#›</a:t></a:fld>"));
        const string other = "<a:fld id=\"1\" type=\"author\"><a:t>me &amp; you</a:t></a:fld><a:fld id=\"2\" type=\"datetime1\"><a:rPr/><a:t>1.1.2020</a:t></a:fld><a:fld id=\"3\" type=\"datetime99\"><a:rPr lang=\"pl-PL\"/><a:t>x</a:t></a:fld>";
        Assert.Equal(other, Now(other));
        Assert.Equal("<a:fld type=\"datetime1\" id=\"2\"><a:rPr b=\"1\" lang=\"pl-PL\"/><a:pPr/><a:t>25.12.2026</a:t></a:fld>", Now("<a:fld type=\"datetime1\" id=\"2\"><a:rPr b=\"1\" lang=\"pl-PL\"/><a:pPr/><a:t>1.1.2020</a:t></a:fld>"));
        Assert.Equal("<a:fld id=\"1\" type=\"slidenum\"><a:t>7</a:t></a:fld>", Now("<a:fld id=\"1\" type=\"slidenum\"><a:t/></a:fld>"));
    }
}
