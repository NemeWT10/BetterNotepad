using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>What the pages show: slides one per page, several per page, slides with their notes, or only the words.</summary>
public enum PrintedLayout { Slides, Handouts, Notes, Outline }

/// <summary>Colors of the print. Black and white: black writing and lines, white areas, gray pictures.</summary>
public enum PrintInk { Color, Gray, BlackAndWhite }

/// <summary>How a presentation is printed. The app may keep the one used last and hand it to the next print view.</summary>
public sealed record SlidesPrintOptions
{
    /// <summary>Slides per page the handouts know.</summary>
    public static readonly IReadOnlyList<int> Counts = [1, 2, 3, 4, 6, 9];

    public PrintedLayout Layout { get; init; }

    /// <summary>Of handouts: one of <see cref="Counts"/>; three have lines for writing beside them.</summary>
    public int PerPage { get; init; } = 6;

    /// <summary>Handouts go down the first column before the second, not across.</summary>
    public bool Down { get; init; }

    /// <summary>A name from <see cref="PrintPaper.All"/>.</summary>
    public string Paper { get; init; } = PrintPaper.Usual;

    /// <summary>Null = whichever way the slides come out larger.</summary>
    public bool? Landscape { get; init; }

    /// <summary>Slides as large as the paper allows; else with PowerPoint's wide edges, and never larger than they are.</summary>
    public bool Fill { get; init; } = true;

    /// <summary>A thin line around every slide; null = on handouts and notes pages.</summary>
    public bool? Frame { get; init; }

    public bool Hidden { get; init; }

    /// <summary>Marks on the slides and pages with the comments behind them.</summary>
    public bool Comments { get; init; }

    public PrintInk Ink { get; init; }

    /// <summary>Slides lose their background, and writing that needed a dark one becomes dark.</summary>
    public bool WhiteBackground { get; init; }

    /// <summary>The number of every slide below it (handouts).</summary>
    public bool SlideNumbers { get; init; } = true;

    public bool Date { get; init; } = true;
    public bool PageNumbers { get; init; } = true;
    public string Header { get; init; } = "";
    public string Footer { get; init; } = "";

    /// <summary>Notes pages of slides without notes are left out.</summary>
    public bool OnlyWithNotes { get; init; }

    /// <summary>A PDF of whole slides has pages of the slide's size instead of the paper's.</summary>
    public bool PdfInSlideSize { get; init; } = true;

    internal bool HasFrame => Frame ?? Layout is PrintedLayout.Handouts or PrintedLayout.Notes;

    /// <summary>What the file says (p:prnPr) and the texts its handout or notes master has; the rest as usual.</summary>
    public static SlidesPrintOptions Of(Presentation presentation)
    {
        var o = new SlidesPrintOptions { Header = TextOf(presentation, "hdr"), Footer = TextOf(presentation, "ftr") };
        if (presentation.Properties.Element.Child("p:prnPr") is not { } e) return o;
        var what = e["prnWhat"] ?? "slides";
        return o with
        {
            Layout = what switch { "notes" => PrintedLayout.Notes, "outline" => PrintedLayout.Outline, _ when what.StartsWith("handouts", StringComparison.Ordinal) => PrintedLayout.Handouts, _ => PrintedLayout.Slides },
            PerPage = what.StartsWith("handouts", StringComparison.Ordinal) && int.TryParse(what.AsSpan(8), out var n) && Counts.Contains(n) ? n : o.PerPage,
            Ink = e["clrMode"] switch { "gray" => PrintInk.Gray, "bw" => PrintInk.BlackAndWhite, _ => PrintInk.Color }, Hidden = e.Bool("hiddenSlides") == true, Frame = e.Bool("frameSlides") == true ? true : null,
        };
    }

    private static string TextOf(Presentation p, string kind) => ((p.HandoutMaster ?? p.NotesMaster)?.FindPlaceholder(kind) as AutoShape)?.Text?.PlainText.Replace('\n', ' ').Trim() ?? "";
}

/// <summary>A paper the print view offers, upright, in points.</summary>
public sealed record PrintPaper(string Name, double Width, double Height)
{
    private const double Mm = 72 / 25.4;

    public static readonly IReadOnlyList<PrintPaper> All = [new("A4", 210 * Mm, 297 * Mm), new("A5", 148 * Mm, 210 * Mm), new("A3", 297 * Mm, 420 * Mm), new("Letter", 612, 792), new("Legal", 612, 1008)];

    /// <summary>What printers of this country hold.</summary>
    public static string Usual => System.Globalization.RegionInfo.CurrentRegion.IsMetric ? "A4" : "Letter";

    public static PrintPaper Of(string name) => All.FirstOrDefault(p => p.Name == name) ?? All[0];
}
