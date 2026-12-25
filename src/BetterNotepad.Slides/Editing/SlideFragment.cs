using System.Collections.Immutable;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

/// <summary>
/// Something copied out of a presentation: text, shapes or slides, with all they need (pictures, charts, their master). It holds on to
/// the version it was taken from, so it can be pasted after more edits; the source's package must stay open until then.
/// </summary>
public sealed record SlideFragment
{
    internal Presentation Source { get; init; } = null!;
    internal OfficePackage Package { get; init; } = null!;

    /// <summary>The page shapes and text came from.</summary>
    internal string Page { get; init; } = "";

    /// <summary>Copied shapes in measures of the slide, from back to front.</summary>
    public ImmutableArray<Shape> Shapes { get; init; } = [];

    /// <summary>Copied text.</summary>
    public ImmutableArray<TextParagraph> Paragraphs { get; init; } = [];

    /// <summary>Copied slides.</summary>
    public ImmutableArray<Slide> Slides { get; init; } = [];

    /// <summary>As plain text: paragraphs as lines, cells with tabs between.</summary>
    public string PlainText { get; init; } = "";

    public bool IsText => !Paragraphs.IsEmpty;

    /// <summary>Charts are among the shapes.</summary>
    public bool HasCharts => Shapes.SelectMany(static s => s.Descendants()).Any(static s => s is ChartShape);

    /// <summary>
    /// Shapes, pictures and charts as Office programs put them on the clipboard: the package in the format "Art::GVML ClipFormat". Null when
    /// there is nothing in it this can read; the clipboard has other forms besides, a picture at least.
    /// </summary>
    public static SlideFragment? FromOffice(byte[] package)
    {
        try
        {
            return OfficeClip.Read(package) is { } f && f.IsWhole() ? f : null;
        }
        catch (Exception)
        {
            // whatever another program has put there, pasting never fails because of it
            return null;
        }
    }

    /// <summary>The package of an Office program holds a chart, whether it can be read or not: then its picture says more than the text beside it.</summary>
    public static bool IsChartOfOffice(byte[] package)
    {
        try
        {
            using var p = OfficePackage.Open(package);
            return p.PartNames.Any(static n => n.Contains("chart", StringComparison.OrdinalIgnoreCase));
        }
        catch (Exception)
        {
            return false;
        }
    }

    /// <summary>Every picture has its part and every chart its part and at least one number: else they would be empty boxes.</summary>
    private bool IsWhole()
    {
        return Shapes.SelectMany(static s => s.Descendants()).All(s => s switch
        {
            ChartShape c => PartOf(c.RelId) is { } chart && new Office.Charts.ChartEditor(Package.ReadText(chart)).Read().Groups
                .Any(static g => g.Series.Any(static y => y.Values.Numbers.Any(static v => v is { } n && double.IsFinite(n)))),
            PictureShape { ImageRelId: { } id } => PartOf(id) is not null,
            _ => true,
        });

        string? PartOf(string id) => Package.RelById(Page, id) is { External: false } r && Package.Exists(r.Target) ? r.Target : null;
    }

    /// <summary>A block of cells: over the cells of another table it replaces their texts, elsewhere it is a table.</summary>
    public bool IsCells { get; init; }
}
