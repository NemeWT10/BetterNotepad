using BetterNotepad.Office.Wpf.Drawing;

namespace BetterNotepad.Slides.Wpf.Rendering;

/// <summary>Words a slide shows by itself: the prompts of empty placeholders and what stands for things that cannot be drawn. The app fills them from its PL / EN resources.</summary>
public sealed class SceneLabels
{
    public DrawingLabels Drawing { get; init; } = new();

    public string AddTitle { get; init; } = "Click to add title";
    public string AddSubtitle { get; init; } = "Click to add subtitle";
    public string AddText { get; init; } = "Click to add text";
    public string AddPicture { get; init; } = "Click the icon to add a picture";
    public string AddChart { get; init; } = "Click the icon to add a chart";
    public string AddTable { get; init; } = "Click the icon to add a table";
    public string AddMedia { get; init; } = "Click the icon to add a video or sound";
    public string AddDiagram { get; init; } = "Click the icon to add SmartArt";
    public string AddNotes { get; init; } = "Click to add notes";
    public string Date { get; init; } = "Date";
    public string Footer { get; init; } = "Footer";
    public string Header { get; init; } = "Header";

    internal string PromptOf(string type, bool notes) => type switch
    {
        "title" or "ctrTitle" => AddTitle, "subTitle" => AddSubtitle, "pic" or "clipArt" => AddPicture, "chart" => AddChart, "tbl" => AddTable, "media" => AddMedia, "dgm" => AddDiagram,
        "dt" => Date, "ftr" => Footer, "hdr" => Header, "sldNum" => "‹#›", _ => notes ? AddNotes : AddText,
    };
}
