namespace BetterNotepad.Slides.Writing;

/// <summary>Content types and relationship addresses of PowerPoint's parts.</summary>
internal static class ContentTypes
{
    public const string ThemeOverride = "application/vnd.openxmlformats-officedocument.themeOverride+xml";
    private const string Base = "application/vnd.openxmlformats-officedocument.presentationml.";

    public const string Slide = Base + "slide+xml", Layout = Base + "slideLayout+xml", Master = Base + "slideMaster+xml", Notes = Base + "notesSlide+xml", NotesMaster = Base + "notesMaster+xml",
        HandoutMaster = Base + "handoutMaster+xml", OldComments = Base + "comments+xml", OldAuthors = Base + "commentAuthors+xml", Properties = Base + "presProps+xml", ViewProperties = Base + "viewProps+xml",
        TableStyles = Base + "tableStyles+xml", Theme = "application/vnd.openxmlformats-officedocument.theme+xml", Comments = "application/vnd.ms-powerpoint.comments+xml", Authors = "application/vnd.ms-powerpoint.authors+xml",
        Workbook = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    public const string CommentsLink = "http://schemas.microsoft.com/office/2018/10/relationships/comments", AuthorsLink = "http://schemas.microsoft.com/office/2018/10/relationships/authors",
        MediaLink = "http://schemas.microsoft.com/office/2007/relationships/media";

    public static string Of(SlideFormat format) => format switch
    {
        SlideFormat.MacroPresentation => "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml", SlideFormat.Template => Base + "template.main+xml",
        SlideFormat.MacroTemplate => "application/vnd.ms-powerpoint.template.macroEnabled.main+xml", SlideFormat.Show => Base + "slideshow.main+xml",
        SlideFormat.MacroShow => "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml", _ => Base + "presentation.main+xml",
    };

    public static bool HasMacros(SlideFormat format) => format is SlideFormat.MacroPresentation or SlideFormat.MacroTemplate or SlideFormat.MacroShow;
}
