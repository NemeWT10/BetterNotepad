using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;

namespace BetterNotepad.Modules.Slides;

/// <summary>PowerPoint tabs: .pptx and its relatives, old .ppt. The engine is made with the first one shown.</summary>
internal static class SlidesModule
{
    public static void Register()
    {
        DocumentManager.I.RegisterFactory(new Factory());
        OfficeEngines.Register(DocumentKind.Slides, () => new SlidesEngine());
    }

    private sealed class Factory : IDocumentFactory
    {
        public DocumentKind Kind => DocumentKind.Slides;

        public Document Create(string path, Guid? id = null) => new SlidesFile(path, id);

        public Document CreateUntitled(Guid? id = null) => new SlidesFile(null, id);
    }
}

/// <summary>A presentation in a tab.</summary>
public sealed class SlidesFile(string? path, Guid? id = null) : OfficeDocument(path, id)
{
    public override DocumentKind Kind => DocumentKind.Slides;

    protected override OfficeNewOptions NewOptions() => base.NewOptions() with { WideSlides = SettingsService.I.Get<SlidesSettings>().WideSlides };

    protected override int PictureWidth => SettingsService.I.Get<SlidesSettings>().PictureWidth;
}
