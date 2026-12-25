using BetterNotepad.Office.Formats;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>Rich Text Format, read into a docx and written from one.</summary>
internal sealed class RtfConverter : IForeignConverter
{
    public ForeignResult Read(ForeignFormat format, byte[] file, ForeignOptions options) => RtfReader.Convert(file);

    public ForeignResult Write(ForeignFormat format, byte[] package, ForeignOptions options) => RtfWriter.Write(package);
}
