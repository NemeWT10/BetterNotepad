using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Legacy;

/// <summary>The streams of an old file on their way to the converter, without macros and the programs of controls.</summary>
internal sealed class OldFile
{
    public OldFile(CompoundFile file)
    {
        long total = 0;
        foreach (var path in file.StreamPaths)
        {
            // embedded objects and controls have folders of their own; their pictures are kept with the text
            if (path.Contains('/') || path.StartsWith("_VBA_PROJECT", StringComparison.OrdinalIgnoreCase)) continue;
            // streams of a broken file may share their sectors: their sum is not bounded by the size of the file
            if ((total += file.SizeOf(path)) > 2 * FormatConverter.MaxLength) throw new InvalidDataException("The streams are larger than the file.");
            try
            {
                Streams[path] = file.Read(path);
            }
            catch (InvalidDataException) when (path.Equals("Pictures", StringComparison.OrdinalIgnoreCase))
            {
                // a presentation without its pictures is still worth opening
            }
        }
    }

    /// <summary>By name; only the ones on the top level, where the document itself is.</summary>
    public Dictionary<string, byte[]> Streams { get; } = new(StringComparer.OrdinalIgnoreCase);
}
