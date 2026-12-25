namespace BetterNotepad.Sheet;

/// <summary>A piece of a cell's text with its own font; without one it takes the cell's.</summary>
public sealed record TextRun(string Text, CellFont? Font);

/// <summary>Text whose parts look different.</summary>
public sealed record RichText(Seq<TextRun> Runs)
{
    public string Text { get; } = string.Concat(((IEnumerable<TextRun>)Runs).Select(r => r.Text));
}
