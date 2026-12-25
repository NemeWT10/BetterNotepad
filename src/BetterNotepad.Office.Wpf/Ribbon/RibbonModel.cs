namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>How an item behaves; how big it is shown depends on the room.</summary>
public enum RibbonKind
{
    /// <summary>Runs its command.</summary>
    Button,
    /// <summary>Runs its command and shows <see cref="RibbonState.Checked"/>.</summary>
    Toggle,
    /// <summary>Runs its command; the arrow opens its popup. Shows <see cref="RibbonState.Checked"/> too.</summary>
    Split,
    /// <summary>Only opens its popup.</summary>
    Menu,
    /// <summary>Split button with the last color as a line under the icon; command value: <see cref="RibbonColor"/>.</summary>
    Color,
    /// <summary>Text field with a list; <see cref="RibbonState.Value"/> is shown. Without <see cref="RibbonItem.Editable"/> only the list is used.</summary>
    Combo,
    /// <summary>Number field with arrows; the value is a double in points (percent for <see cref="RibbonUnit.Percent"/>, seconds for <see cref="RibbonUnit.Seconds"/>).</summary>
    Spin,
    /// <summary>Check box with its label; command value: the new bool.</summary>
    Check,
    /// <summary>A strip of choices with preview, supplied by <see cref="IRibbonCommands.Choices"/>; command value: the choice's value.</summary>
    Gallery,
}

/// <summary>The unit a <see cref="RibbonKind.Spin"/> field shows; lengths are points for the command in any case.</summary>
public enum RibbonUnit { None, Points, Centimeters, Percent, Seconds }

/// <summary>
/// One command of a ribbon as data. <see cref="Id"/> is the command id and the key of its texts: "word.bold" is the label, "word.bold.tip" the
/// longer explanation in the tooltip (optional).
/// </summary>
public sealed record RibbonItem(string Id, RibbonKind Kind, string Icon)
{
    /// <summary>The usual shortcut as shown in the tooltip; <see cref="RibbonLabels.Keys"/> wins when the user changed it.</summary>
    public string? Keys { get; init; }

    public RibbonPopup? Popup { get; init; }

    /// <summary>Stays large when the rest of its group already shrank (Paste).</summary>
    public bool Hero { get; init; }

    /// <summary>In a row of icons: shows the label next to the icon while there is room.</summary>
    public bool Wide { get; init; }

    /// <summary>In a column: never shows the label, only the icon (the nine places of text in a cell).</summary>
    public bool IconOnly { get; init; }

    /// <summary>Width of a field, or of one cell of a gallery.</summary>
    public double Width { get; init; }

    public bool Editable { get; init; }

    /// <summary>Fewest and most cells of a gallery inside the ribbon.</summary>
    public (int Min, int Max) Cells { get; init; }

    /// <summary>A gallery shows the name under each picture.</summary>
    public bool Labels { get; init; }

    public RibbonUnit Unit { get; init; }

    /// <summary>Range and arrow step of a spin field, in its unit.</summary>
    public (double Min, double Max, double Step) Range { get; init; }
}

/// <summary>A part of a group: how items stand next to each other.</summary>
public abstract record RibbonBlock;

/// <summary>One large button.</summary>
public sealed record BigBlock(RibbonItem Item) : RibbonBlock;

/// <summary>Icon + text rows below each other, three to a column; an optional caption takes the first row.</summary>
public sealed record StackBlock(params RibbonItem[] Items) : RibbonBlock
{
    /// <summary>Text key of the caption.</summary>
    public string? Caption { get; init; }
}

/// <summary>Two rows of small icons and fields in clusters with a little air between them.</summary>
public sealed record RowsBlock(RibbonItem[][] First, RibbonItem[][] Second) : RibbonBlock;

/// <summary>A gallery strip; takes the room other groups leave.</summary>
public sealed record GalleryBlock(RibbonItem Item) : RibbonBlock;

/// <summary>A labelled group. <see cref="Icon"/> is shown when the group shrinks to one button.</summary>
public sealed record RibbonGroup(string Id, string Icon, params RibbonBlock[] Blocks)
{
    /// <summary>Command of the small button in the corner that opens the full dialog.</summary>
    public string? Launcher { get; init; }

    /// <summary>Groups with a lower rank shrink first; equal ranks from right to left.</summary>
    public int Rank { get; init; }

    /// <summary>Becomes one button only after the other groups have become as small as they can.</summary>
    public bool Keep { get; init; }
}

/// <summary>A tab; with a <see cref="Context"/> it is only there while such a thing is selected ("table", "picture", …). Its groups are made when it is shown first.</summary>
public sealed class RibbonTab
{
    private readonly Lazy<RibbonGroup[]> _groups;

    public RibbonTab(string id, params RibbonGroup[] groups) : this(id, null, () => groups)
    {
    }

    public RibbonTab(string id, string? context, Func<RibbonGroup[]> groups)
    {
        (Id, Context) = (id, context);
        _groups = new Lazy<RibbonGroup[]>(groups);
    }

    public string Id { get; }

    public string? Context { get; }

    /// <summary>A context tab that stands before the others: it is about the whole document while it is there (the slide master).</summary>
    public bool First { get; init; }

    public RibbonGroup[] Groups => _groups.Value;
}

/// <summary>A whole ribbon as data: no behavior, no texts. <see cref="Quick"/> are the small buttons at the end of the tab row.</summary>
public sealed record RibbonDefinition(RibbonItem[] Quick, RibbonTab[] Tabs)
{
    public IEnumerable<RibbonItem> Items(RibbonTab tab) => tab.Groups.SelectMany(static g => g.Blocks).SelectMany(static b => b switch
    {
        BigBlock x => [x.Item],
        StackBlock x => x.Items,
        RowsBlock x => x.First.Concat(x.Second).SelectMany(static c => c),
        GalleryBlock x => new[] { x.Item },
        _ => [],
    });

    /// <summary>Every command the ribbon can run, each once: what the module has to connect.</summary>
    public IReadOnlyList<RibbonCommandInfo> Commands()
    {
        var found = new Dictionary<string, RibbonCommandInfo>(StringComparer.Ordinal);
        foreach (var i in Quick) Item(i);
        foreach (var tab in Tabs)
        {
            foreach (var i in Items(tab)) Item(i);
            foreach (var g in tab.Groups)
                if (g.Launcher is { } l) Add(l, "");
        }
        return [.. found.Values];

        void Add(string id, string value)
        {
            if (!found.TryGetValue(id, out var known) || known.Value.Length == 0) found[id] = new RibbonCommandInfo(id, value);
        }

        void Item(RibbonItem i)
        {
            if (i.Kind != RibbonKind.Menu)
                Add(i.Id, i.Kind switch { RibbonKind.Color => i.Popup?.Parts.Any(static p => p is ColorsPart) == false ? "string" : "RibbonColor", // the highlighter has named colors
                    RibbonKind.Spin => "double", RibbonKind.Check => "bool", RibbonKind.Combo => i.Id.EndsWith(".size", StringComparison.Ordinal) ? "double" : "string", RibbonKind.Gallery => "choice", _ => "" });
            if (i.Popup is { } p) Popup(p);
        }

        void Popup(RibbonPopup p)
        {
            foreach (var part in p.Parts)
                switch (part)
                {
                    case EntriesPart x: Entries(x.Entries); break;
                    case CellsPart x: Entries(x.Entries); break;
                    case ChoicesPart x: Add(x.Command, "choice"); break;
                    case ColorsPart x: Add(x.Command, "RibbonColor"); break;
                    case FontsPart x: Add(x.Command, "string"); break;
                    case SizesPart x: Add(x.Command, "double"); break;
                    case TableSizePart x: Add(x.Command, "TableSize"); break;
                    case SymbolsPart x: Add(x.Command, "string"); break;
                    case EquationsPart x: Add(x.Command, "MathGalleryItem"); break;
                    case MathSymbolsPart x: Add(x.Command, "string"); break;
                }
        }

        void Entries(RibbonEntry[] entries)
        {
            foreach (var e in entries)
            {
                if (e.Popup is { } sub) Popup(sub);
                else if (e.Id.Length > 0) Add(e.Command ?? e.Id, e.Value is null ? "" : e.Value is double ? "double" : "string");
            }
        }
    }
}

/// <summary>A command id with the type of the value it is run with ("" = none).</summary>
public readonly record struct RibbonCommandInfo(string Id, string Value);

/// <summary>What opens under a button: parts below each other.</summary>
public sealed record RibbonPopup(params RibbonPart[] Parts)
{
    /// <summary>Above this height all parts scroll together (the shapes); 0 = the popup is as tall as its parts.</summary>
    public double MaxHeight { get; init; }
}

/// <summary>A part of a popup.</summary>
public abstract record RibbonPart
{
    /// <summary>Text key of a small heading above the part.</summary>
    public string? Heading { get; init; }
}

/// <summary>Menu rows.</summary>
public sealed record EntriesPart(params RibbonEntry[] Entries) : RibbonPart;

/// <summary>A grid of small drawings.</summary>
public sealed record CellsPart(int Columns, double CellWidth, double CellHeight, params RibbonEntry[] Entries) : RibbonPart
{
    /// <summary>Shows the label under each drawing (otherwise it is the tooltip).</summary>
    public bool Labels { get; init; }
}

/// <summary>Content of the document (styles, functions, names): <see cref="IRibbonCommands.Choices"/> supplies it when the popup opens. One column = rows.</summary>
public sealed record ChoicesPart(string Command, int Columns = 1, double CellWidth = 260, double CellHeight = 30) : RibbonPart
{
    /// <summary>In a grid: shows the name under each picture (otherwise it is the tooltip).</summary>
    public bool Labels { get; init; }

    /// <summary>A taller grid scrolls.</summary>
    public double MaxHeight { get; init; } = 420;
}

/// <summary>The color palette. <see cref="Empty"/> is the text key of its first row ("Automatic", "No color").</summary>
public sealed record ColorsPart(string Command, string Empty) : RibbonPart;

/// <summary>Font names drawn in their own font.</summary>
public sealed record FontsPart(string Command) : RibbonPart;

/// <summary>Common font sizes.</summary>
public sealed record SizesPart(string Command) : RibbonPart;

/// <summary>Rows × columns chosen by moving over a grid; command value: <see cref="TableSize"/>.</summary>
public sealed record TableSizePart(string Command) : RibbonPart;

/// <summary>Characters that are not on the keyboard; command value: the character as a string.</summary>
public sealed record SymbolsPart(string Command) : RibbonPart;

/// <summary>
/// Structures for equations with empty places ("math.frac": a category of <see cref="BetterNotepad.Office.Equations.MathGallery"/>), or with "" the ready equations;
/// command value: the <see cref="BetterNotepad.Office.Equations.MathGalleryItem"/>.
/// </summary>
public sealed record EquationsPart(string Command, string Category) : RibbonPart;

/// <summary>Symbols for equations; command value: the character as a string.</summary>
public sealed record MathSymbolsPart(string Command) : RibbonPart;

/// <summary>
/// A row or cell of a popup. By default its <see cref="Id"/> is the command; choices of one setting name the common command and their value:
/// <c>new("line.1.5") { Command = "word.spacing", Value = 1.5 }</c> runs "word.spacing" with 1.5 and is checked while that is the state's value.
/// </summary>
public sealed record RibbonEntry(string Id)
{
    /// <summary>A thin line between rows.</summary>
    public static readonly RibbonEntry Line = new("");

    public string? Command { get; init; }
    public object? Value { get; init; }
    public string? Icon { get; init; }

    /// <summary>Name of a little drawing (page with its margins, bullet list, …) instead of an icon.</summary>
    public string? Art { get; init; }

    public string? Keys { get; init; }

    /// <summary>A popup next to the row.</summary>
    public RibbonPopup? Popup { get; init; }
}

/// <summary>Size chosen in the table grid.</summary>
public readonly record struct TableSize(int Rows, int Columns);
