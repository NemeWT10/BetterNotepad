using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Office.Tests.Formulas;

/// <summary>A formula with the cell it stands in. Results that depend on time or machine are not compared.</summary>
internal sealed record TruthCase(string Group, string Formula, CellRef At, bool Compared);

/// <summary>What Excel gave for a formula: the shown result and the formula in Polish.</summary>
internal sealed record TruthResult(string Set, CellRef At, string Formula, string Result, string Polish);

/// <summary>
/// The formulas computed by the real Excel and by the engine. "formulas.txt" lists the written ones; "varied" ones are made from them by
/// swapping one argument after another for awkward values. Every formula has a block of cells of its own on Sheet1, so that it can spill.
/// </summary>
internal static class TruthCases
{
    public const int BlockRows = 8, BlockColumns = 5, FirstRow = 99, FirstColumn = 25, Lines = 230, PartSize = 4600;

    private static readonly string[] Awkward = ["E1", "\"x\"", "\"3\"", "TRUE", "#N/A", "-1", "0", "1.7", "A1:A3", "", "1E+10", "{1,2}"];

    public static string Folder([System.Runtime.CompilerServices.CallerFilePath] string here = "") => Path.GetDirectoryName(here)!;

    public static List<TruthCase> Written() => Place(File.ReadLines(Path.Combine(Folder(), "formulas.txt")));

    /// <summary>Arguments that have to be references: Excel refuses a formula (and a whole file) with anything else there.</summary>
    private static bool NeedsReference(string function, int argument) => function switch
    {
        "RANK" or "RANK.EQ" or "RANK.AVG" or "CELL" => argument == 1,
        "SUMIF" or "AVERAGEIF" => argument != 1,
        "SUMIFS" or "AVERAGEIFS" or "MINIFS" or "MAXIFS" => argument % 2 == 1 || argument == 0,
        "COUNTIF" or "COUNTIFS" => argument % 2 == 0,
        "COUNTBLANK" or "OFFSET" or "ROW" or "COLUMN" or "AREAS" or "ISFORMULA" or "FORMULATEXT" or "PHONETIC" or "TRIMRANGE" or "ANCHORARRAY" => argument == 0,
        "SUBTOTAL" => argument > 0,
        "AGGREGATE" => argument > 1,
        "DSUM" or "DAVERAGE" or "DCOUNT" or "DCOUNTA" or "DGET" or "DMAX" or "DMIN" or "DPRODUCT" or "DSTDEV" or "DSTDEVP" or "DVAR" or "DVARP" => argument != 1,
        _ => false,
    };

    /// <summary>False for a formula Excel would not take.</summary>
    private static bool Accepted(Node node)
    {
        if (node is CallNode c)
            for (var i = 0; i < c.Arguments.Length; i++)
                if (!(c is { Name: "AGGREGATE", Arguments: [NumberNode { Value: > 13 }, ..] }) && NeedsReference(c.Name, i) && c.Arguments[i] is NumberNode or TextNode or BoolNode or ErrorNode or ArrayNode or MissingNode or UnaryNode { Operator: '-' or '%' } or BinaryNode { Operator: not (":" or " " or ",") }) return false;
        return FormulaText.Children(node).All(Accepted);
    }

    public static bool Readable(string formula)
    {
        try
        {
            FormulaText.ToFile(formula, FormulaLocale.English);
            return Accepted(Parser.Parse(formula));
        }
        catch (FormulaException) { return false; }
    }

    public static List<TruthCase> Varied()
    {
        var known = Written().Select(c => c.Formula).ToHashSet();
        var made = new List<string>();
        var perFunction = new Dictionary<string, int>();
        foreach (var c in Written().Where(c => c.Compared))
        {
            if (Parser.Parse(c.Formula) is not CallNode { Function: not null } call || call.Name is "LAMBDA" or "LET" or "INDIRECT" or "CELL" or "RAND" or "RANDARRAY" or "RANDBETWEEN" or "SHEET" or "SHEETS") continue;
            // Four examples of a function are enough to see how it treats its arguments.
            if ((perFunction[call.Name] = perFunction.GetValueOrDefault(call.Name) + 1) > 4) continue;
            for (var i = 0; i < call.Arguments.Length; i++)
                foreach (var value in Awkward)
                {
                    // One gigantic array makes Excel give up calculating the whole workbook.
                    var parts = call.Arguments.Select((a, k) => k == i ? value == "1E+10" && call.Name is "SEQUENCE" or "MUNIT" ? "4" : value : FormulaText.Print(a)).ToArray();
                    if (parts.Length == 1 && value.Length == 0) continue;
                    var text = call.Name + "(" + string.Join(",", parts) + ")";
                    if (known.Add(text) && Readable(text)) made.Add(text);
                }
        }
        return Place(["[Varied]", .. made]);
    }

    /// <summary>The cases placed anew in every part, each of which is a workbook.</summary>
    public static IEnumerable<TruthCase> Again(List<TruthCase> all) => all.Select((c, i) => c with { At = At(i % PartSize) });

    private static CellRef At(int i) => new(FirstRow + i % Lines * BlockRows, FirstColumn + i / Lines * (BlockColumns + 1));

    private static List<TruthCase> Place(IEnumerable<string> lines)
    {
        var cases = new List<TruthCase>();
        var group = "";
        foreach (var line in lines)
        {
            if (line.Length == 0) continue;
            if (line[0] == '[') { group = line.Trim('[', ']'); continue; }
            cases.Add(new TruthCase(group, line.TrimStart('~'), At(cases.Count), line[0] != '~'));
        }
        return cases;
    }

    /// <summary>
    /// Formulas known to give something else than Excel ("known-differences.txt": formula, our result, Excel's). Mostly nonsense calls that
    /// end in another error; English codes of TEXT and R1C1 references, which a Polish Excel refuses, are read on purpose.
    /// </summary>
    public static HashSet<string> Known() => [.. File.ReadLines(Path.Combine(Folder(), "known-differences.txt")).Select(l => l.Split('\t')[0])];

    /// <summary>The results recorded from Excel, by set ("written", "varied", "single" = without dynamic arrays).</summary>
    public static List<TruthResult> Recorded(string set, string? folder = null)
    {
        var path = Path.Combine(folder ?? Folder(), $"excel-{set}.txt");
        if (!File.Exists(path)) return [];
        return [.. File.ReadLines(path).Where(l => l.Length > 0).Select(l => l.Split('\t')).Select(f => new TruthResult(set, CellRef.Parse(f[0])!.Value, f[1], f[2], f.Length > 3 ? f[3] : ""))];
    }
}
