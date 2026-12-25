using System.Collections.Frozen;

namespace BetterNotepad.Sheet.Formulas;

public enum FunctionCategory : byte { Math, Statistical, Text, Logical, Lookup, DateTime, Financial, Information, Engineering, Database }

/// <summary>What the function list and the argument hints say about one function, in English and Polish.</summary>
public sealed record FunctionInfo(string Name, string PolishName, FunctionCategory Category, IReadOnlyList<string> Parameters, IReadOnlyList<string> PolishParameters,
    string Description, string PolishDescription, int MinArguments, int MaxArguments)
{
    public string NameIn(bool polish) => polish ? PolishName : Name;

    /// <summary>Parameter names; optional ones stand in brackets, "…" marks that the last repeat.</summary>
    public IReadOnlyList<string> ParametersIn(bool polish) => polish ? PolishParameters : Parameters;

    public string DescriptionIn(bool polish) => polish ? PolishDescription : Description;
}

/// <summary>The built-in functions as the editor shows them.</summary>
public static class FunctionCatalog
{
    private static FrozenDictionary<string, FunctionInfo>? _byName;
    private static List<FunctionInfo>? _all;

    /// <summary>What can be computed here; <see cref="Find"/> knows some more.</summary>
    public static IReadOnlyList<FunctionInfo> All
    {
        get
        {
            Load();
            return _all!;
        }
    }

    /// <summary>By English or Polish name (any case, "_xlfn." allowed); null when it is not built in.</summary>
    public static FunctionInfo? Find(string name)
    {
        Load();
        return FunctionLibrary.Find(name) is { } f ? _byName!.GetValueOrDefault(f.Name) : null;
    }

    private static void Load()
    {
        if (_byName is not null) return;
        var all = new List<FunctionInfo>(512);
        foreach (var (category, fields) in Lines())
        {
            var f = FunctionLibrary.Find(fields[0]);
            if (f is null) continue;
            all.Add(new FunctionInfo(f.Name, fields[1], category, Split(fields[2]), Split(fields[3]), fields[4], fields[5], f.Min, f.Max));
        }
        _all = [.. all.Where(f => FunctionLibrary.Find(f.Name)!.Outside == Outside.No)];
        _byName = all.ToFrozenDictionary(x => x.Name, StringComparer.OrdinalIgnoreCase);

        static string[] Split(string s) => s.Length == 0 ? [] : s.Split(',');
    }

    private static IEnumerable<(FunctionCategory Category, string[] Fields)> Lines()
    {
        using var stream = typeof(FunctionCatalog).Assembly.GetManifestResourceStream("BetterNotepad.Sheet.functions.txt")!;
        using var reader = new StreamReader(stream);
        var category = FunctionCategory.Math;
        while (reader.ReadLine() is { } line)
        {
            if (line.Length == 0) continue;
            if (line[0] == '#') category = Enum.Parse<FunctionCategory>(line[1..]);
            else yield return (category, line.Split('|'));
        }
    }

    /// <summary>Gives each function its Polish name and file prefix (called while the library is built).</summary>
    internal static void Describe(Dictionary<string, FunctionDef> functions)
    {
        foreach (var (_, fields) in Lines())
            if (functions.TryGetValue(fields[0], out var f)) f.PolishName = fields[1];
        foreach (var name in Newer.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            if (functions.TryGetValue(name, out var f)) f.Prefix = "_xlfn.";
        foreach (var name in (string[])["FILTER", "SORT"]) functions[name].Prefix = "_xlfn._xlws.";
    }

    /// <summary>Functions newer than the file format, written with a prefix (checked against files written by Excel).</summary>
    private const string Newer =
        "ACOT ACOTH AGGREGATE ARABIC BASE CEILING.MATH CEILING.PRECISE COMBINA COT COTH CSC CSCH DECIMAL FLOOR.MATH FLOOR.PRECISE MUNIT SEC SECH "
        + "RANDARRAY SEQUENCE MINIFS MAXIFS MODE.SNGL MODE.MULT VAR.S VAR.P STDEV.S STDEV.P SKEW.P PERCENTILE.INC PERCENTILE.EXC "
        + "QUARTILE.INC QUARTILE.EXC RANK.EQ RANK.AVG PERCENTRANK.INC PERCENTRANK.EXC COVARIANCE.P COVARIANCE.S FORECAST.LINEAR NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV "
        + "PHI GAUSS LOGNORM.DIST LOGNORM.INV CONFIDENCE.NORM CONFIDENCE.T EXPON.DIST POISSON.DIST WEIBULL.DIST GAMMA GAMMALN.PRECISE GAMMA.DIST GAMMA.INV CHISQ.DIST "
        + "CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST BETA.DIST BETA.INV T.DIST T.DIST.RT T.DIST.2T T.INV T.INV.2T T.TEST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST Z.TEST "
        + "BINOM.DIST BINOM.DIST.RANGE BINOM.INV NEGBINOM.DIST HYPGEOM.DIST PERMUTATIONA UNICHAR UNICODE CONCAT TEXTJOIN TEXTSPLIT TEXTBEFORE TEXTAFTER NUMBERVALUE "
        + "VALUETOTEXT ARRAYTOTEXT ENCODEURL REGEXTEST REGEXREPLACE REGEXEXTRACT IFNA IFS SWITCH LET LAMBDA ISOMITTED MAP REDUCE SCAN BYROW BYCOL MAKEARRAY XOR XLOOKUP "
        + "XMATCH GROUPBY PIVOTBY PERCENTOF FORMULATEXT UNIQUE SORTBY TAKE DROP CHOOSEROWS CHOOSECOLS VSTACK HSTACK TOCOL TOROW WRAPROWS WRAPCOLS EXPAND TRIMRANGE SINGLE ANCHORARRAY "
        + "ISOWEEKNUM DAYS PDURATION RRI ISFORMULA SHEET SHEETS BITAND BITOR BITXOR BITLSHIFT BITRSHIFT ERF.PRECISE ERFC.PRECISE "
        + "IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN "
        + "FORECAST.ETS FORECAST.ETS.SEASONALITY FORECAST.ETS.CONFINT FORECAST.ETS.STAT FILTERXML WEBSERVICE STOCKHISTORY IMAGE TRANSLATE DETECTLANGUAGE IMPORTTEXT IMPORTCSV FIELDVALUE COPILOT PY";
}
