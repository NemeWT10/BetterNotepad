using System.Collections.Frozen;

namespace BetterNotepad.Sheet.Formulas;

internal delegate Operand FunctionBody(Evaluator ev, Operand[] args);

internal delegate Operand LazyBody(Evaluator ev, Node[] args);

/// <summary>A built-in function. <see cref="Spec"/> says per argument (the last letter repeats): S one value (arrays lift), C the same but of a range the first cell, B the same where a boolean is expected, W where a boolean will do, R as written, A evaluated as an array.</summary>
internal sealed class FunctionDef
{
    public required string Name { get; init; }
    public int Min { get; init; }
    public int Max { get; init; }
    public string Spec { get; set; } = "S";
    public FunctionBody? Body { get; init; }
    public LazyBody? Lazy { get; init; }
    public bool AcceptsErrors { get; init; }
    public bool Volatile { get; init; }
    /// <summary>MAP, GROUPBY and the like: an argument may be the name of a function.</summary>
    public bool TakesFunction => Name is "MAP" or "REDUCE" or "SCAN" or "BYROW" or "BYCOL" or "MAKEARRAY" or "GROUPBY" or "PIVOTBY";
    /// <summary>
    /// The functions that once came as an add-in (EDATE, DELTA, BIN2DEC…) are pickier: no booleans, no ranges where one value is
    /// wanted, and an argument left empty is #N/A.
    /// </summary>
    public bool IsAddIn { get; set; }
    /// <summary>Known by name, but asks something outside of the workbook.</summary>
    public Outside Outside { get; init; }
    /// <summary>Functions of the last years take an argument left empty as not given; older ones read it as 0.</summary>
    public bool SkipsMissing { get; set; }
    /// <summary>Works on one after another of the references OFFSET and INDIRECT give for arrays.</summary>
    public bool TakesGrids => Name is "SUBTOTAL" or "AGGREGATE" or "SUMIF" or "SUMIFS" or "COUNTIF" or "COUNTIFS" or "AVERAGEIF" or "AVERAGEIFS" or "MINIFS" or "MAXIFS" or "N" or "T" or "AREAS" or "ROW" or "COLUMN" or "COUNTBLANK" or "RANK" or "RANK.EQ" or "RANK.AVG" or "CELL";
    public bool GivesReference => Name is "OFFSET" or "INDIRECT";
    /// <summary>An error among the arguments shows when it is their turn. Look-ups would search for it instead.</summary>
    public bool ReadsInOrder => Name is not ("VLOOKUP" or "HLOOKUP" or "LOOKUP" or "MATCH" or "XLOOKUP" or "XMATCH" or "HYPERLINK");
    /// <summary>One value is wanted: arrays lift.</summary>
    public static bool IsSingle(char kind) => kind is 'S' or 'C' or 'B' or 'W';

    public bool IsSingleAt(int argument) => IsSingle(Spec[Math.Min(argument, Spec.Length - 1)]);

    public string PolishName { get; set; } = "";
    /// <summary>"_xlfn." for functions newer than the file format.</summary>
    public string Prefix { get; set; } = "";
}

/// <summary>All built-in functions by their English and Polish names.</summary>
internal static partial class FunctionLibrary
{
    private const int Many = 255;
    private static readonly Dictionary<string, FunctionDef> Building = new(StringComparer.OrdinalIgnoreCase);
    private static readonly FrozenDictionary<string, FunctionDef> ByName;

    static FunctionLibrary()
    {
        RegisterMath();
        RegisterAggregates();
        RegisterDistributions();
        RegisterRegression();
        RegisterText();
        RegisterLogic();
        RegisterLookup();
        RegisterArrays();
        RegisterPivoting();
        RegisterDates();
        RegisterFinance();
        RegisterOddBonds();
        RegisterInformation();
        RegisterEngineering();
        RegisterDatabase();
        RegisterElsewhere();
        RegisterSmoothing();
        Alias("ECMA.CEILING", "CEILING");
        foreach (var name in AddIn.Split(' ')) Building[name].IsAddIn = true;
        foreach (var name in Recent.Split(' ')) Building[name].SkipsMissing = true;
        // Arguments computed as whole arrays also in formulas of old files, which are no array formulas.
        foreach (var (name, spec) in ((string, string)[])[("CORREL", "A"), ("COVAR", "A"), ("COVARIANCE.P", "A"), ("COVARIANCE.S", "A"), ("PEARSON", "A"), ("RSQ", "A"), ("SLOPE", "A"), ("INTERCEPT", "A"), ("STEYX", "A"), ("FORECAST", "SAA"),
            ("FORECAST.LINEAR", "SAA"), ("PROB", "AASS"), ("T.TEST", "AASS"), ("TTEST", "AASS"), ("F.TEST", "A"), ("FTEST", "A"), ("CHISQ.TEST", "A"), ("CHITEST", "A"), ("FREQUENCY", "A"), ("MODE", "A"), ("MODE.SNGL", "A"), ("MODE.MULT", "A"),
            ("IRR", "AS"), ("MIRR", "ASS"), ("XLOOKUP", "SAARSS"), ("XMATCH", "SASS"), ("MAP", "A"), ("REDUCE", "RAR"), ("SCAN", "RAR"), ("BYROW", "AR"), ("BYCOL", "AR"), ("TAKE", "ASS"), ("DROP", "ASS")])
            Building[name].Spec = spec;
        // Whether a distribution is cumulative is a boolean or a number, no text.
        foreach (var (name, at) in ((string, int)[])[("NORM.DIST", 3), ("NORMDIST", 3), ("NORM.S.DIST", 1), ("LOGNORM.DIST", 3), ("EXPON.DIST", 2), ("EXPONDIST", 2), ("POISSON.DIST", 2), ("POISSON", 2), ("WEIBULL.DIST", 3),
            ("WEIBULL", 3), ("GAMMA.DIST", 3), ("GAMMADIST", 3), ("CHISQ.DIST", 2), ("BETA.DIST", 3), ("T.DIST", 2), ("F.DIST", 3), ("BINOM.DIST", 3), ("BINOMDIST", 3), ("NEGBINOM.DIST", 3), ("HYPGEOM.DIST", 4)])
            Building[name].Spec = new string('S', at) + "BS";
        FunctionCatalog.Describe(Building);
        var map = new Dictionary<string, FunctionDef>(Building, StringComparer.OrdinalIgnoreCase);
        foreach (var f in Building.Values)
            if (f.PolishName.Length > 0) map.TryAdd(f.PolishName, f);
        ByName = map.ToFrozenDictionary(StringComparer.OrdinalIgnoreCase);
    }

    private const string AddIn = "ACCRINT ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY BIN2DEC BIN2HEX BIN2OCT COMPLEX CONVERT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD "
        + "CUMIPMT CUMPRINC DEC2BIN DEC2HEX DEC2OCT DELTA DISC DOLLARDE DOLLARFR DURATION EDATE EFFECT EOMONTH ERF ERF.PRECISE ERFC ERFC.PRECISE FACTDOUBLE FVSCHEDULE GCD GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY "
        + "IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSIN IMSQRT IMSUB IMSUM INTRATE ISEVEN ISODD LCM MDURATION MROUND MULTINOMIAL NETWORKDAYS NETWORKDAYS.INTL NOMINAL "
        + "OCT2BIN OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT QUOTIENT RANDBETWEEN RECEIVED SERIESSUM SQRTPI TBILLEQ TBILLPRICE TBILLYIELD WEEKNUM WORKDAY WORKDAY.INTL XIRR XNPV "
        + "YEARFRAC YIELD YIELDDISC YIELDMAT";

    private const string Recent = "XLOOKUP XMATCH SORT SORTBY UNIQUE TAKE DROP EXPAND TEXTSPLIT TEXTBEFORE TEXTAFTER SEQUENCE RANDARRAY WRAPROWS WRAPCOLS TOCOL TOROW FILTER REGEXTEST REGEXREPLACE REGEXEXTRACT "
        + "GROUPBY PIVOTBY TRIMRANGE REDUCE SCAN PROB BINOM.DIST.RANGE TREND GROWTH LINEST LOGEST DCOUNT DCOUNTA ADDRESS PRODUCT PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC CEILING.MATH FLOOR.MATH MAKEARRAY FIXED CEILING.PRECISE ISO.CEILING FLOOR.PRECISE TEXTJOIN BETADIST BETA.INV BETAINV";

    public static IEnumerable<FunctionDef> All => Building.Values;

    public static FunctionDef? Find(string name)
    {
        if (ByName.TryGetValue(name, out var f)) return f;
        var bare = Parser.StripPrefix(name);
        return bare.Length != name.Length && ByName.TryGetValue(bare, out f) ? f : null;
    }

    /// <summary>A function of single values.</summary>
    private static void Scalar(string name, int min, int max, Func<Evaluator, Operand[], Operand> body, bool errors = false) =>
        Add(new FunctionDef { Name = name, Min = min, Max = max, Spec = "S", Body = new FunctionBody(body), AcceptsErrors = errors });

    private static void Fn(string name, int min, int max, string spec, Func<Evaluator, Operand[], Operand> body, bool isVolatile = false) =>
        Add(new FunctionDef { Name = name, Min = min, Max = max, Spec = spec, Body = new FunctionBody(body), Volatile = isVolatile });

    private static void Lazy(string name, int min, int max, Func<Evaluator, Node[], Operand> body, bool isVolatile = false) =>
        Add(new FunctionDef { Name = name, Min = min, Max = max, Lazy = new LazyBody(body), Volatile = isVolatile });

    private static void Math1(string name, Func<double, double> f) => Scalar(name, 1, 1, (ev, a) => f(ev.Number(a[0].Value)));

    private static void Alias(string name, string of)
    {
        var f = Building[of];
        Add(new FunctionDef { Name = name, Min = f.Min, Max = f.Max, Spec = f.Spec, Body = f.Body, Lazy = f.Lazy, AcceptsErrors = f.AcceptsErrors, Volatile = f.Volatile });
    }

    private static void Add(FunctionDef f) => Building.Add(f.Name, f);
}

/// <summary>Argument reading shared by the function groups.</summary>
internal static class Args
{
    public static bool Has(this Operand[] a, int i) => i < a.Length && !a[i].IsMissing;

    public static double Num(this Evaluator ev, Operand[] a, int i, double fallback = 0) => i < a.Length && a.Has(i) ? ev.Number(ev.Single(a[i])) : fallback;

    /// <summary>A whole number argument without its fraction, read to 15 digits: 2.9999999999999996 is 3 and -0.5 is 0.</summary>
    public static int Whole(this Evaluator ev, Operand[] a, int i, int fallback = 0) =>
        i >= a.Length || !a.Has(i) ? fallback : (int)Math.Clamp(Math.Truncate(Values.Round15(ev.Number(ev.Single(a[i])))), int.MinValue + 1.0, int.MaxValue);

    /// <summary>A whole number argument, truncated towards minus infinity like INT.</summary>
    public static int Int(this Evaluator ev, Operand[] a, int i, int fallback = 0)
    {
        if (i >= a.Length || !a.Has(i)) return fallback;
        var d = Math.Floor(ev.Number(ev.Single(a[i])));
        // Far beyond any size there is; the function's own check then says what is wrong.
        return (int)Math.Clamp(d, int.MinValue + 1.0, int.MaxValue);
    }

    public static string Str(this Evaluator ev, Operand[] a, int i, string fallback = "") => i < a.Length && a.Has(i) ? ev.Text(ev.Single(a[i])) : fallback;

    public static bool Flag(this Evaluator ev, Operand[] a, int i, bool fallback = false) => i < a.Length && a.Has(i) ? ev.Boolean(ev.Single(a[i])) : fallback;

    /// <summary>An argument as rows × columns; a single value is a 1 × 1 array.</summary>
    public static CellValue[,] Table(this Evaluator ev, in Operand o) =>
        o.Ref is null && o.Value.IsError ? throw new EvalError(o.Value.Error) : ev.TableOrError(o);

    /// <summary>The same for functions that take an error as one more value (HSTACK, TOCOL).</summary>
    public static CellValue[,] TableOrError(this Evaluator ev, in Operand o)
    {
        if (o.IsMissing) throw new EvalError(CellError.Value);
        if (o.Ref is { } r) return r.Areas.Length == 1 ? ev.Read(r.Areas[0]) : throw new EvalError(CellError.Value);
        if (o.Lambda is not null) throw new EvalError(CellError.Value);
        return o.Value.Kind == ValueKind.Array ? o.Value.Array : new[,] { { o.Value } };
    }

    /// <summary>
    /// Cells for functions that read whole arrays (CORREL, SUMPRODUCT, VSTACK). An argument left empty or a single blank cell is no array: #VALUE!.
    /// </summary>
    public static CellValue[,] Cells(this Evaluator ev, in Operand o)
    {
        var t = ev.Table(o);
        if (t.Length == 1 && (t[0, 0].IsEmpty || t[0, 0].IsError)) throw new EvalError(t[0, 0].IsError ? t[0, 0].Error : CellError.Value);
        return t;
    }

    /// <summary>An argument as rows × columns that may be a blank cell, but not left empty.</summary>
    public static CellValue[,] Given(this Evaluator ev, in Operand o) => o.Ref is null && o.Lambda is null && o.Value.IsEmpty ? throw new EvalError(CellError.Value) : ev.Table(o);

    /// <summary>Errors given directly come before those inside of ranges.</summary>
    public static void FirstError(this Evaluator _, Operand[] a)
    {
        foreach (var o in a)
            if (o.Ref is null && o.Value.IsError) throw new EvalError(o.Value.Error);
    }

    /// <summary>
    /// One cell, row or column of what MAP, BYROW and the like go through. Of a range it is a reference, so that the function can count,
    /// look at hidden rows and pass over texts in it; of an array it is values.
    /// </summary>
    public static Operand Part(in Operand whole, CellValue[,] values, int row, int column, int rows, int columns, bool single = false)
    {
        if (whole.Ref is { Areas: [var area] })
            return new Operand(new RefValue(area with { Range = new CellRange(area.Range.Top + row, area.Range.Left + column, area.Range.Top + row + rows - 1, area.Range.Left + column + columns - 1) }));
        if (single) return values[row, column];
        var part = new CellValue[rows, columns];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++) part[r, c] = values[row + r, column + c];
        return part;
    }

    /// <summary>The LAMBDA of MAP and the like, which must take that many arguments.</summary>
    public static Lambda Function(this Evaluator ev, in Operand o, int arguments)
    {
        var f = ev.Function(o);
        Require(f.BuiltIn is not null || arguments >= f.Required && arguments <= f.Parameters.Length, CellError.Value);
        return f;
    }

    public static Lambda Function(this Evaluator ev, in Operand o) =>
        o.Lambda ?? throw new EvalError(o.Ref is null && o.Value.IsError ? o.Value.Error : CellError.Value);

    public static void Require(bool condition, CellError error = CellError.Num)
    {
        if (!condition) throw new EvalError(error);
    }
}
