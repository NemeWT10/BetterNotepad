using System.Globalization;
using System.Text;
using BetterNotepad.Sheet.Formats;

namespace BetterNotepad.Sheet;

/// <summary>What a format is about, for tool bars and for typing into a cell.</summary>
public enum FormatCategory : byte { General, Number, Currency, Accounting, Date, Time, Percent, Fraction, Scientific, Text }

/// <summary>
/// A parsed Excel number format: up to four sections (positive; negative; zero; text) or sections with conditions, each a row of
/// tokens. Gives the text a cell shows exactly as Excel would. Immutable; get one from <see cref="NumberFormats.Get"/>.
/// </summary>
public sealed class NumberFormat
{
    private readonly Section[] _sections;

    public string Code { get; }

    internal NumberFormat(string code)
    {
        Code = code;
        _sections = FormatParser.Parse(code);
    }

    public bool IsGeneral => _sections.Length == 1 && _sections[0].Kind == SectionKind.General && _sections[0].Tokens.Count == 1;

    /// <summary>Numbers take as many digits as there is room for.</summary>
    public bool HasGeneral => Array.Exists(_sections, s => s.Kind == SectionKind.General || (s.Kind == SectionKind.Text && s.Tokens.Exists(t => t.Kind == FormatTokenKind.TextValue)));

    /// <summary>Shows a day or a time.</summary>
    public bool IsDate => _sections[0].Kind == SectionKind.Date;

    /// <summary>"@": what is typed stays text.</summary>
    public bool IsText => _sections.Length == 1 && _sections[0].Kind == SectionKind.Text;

    public bool IsPercent => _sections[0].Percents > 0;

    /// <summary>Decimal places of the first section (for "more / fewer decimals").</summary>
    public int Decimals => _sections[0].DecimalPlaces;

    public FormatCategory Category
    {
        get
        {
            var s = _sections[0];
            return s.Kind switch
            {
                SectionKind.Text => FormatCategory.Text,
                SectionKind.Date => s.SystemDate == 1 || s.Tokens.Exists(t => t.Kind is FormatTokenKind.Year or FormatTokenKind.Month or FormatTokenKind.Day or FormatTokenKind.Weekday) ? FormatCategory.Date : FormatCategory.Time,
                SectionKind.Fraction => FormatCategory.Fraction,
                SectionKind.General => IsGeneral ? FormatCategory.General : FormatCategory.Number,
                _ => s.Percents > 0 ? FormatCategory.Percent : s.HasExponent ? FormatCategory.Scientific
                    : s.HasCurrency ? s.Tokens.Exists(t => t.Kind == FormatTokenKind.Fill) ? FormatCategory.Accounting : FormatCategory.Currency
                    : FormatCategory.Number,
            };
        }
    }

    /// <summary>The text of a value. <paramref name="generalWidth"/>: characters a General number may take (11 in a wide enough cell).</summary>
    public FormattedText Format(in CellValue value, SheetCulture culture, bool date1904 = false, int generalWidth = GeneralFormat.MaxChars) => value.Kind switch
    {
        ValueKind.Number => Format(value.Number, culture, date1904, generalWidth),
        ValueKind.Text => FormatText(value.Text, culture),
        ValueKind.Bool => new FormattedText(value.Bool ? culture.True : culture.False),
        ValueKind.Error => new FormattedText(CellValue.ErrorText(value.Error, culture.PolishTerms)),
        ValueKind.Array => Format(value.Array[0, 0], culture, date1904, generalWidth),
        _ => new FormattedText(""),
    };

    public FormattedText Format(double value, SheetCulture culture, bool date1904 = false, int generalWidth = GeneralFormat.MaxChars)
    {
        var (section, signless) = Choose(value);
        if (section is null) return new FormattedText("") { Overflow = true };
        var o = new FormatWriter(culture);
        var minus = value < 0 && !signless;
        switch (section.Kind)
        {
            case SectionKind.Text when !section.Tokens.Exists(t => t.Kind == FormatTokenKind.TextValue):
                section.Literals(o);
                break;
            case SectionKind.Text or SectionKind.General:
                if (!section.General(value, signless, o, generalWidth)) return new FormattedText("") { Overflow = true, Color = section.Color };
                break;
            case SectionKind.Date:
                // Counted from 1904 there are times and days below zero.
                if (date1904 && value < 0) o.Add('-');
                if (!section.Date(date1904 ? Math.Abs(value) : value, date1904, o)) return new FormattedText("") { Overflow = true, Color = section.Color };
                break;
            case SectionKind.Fraction:
                section.Fraction(Math.Abs(value), minus, o);
                break;
            default:
                // What is shown as nothing but zeros has no minus sign.
                section.Number(Math.Abs(value), minus && section.ShowsDigits(Math.Abs(value)), o);
                break;
        }
        return o.Finish(section.Color);
    }

    /// <summary>The number the format shows, for workbooks that calculate with what is displayed. Dates and General show all there is.</summary>
    public double RoundAsShown(double value)
    {
        var (section, _) = Choose(value);
        if (section is not { Kind: SectionKind.Number } || value == 0) return value;
        var digits = section.DecimalPlaces + 2 * section.Percents - 3 * section.Thousands;
        if (section.HasExponent) digits = section.DecimalPlaces - (int)Math.Floor(Math.Log10(Math.Abs(value)));
        return Formulas.FunctionLibrary.RoundTo(value, digits);
    }

    private FormattedText FormatText(string text, SheetCulture culture)
    {
        Section? s = null;
        if (_sections.Length >= 4) s = _sections[3];
        else
            foreach (var x in _sections)
                if (x.Kind == SectionKind.Text && x.Tokens.Exists(t => t.Kind == FormatTokenKind.TextValue)) s = x;
        if (s is null) return new FormattedText(text);
        var o = new FormatWriter(culture);
        s.Text(text, o);
        return o.Finish(s.Color);
    }

    /// <summary>The section for a number, and whether that section stands for negative numbers itself (no minus sign added).</summary>
    private (Section? Section, bool Signless) Choose(double v)
    {
        var n = Math.Min(_sections.Length, 3);
        // "0;@": the last section is only for text
        while (n > 1 && _sections[n - 1] is { Kind: SectionKind.Text, Condition: null } last && last.Tokens.Exists(t => t.Kind == FormatTokenKind.TextValue)) n--;
        var a = _sections[0];
        if (n == 1) return a.Condition is { } only && !only.Holds(v) ? (null, false) : (a, a.Condition is { OnlyNegative: true });
        var b = _sections[1];
        if (a.Condition is null && b.Condition is null)
        {
            if (n == 2) return v < 0 ? (b, true) : (a, false);
            return v > 0 ? (a, false) : v < 0 ? (b, true) : (_sections[2], false);
        }
        if (a.Condition is { } ca)
        {
            if (ca.Holds(v)) return (a, ca.OnlyNegative);
        }
        else if (v > 0) return (a, false);
        if (n == 2)
        {
            if (b.Condition is { } cb2 && !cb2.Holds(v)) return (null, false);
            // "[>0]…;…" and "[>=0]…;…": the second one is for negative numbers
            return (b, b.Condition is { } c2 ? c2.OnlyNegative : a.Condition is { Limit: 0, Op: ConditionOp.Greater or ConditionOp.GreaterOrEqual });
        }
        if (b.Condition is { } cb)
        {
            if (cb.Holds(v)) return (b, cb.OnlyNegative);
        }
        else if (v < 0) return (b, a.Condition is null or { Limit: 0 });
        return (_sections[2], false);
    }
}

/// <summary>Collects the text of a cell with its gaps and the place to fill.</summary>
internal sealed class FormatWriter(SheetCulture culture)
{
    private readonly StringBuilder _sb = new(24);
    private List<FormatGap>? _gaps;
    private int _fillAt = -1;
    private char _fill;

    public SheetCulture Culture { get; } = culture;

    public void Add(string s) => _sb.Append(s);

    public void Add(char c) => _sb.Append(c);

    public void Gap(char width)
    {
        (_gaps ??= []).Add(new FormatGap(_sb.Length, width));
        _sb.Append(' ');
    }

    public void Fill(char c)
    {
        _fillAt = _sb.Length;
        _fill = c;
    }

    public FormattedText Finish(FormatColor color) => new(_sb.ToString()) { Color = color, FillAt = _fillAt, FillChar = _fill, Gaps = _gaps?.ToArray() };
}

internal enum ConditionOp : byte { Equal, NotEqual, Less, LessOrEqual, Greater, GreaterOrEqual }

/// <summary>"[&gt;=1000]" in front of a section.</summary>
internal sealed record FormatCondition(ConditionOp Op, double Limit)
{
    public bool Holds(double v) => Op switch
    {
        ConditionOp.Equal => v == Limit, ConditionOp.NotEqual => v != Limit, ConditionOp.Less => v < Limit, ConditionOp.LessOrEqual => v <= Limit, ConditionOp.Greater => v > Limit, _ => v >= Limit,
    };

    /// <summary>"[&lt;0]": its section is for negative numbers and shows no minus sign by itself.</summary>
    public bool OnlyNegative => Op == ConditionOp.Less && Limit == 0;
}

internal enum SectionKind : byte { Number, General, Date, Fraction, Text }

internal enum FormatTokenKind : byte
{
    Literal, Gap, Fill, TextValue, General,
    /// <summary>0 # ? (in <see cref="FormatToken.Char"/>).</summary>
    Digit, Point, Percent, Exponent, Slash,
    Year, Month, Day, Hour, Minute, Second, Fraction, AmPm, ElapsedHours, ElapsedMinutes, ElapsedSeconds, DateSeparator, TimeSeparator, BuddhistYear, Weekday,
}

/// <summary>One element of a format section.</summary>
internal readonly record struct FormatToken(FormatTokenKind Kind, string Text = "", char Char = '\0', int Count = 0);

/// <summary>One section of a format and how it writes values.</summary>
internal sealed class Section
{
    public SectionKind Kind;
    public FormatCondition? Condition;
    public FormatColor Color;
    public readonly List<FormatToken> Tokens = [];
    public int Percents;
    /// <summary>Commas behind the last digit: each divides by a thousand.</summary>
    public int Thousands;
    public bool Grouping;
    public bool HasExponent, HasCurrency;
    /// <summary>1 = the system's long date, 2 = its long time ([$-F800], [$-F400]).</summary>
    public int SystemDate;
    public int Lcid;

    public int DecimalPlaces
    {
        get
        {
            var point = Tokens.FindIndex(t => t.Kind == FormatTokenKind.Point);
            if (point < 0) return 0;
            var n = 0;
            for (var i = point + 1; i < Tokens.Count && Tokens[i].Kind != FormatTokenKind.Exponent; i++)
                if (Tokens[i].Kind == FormatTokenKind.Digit) n++;
            return n;
        }
    }

    // ───────────── text and General ─────────────

    public void Literals(FormatWriter o)
    {
        foreach (var t in Tokens) Plain(t, o);
    }

    public void Text(string text, FormatWriter o)
    {
        foreach (var t in Tokens)
        {
            if (t.Kind is FormatTokenKind.TextValue or FormatTokenKind.General) o.Add(text);
            else Plain(t, o);
        }
    }

    public bool General(double value, bool signless, FormatWriter o, int width)
    {
        var s = GeneralFormat.Format(signless ? Math.Abs(value) : value, width, o.Culture.DecimalSeparator);
        if (s is null) return false;
        if (Tokens.Count > 1 && s[0] == '-')
        {
            o.Add('-'); // in front of the literals too
            s = s[1..];
        }
        Text(s, o);
        return true;
    }

    private static void Plain(in FormatToken t, FormatWriter o)
    {
        switch (t.Kind)
        {
            case FormatTokenKind.Gap: o.Gap(t.Char); break;
            case FormatTokenKind.Fill: o.Fill(t.Char); break;
            case FormatTokenKind.Literal or FormatTokenKind.Percent: o.Add(t.Text); break;
            case FormatTokenKind.Slash: o.Add('/'); break;
            case FormatTokenKind.Point: o.Add(o.Culture.DecimalSeparator); break;
        }
    }

    // ───────────── numbers ─────────────

    /// <summary>False when all digits shown are zeros.</summary>
    public bool ShowsDigits(double abs)
    {
        if (HasExponent || !Tokens.Exists(t => t.Kind == FormatTokenKind.Digit)) return true;
        Span<byte> room = stackalloc byte[DecimalDigits.Size];
        var d = new DecimalDigits(abs, room);
        d.Shift(2 * Percents - 3 * Thousands);
        d.Round(DecimalPlaces);
        return !d.IsZero;
    }

    public void Number(double abs, bool minus, FormatWriter o)
    {
        Span<byte> room = stackalloc byte[DecimalDigits.Size], room2 = stackalloc byte[DecimalDigits.Size];
        var d = new DecimalDigits(abs, room);
        d.Shift(2 * Percents - 3 * Thousands);
        if (minus) o.Add('-');
        int point = -1, exponent = -1, digitsBefore = 0, digitsAfter = 0;
        for (var i = 0; i < Tokens.Count; i++)
            switch (Tokens[i].Kind)
            {
                case FormatTokenKind.Point when point < 0 && exponent < 0: point = i; break;
                case FormatTokenKind.Exponent when exponent < 0: exponent = i; break;
                case FormatTokenKind.Digit when exponent >= 0: break;
                case FormatTokenKind.Digit when point >= 0: digitsAfter++; break;
                case FormatTokenKind.Digit: digitsBefore++; break;
            }
        var e = 0;
        if (exponent >= 0 && !d.IsZero)
        {
            // as many digits before the point as there are places; with several the exponent goes in steps of that many
            var step = Math.Max(1, digitsBefore);
            e = Step(d.Exp - 1);
            d.Round(digitsAfter - e);
            if (!d.IsZero) e = Step(d.Exp - 1); // 9.99 may have become 10
            d.Shift(-e);

            int Step(int x) => step == 1 ? x : (int)Math.Floor((double)x / step) * step;
        }
        else d.Round(digitsAfter);

        var intEnd = point >= 0 ? point : exponent >= 0 ? exponent : Tokens.Count;
        Integer(d, 0, intEnd, digitsBefore, Grouping && exponent < 0, o, allPlaces: exponent >= 0 && d.IsZero);
        var place = 0;
        for (var i = intEnd; i < (exponent >= 0 ? exponent : Tokens.Count); i++)
        {
            var t = Tokens[i];
            if (i == point) o.Add(o.Culture.DecimalSeparator);
            else if (t.Kind == FormatTokenKind.Digit)
            {
                place++;
                if (place <= d.Decimals || t.Char == '0') o.Add((char)('0' + d.At(-place)));
                else if (t.Char == '?') o.Gap('0');
            }
            else Plain(t, o);
        }
        if (exponent < 0) return;
        o.Add('E');
        if (e < 0) o.Add('-');
        else if (Tokens[exponent].Char == '+') o.Add('+');
        var places = 0;
        for (var i = exponent + 1; i < Tokens.Count; i++)
            if (Tokens[i].Kind == FormatTokenKind.Digit) places++;
        Integer(new DecimalDigits(Math.Abs(e), room2), exponent + 1, Tokens.Count, places, false, o);
    }

    /// <summary>The digits before the point over their places from right to left; the first place takes all that are left.</summary>
    private void Integer(in DecimalDigits d, int from, int to, int places, bool grouping, FormatWriter o, bool allPlaces = false)
    {
        var digits = Math.Max(0, d.Exp);
        var left = places;
        var group = o.Culture.GroupSeparator;
        for (var i = from; i < to; i++)
        {
            var t = Tokens[i];
            if (t.Kind != FormatTokenKind.Digit)
            {
                Plain(t, o);
                continue;
            }
            left--;
            if (left == places - 1)
                for (var p = digits - 1; p > left; p--)
                {
                    o.Add((char)('0' + d.At(p)));
                    if (grouping && p % 3 == 0) o.Add(group);
                }
            if (left < digits || t.Char == '0' || allPlaces)
            {
                o.Add((char)('0' + d.At(left)));
                if (grouping && left % 3 == 0 && left > 0) o.Add(group);
            }
            else if (t.Char == '?')
            {
                o.Gap('0');
                if (grouping && left % 3 == 0 && left > 0) o.Gap(group[0]);
            }
        }
    }

    // ───────────── fractions ─────────────

    public void Fraction(double abs, bool minus, FormatWriter o)
    {
        if (Percents > 0) abs *= Math.Pow(100, Percents);
        var slash = Tokens.FindIndex(t => t.Kind == FormatTokenKind.Slash);
        // the numerator: digit places right before the slash; places further left belong to the whole number
        var num = slash;
        while (num > 0 && Tokens[num - 1].Kind == FormatTokenKind.Digit) num--;
        int den = slash + 1, denEnd = den;
        while (denEnd < Tokens.Count && (Tokens[denEnd].Kind == FormatTokenKind.Digit || (Tokens[denEnd].Kind == FormatTokenKind.Literal && Tokens[denEnd].Text.Length > 0 && Tokens[denEnd].Text.All(char.IsAsciiDigit)))) denEnd++;
        var firstDigit = Tokens.FindIndex(t => t.Kind == FormatTokenKind.Digit);
        var mixed = firstDigit < num;
        // "?/16", "?/10": the zeros of a fixed denominator are read as digit places
        var fixedText = Tokens[den].Kind == FormatTokenKind.Literal ? string.Concat(Tokens.Skip(den).Take(denEnd - den).Select(t => t.Kind == FormatTokenKind.Literal ? t.Text : "0")) : "";
        var fixedDen = int.TryParse(fixedText, NumberStyles.None, CultureInfo.InvariantCulture, out var f) && f > 0 ? f : 0;
        var whole = mixed ? Math.Floor(abs) : 0;
        long n, q;
        if (fixedDen > 0)
        {
            q = fixedDen;
            n = (long)Math.Round((abs - whole) * q, MidpointRounding.AwayFromZero);
        }
        else (n, q) = Closest(abs - whole, (long)Math.Pow(10, Math.Min(6, denEnd - den)) - 1);
        if (mixed && n == q)
        {
            whole++;
            n = 0;
        }
        if (minus && (mixed || n > 0)) o.Add('-');
        Span<byte> room = stackalloc byte[DecimalDigits.Size], room2 = stackalloc byte[DecimalDigits.Size];
        var places = 0;
        for (var i = 0; i < num; i++)
            if (Tokens[i].Kind == FormatTokenKind.Digit) places++;
        if (mixed && whole == 0 && n == 0)
        {
            // zero must show something: the last place of the whole number
            for (var i = 0; i < num; i++)
            {
                if (Tokens[i].Kind != FormatTokenKind.Digit) Plain(Tokens[i], o);
                else if (--places == 0 || Tokens[i].Char == '0') o.Add('0');
                else if (Tokens[i].Char == '?') o.Gap('0');
            }
        }
        else Integer(new DecimalDigits(whole, room), 0, num, places, Grouping, o);
        if (mixed && n == 0) // "5    ": the fraction leaves its room empty
            for (var i = slash - num + 1 + (fixedDen > 0 ? fixedText.Length : denEnd - den); i > 0; i--) o.Gap('0');
        else
        {
            if (n == 0) // "0/1"
            {
                for (var i = slash - num; i > 1; i--) o.Gap('0');
                o.Add('0');
            }
            else Integer(new DecimalDigits(n, room2), num, slash, slash - num, false, o);
            o.Add('/');
            if (fixedDen > 0) o.Add(fixedText);
            else
            {
                // the denominator stands left in its room
                var s = q.ToString(CultureInfo.InvariantCulture);
                o.Add(s);
                for (var i = s.Length; i < denEnd - den; i++)
                    if (Tokens[den + i].Char != '#') o.Gap('0');
            }
        }
        for (var i = denEnd; i < Tokens.Count; i++) Plain(Tokens[i], o);
    }

    /// <summary>The closest fraction with a denominator up to <paramref name="max"/>; of equally close ones the simplest.</summary>
    internal static (long N, long D) Closest(double x, long max)
    {
        if (max < 1) max = 1;
        // convergents of the continued fraction, the last step cut to what fits
        long p0 = 0, q0 = 1, p1 = 1, q1 = 0;
        var r = x;
        while (true)
        {
            var a = (long)Math.Floor(r + 1e-12);
            long p2 = a * p1 + p0, q2 = a * q1 + q0;
            if (q2 > max)
            {
                var k = (max - q0) / q1;
                long ps = k * p1 + p0, qs = k * q1 + q0;
                return qs > 0 && Math.Abs(x - (double)ps / qs) < Math.Abs(x - (double)p1 / q1) - 1e-15 ? (ps, qs) : (p1, q1);
            }
            (p0, q0, p1, q1) = (p1, q1, p2, q2);
            var rest = r - a;
            if (rest < 1e-9 || Math.Abs(x - (double)p1 / q1) < 1e-14) return (p1, q1);
            r = 1 / rest;
        }
    }

    // ───────────── dates ─────────────

    /// <summary>The 1st of January 10000: the first day that cannot be shown.</summary>
    private const double MaxDate = 2958466;

    public bool Date(double v, bool date1904, FormatWriter o, bool system = false)
    {
        if (v < 0) return false;
        if (date1904) v += 1462;
        if (v >= MaxDate) return false;
        if (SystemDate != 0) return FormatParser.Parse(SystemDate == 1 ? o.Culture.LongDate : o.Culture.LongTime)[0].Date(v, false, o, true);
        var digits = 0;
        bool hasDay = false, half = false;
        foreach (var t in Tokens)
            switch (t.Kind)
            {
                case FormatTokenKind.Fraction: digits = Math.Max(digits, t.Count); break;
                case FormatTokenKind.Day: hasDay = true; break;
                case FormatTokenKind.AmPm: half = true; break;
            }
        // time in the smallest unit shown, so 59.9996 s carries into the minutes
        var scale = (long)Math.Pow(10, digits);
        var day = (long)Math.Floor(v);
        var ticks = (long)Math.Round((v - day) * 86400 * scale, MidpointRounding.AwayFromZero);
        if (ticks >= 86400 * scale)
        {
            day++;
            ticks -= 86400 * scale;
        }
        long seconds = ticks / scale, part = ticks % scale, total = (day - (date1904 ? 1462 : 0)) * 86400 + seconds; // hours count from the number itself
        var (year, month, dayOfMonth) = Split(day);
        var weekday = (int)((day + 6) % 7);
        var names = DateNames.Of(Lcid) ?? o.Culture.Names;
        var hour = (int)(seconds / 3600);
        foreach (var t in Tokens)
            switch (t.Kind)
            {
                case FormatTokenKind.Year: Pad(t.Count <= 2 ? year % 100 : year, t.Count <= 2 ? 2 : 4, o); break;
                case FormatTokenKind.BuddhistYear: Pad(t.Count <= 2 ? (year + 543) % 100 : year + 543, t.Count <= 2 ? 2 : 4, o); break;
                case FormatTokenKind.Month:
                    if (t.Count <= 2) Pad(month, t.Count, o);
                    else if (t.Count == 3) o.Add(names.ShortMonths[month - 1]);
                    else if (t.Count == 5) o.Add(names.Months[month - 1][..1]);
                    else o.Add((system && hasDay ? names.MonthsGenitive : names.Months)[month - 1]); // Excel itself never bends them, Windows does
                    break;
                case FormatTokenKind.Day: Pad(dayOfMonth, t.Count, o); break;
                case FormatTokenKind.Weekday: o.Add(t.Count == 3 ? names.ShortDays[weekday] : names.Days[weekday]); break;
                case FormatTokenKind.Hour: Pad(half ? (hour + 11) % 12 + 1 : hour, t.Count, o); break;
                case FormatTokenKind.Minute: Pad(seconds / 60 % 60, t.Count, o); break;
                case FormatTokenKind.Second: Pad(seconds % 60, t.Count, o); break;
                case FormatTokenKind.Fraction:
                    o.Add(o.Culture.DecimalSeparator);
                    Pad(part / (long)Math.Pow(10, digits - t.Count), t.Count, o);
                    break;
                case FormatTokenKind.ElapsedHours: Pad(total / 3600, t.Count, o); break;
                case FormatTokenKind.ElapsedMinutes: Pad(total / 60, t.Count, o); break;
                case FormatTokenKind.ElapsedSeconds: Pad(total, t.Count, o); break;
                case FormatTokenKind.AmPm: o.Add(t.Text.Length > 2 ? hour < 12 ? "AM" : "PM" : hour < 12 ? t.Text[..1] : t.Text[1..]); break;
                case FormatTokenKind.DateSeparator: o.Add(DateNames.Of(Lcid) is null ? o.Culture.DateSeparator : t.Text); break;
                case FormatTokenKind.TimeSeparator: o.Add(o.Culture.TimeSeparator); break;
                case FormatTokenKind.General or FormatTokenKind.TextValue: break;
                default: Plain(t, o); break;
            }
        return true;
    }

    private static void Pad(long n, int width, FormatWriter o) => o.Add(n.ToString(width <= 1 ? "0" : new string('0', Math.Min(width, 20)), CultureInfo.InvariantCulture));

    /// <summary>Excel's calendar: day 60 is the 29th of February 1900 that never was, day 0 the "0th of January 1900".</summary>
    internal static (int Year, int Month, int Day) Split(long serial)
    {
        if (serial == 60) return (1900, 2, 29);
        if (serial == 0) return (1900, 1, 0);
        var d = new DateTime(1899, 12, 31).AddDays(serial > 60 ? serial - 1 : serial);
        return (d.Year, d.Month, d.Day);
    }
}
