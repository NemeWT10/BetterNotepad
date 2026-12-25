using System.Globalization;

namespace BetterNotepad.Sheet;

public enum DateOrder : byte { YearMonthDay, DayMonthYear, MonthDayYear }

/// <summary>Month and day names of a language as number formats need them.</summary>
public sealed record DateNames(string[] Months, string[] MonthsGenitive, string[] ShortMonths, string[] Days, string[] ShortDays)
{
    public static readonly DateNames English = new(
        ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
        ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
        ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
        ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]);

    public static readonly DateNames Polish = new(
        ["styczeń", "luty", "marzec", "kwiecień", "maj", "czerwiec", "lipiec", "sierpień", "wrzesień", "październik", "listopad", "grudzień"],
        ["stycznia", "lutego", "marca", "kwietnia", "maja", "czerwca", "lipca", "sierpnia", "września", "października", "listopada", "grudnia"],
        ["sty", "lut", "mar", "kwi", "maj", "cze", "lip", "sie", "wrz", "paź", "lis", "gru"],
        ["niedziela", "poniedziałek", "wtorek", "środa", "czwartek", "piątek", "sobota"],
        ["niedz", "pon", "wt", "śr", "czw", "pt", "sob"]);

    private string[][]? _sortLists;

    /// <summary>What Excel sorts in the order of the calendar: short and long names of days, from Monday on, and of months. Polish short days are known with and without a point.</summary>
    internal string[][] SortLists
    {
        get
        {
            if (_sortLists is not null) return _sortLists;
            string[] days = [.. ShortDays[1..], ShortDays[0]];
            string[][] all = [days, [.. Days[1..], Days[0]], ShortMonths, Months];
            return _sortLists = ReferenceEquals(Days, Polish.Days) ? [Array.ConvertAll(days, d => d + "."), .. all] : all;
        }
    }

    private static readonly System.Collections.Concurrent.ConcurrentDictionary<int, DateNames?> ByLcid = new();

    /// <summary>The names of a Windows language number ([$-415] in a format), null when it says nothing.</summary>
    public static DateNames? Of(int lcid)
    {
        var lang = lcid & 0xFFFF;
        if ((lang & 0x3FF) == 0x09) return English;
        if (lang == 0x415) return Polish;
        if (lang is 0 or 0x400 or 0xF800 or 0xF400) return null;
        return ByLcid.GetOrAdd(lang, static l =>
        {
            try
            {
                return Of(CultureInfo.GetCultureInfo(l));
            }
            catch (CultureNotFoundException)
            {
                return null;
            }
        });
    }

    public static DateNames Of(CultureInfo c) => c.TwoLetterISOLanguageName switch
    {
        "en" => English,
        "pl" => Polish,
        _ => new DateNames(c.DateTimeFormat.MonthNames[..12], c.DateTimeFormat.MonthGenitiveNames[..12], c.DateTimeFormat.AbbreviatedMonthNames[..12], c.DateTimeFormat.DayNames, [.. c.DateTimeFormat.AbbreviatedDayNames.Select(d => d.TrimEnd('.'))]),
    };
}

/// <summary>
/// How numbers, dates and money are written and typed: what Excel takes from the regional settings of Windows, plus the language
/// of names Excel takes from its own interface (TRUE / PRAWDA, error codes).
/// </summary>
public sealed record SheetCulture
{
    public required string Name { get; init; }
    public string DecimalSeparator { get; init; } = ".";
    public string GroupSeparator { get; init; } = ",";
    public string ListSeparator { get; init; } = ",";
    public string DateSeparator { get; init; } = "/";
    public string TimeSeparator { get; init; } = ":";
    /// <summary>Codes in the file's form.</summary>
    public string ShortDate { get; init; } = "m/d/yyyy";
    public string LongDate { get; init; } = "dddd, mmmm d, yyyy";
    public string ShortTime { get; init; } = "h:mm";
    public string LongTime { get; init; } = "h:mm:ss AM/PM";
    public DateOrder Order { get; init; } = DateOrder.MonthDayYear;
    public string Currency { get; init; } = "$";
    /// <summary>"12 zł" instead of "$12".</summary>
    public bool CurrencyBehind { get; init; }
    public DateNames Names { get; init; } = DateNames.English;
    /// <summary>Language of TRUE / FALSE, errors, function names and format codes.</summary>
    public bool PolishTerms { get; init; }
    /// <summary>The Windows code page of the region, in which CHAR and CODE count.</summary>
    public int AnsiCodePage { get; init; } = 1252;

    public static readonly SheetCulture English = new() { Name = "en-US" };

    public static readonly SheetCulture Polish = new()
    {
        Name = "pl-PL", DecimalSeparator = ",", GroupSeparator = "\u00A0", ListSeparator = ";", DateSeparator = ".", ShortDate = "d.mm.yyyy", LongDate = "d mmmm yyyy", ShortTime = "hh:mm", LongTime = "hh:mm:ss",
        Order = DateOrder.DayMonthYear, Currency = "zł", CurrencyBehind = true, Names = DateNames.Polish, PolishTerms = true, AnsiCodePage = 1250,
    };

    public string True => PolishTerms ? "PRAWDA" : "TRUE";
    public string False => PolishTerms ? "FAŁSZ" : "FALSE";

    /// <summary>The settings of a .NET culture (the user's own changes in Windows included when it is the current one).</summary>
    public static SheetCulture From(CultureInfo c, bool polishTerms)
    {
        var (d, n) = (c.DateTimeFormat, c.NumberFormat);
        var shortDate = Code(d.ShortDatePattern);
        int y = shortDate.IndexOf('y'), m = shortDate.IndexOf('m'), day = shortDate.IndexOf('d');
        return new SheetCulture
        {
            Name = c.Name, DecimalSeparator = n.NumberDecimalSeparator, GroupSeparator = n.NumberGroupSeparator == "\u202F" ? "\u00A0" : n.NumberGroupSeparator, ListSeparator = c.TextInfo.ListSeparator,
            DateSeparator = d.DateSeparator, TimeSeparator = d.TimeSeparator, ShortDate = shortDate, LongDate = Code(d.LongDatePattern), ShortTime = Code(d.ShortTimePattern), LongTime = Code(d.LongTimePattern),
            Order = y < m ? DateOrder.YearMonthDay : day < m ? DateOrder.DayMonthYear : DateOrder.MonthDayYear,
            Currency = n.CurrencySymbol, CurrencyBehind = n.CurrencyPositivePattern is 1 or 3, Names = DateNames.Of(c), PolishTerms = polishTerms, AnsiCodePage = c.TextInfo.ANSICodePage,
        };

        // .NET pattern → Excel code
        static string Code(string p)
        {
            var sb = new System.Text.StringBuilder(p.Length + 4);
            var quoted = false;
            for (var i = 0; i < p.Length; i++)
            {
                var ch = p[i];
                if (ch == '\'')
                {
                    quoted = !quoted;
                    sb.Append('"');
                }
                else if (quoted) sb.Append(ch);
                else if (ch == 't')
                {
                    if (i + 1 < p.Length && p[i + 1] == 't') i++;
                    sb.Append("AM/PM");
                }
                else sb.Append(ch switch { 'M' => 'm', 'H' => 'h', _ => ch });
            }
            return sb.ToString();
        }
    }
}
