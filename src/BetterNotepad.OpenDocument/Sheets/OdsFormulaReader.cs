using System.Text;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>
/// Turns formulas of OpenDocument files into those of an .xlsx: "of:=SUM([.A1:.B2];1)" → "SUM(A1:B2,1)". References stand in brackets with a
/// point in front of the cell, arguments are separated by semicolons, some functions have other names or another order of arguments.
/// Null means Excel has nothing for it: then the cell keeps its value.
/// </summary>
/// <param name="book">The number of another file.</param>
/// <param name="name">What a sheet is called in the new workbook.</param>
/// <param name="isSheet">Whether there is a sheet of this name.</param>
internal sealed class OdsFormulaReader(Func<string, int>? book = null, Func<string, string>? name = null, Func<string, bool>? isSheet = null)
{
    private const int MaxDepth = 256, MaxLength = 32768;

    private string _s = "";
    private int _i, _rows, _columns, _depth;
    private string? _sheet;
    private readonly Dictionary<int, HashSet<string>> _outside = [];

    /// <summary>The sheets of another file that formulas speak of.</summary>
    public IEnumerable<string> SheetsOf(int number) => _outside.TryGetValue(number, out var names) ? names : [];

    /// <summary>A file of OpenOffice before OpenFormula: functions have the names and arguments of its own time.</summary>
    private bool _old;

    /// <param name="formula">With its mark: "of:=", "oooc:=", "msoxl:=", or none.</param>
    /// <param name="rows">How far relative references move.</param>
    /// <param name="sheet">Given to references that name no sheet (names need one).</param>
    public string? Read(string? formula, int rows = 0, int columns = 0, string? sheet = null)
    {
        if (string.IsNullOrEmpty(formula)) return null;
        (_old, _rows, _columns, _i, _depth, _sheet) = (false, rows, columns, 0, 0, sheet);
        var s = formula;
        if (s.StartsWith("msoxl:", StringComparison.Ordinal)) return s[6..].TrimStart('=') is { Length: > 0 } own ? own : null;
        if (s.StartsWith("of:", StringComparison.Ordinal)) s = s[3..];
        else if (s.StartsWith("oooc:", StringComparison.Ordinal)) (s, _old) = (s[5..], true);
        else if (s.IndexOf(':') is > 0 and var colon && s.AsSpan(0, colon).IndexOfAnyExceptInRange('a', 'z') < 0 && s.Length > colon + 1 && s[colon + 1] == '=') return null; // some other program's language
        if (s.StartsWith('=')) s = s[1..];
        // "==": the cell is always calculated anew
        if (s.StartsWith('=')) s = s[1..];
        if (s.Length is 0 or > MaxLength) return null;
        _s = s;
        try
        {
            var result = Expression(false);
            return _i == _s.Length && result.Length is > 0 and <= MaxLength ? result : null;
        }
        catch (Unknown)
        {
            return null;
        }
    }

    /// <summary>Something Excel has no word for.</summary>
    private sealed class Unknown : Exception;

    /// <summary>Everything up to the end, or to a ";" or ")" that belongs to the caller.</summary>
    private string Expression(bool inArguments)
    {
        if (++_depth > MaxDepth) throw new Unknown();
        var sb = new StringBuilder();
        while (_i < _s.Length)
        {
            var c = _s[_i];
            switch (c)
            {
                case ')':
                    _depth--;
                    return sb.ToString();
                case ';':
                    if (!inArguments) throw new Unknown();
                    _depth--;
                    return sb.ToString();
                case '"':
                    sb.Append(Text());
                    break;
                case '[': sb.Append(Reference()); break;
                case '{': sb.Append(Array()); break;
                case '(':
                    _i++;
                    sb.Append('(').Append(Expression(false)).Append(')');
                    Close();
                    break;
                case '~':
                    _i++;
                    sb.Append(',');
                    break;
                case '!' when !(_i + 1 < _s.Length && _s[_i + 1] == '='):
                    _i++;
                    sb.Append(' ');
                    break;
                case '#': sb.Append(Error()); break;
                case '$' when _s.AsSpan(_i).StartsWith("$$"):
                    // a name that could be taken for something else
                    _i += 2;
                    if (_i < _s.Length && _s[_i] is '"' or '\'')
                    {
                        var end = _s.IndexOf(_s[_i], _i + 1);
                        if (end < 0) throw new Unknown();
                        sb.Append(_s, _i + 1, end - _i - 1);
                        _i = end + 1;
                    }
                    break;
                case '\'':
                {
                    // a name of a sheet or of another file; anything else is a label of a column in place of a reference
                    var end = _i;
                    do end = _s.IndexOf('\'', end + 1);
                    while (end > 0 && end + 1 < _s.Length && _s[end + 1] == '\'' && ++end > 0);
                    if (end < 0 || end + 2 >= _s.Length || _s[end + 1] is not ('.' or '#') || !(char.IsLetter(_s[end + 2]) || _s[end + 2] == '_')) throw new Unknown();
                    var place = _s[(_i + 1)..end].Replace("''", "'");
                    var isFile = _s[end + 1] == '#';
                    _i = end + 2;
                    var own = Word();
                    if (own.Contains('(')) throw new Unknown();
                    if (isFile) sb.Append(book?.Invoke(place) is > 0 and var number ? $"[{number}]!{own}" : throw new Unknown());
                    else sb.Append(OdsReference.Prefix(name?.Invoke(place) ?? place)).Append(own);
                    break;
                }
                default:
                    if (char.IsLetter(c) || c == '_') sb.Append(Word());
                    else if (char.IsAsciiDigit(c) || c == '.') sb.Append(Number());
                    else
                    {
                        sb.Append(c);
                        _i++;
                    }
                    break;
            }
            if (sb.Length > MaxLength) throw new Unknown();
        }
        _depth--;
        return sb.ToString();
    }

    private void Close()
    {
        if (_i >= _s.Length || _s[_i] != ')') throw new Unknown();
        _i++;
    }

    private string Text()
    {
        var from = _i++;
        while (_i < _s.Length)
        {
            if (_s[_i++] != '"') continue;
            if (_i < _s.Length && _s[_i] == '"')
            {
                _i++;
                continue;
            }
            return _s[from.._i];
        }
        throw new Unknown();
    }

    private string Number()
    {
        var from = _i;
        while (_i < _s.Length && (char.IsAsciiDigit(_s[_i]) || _s[_i] == '.')) _i++;
        if (_i + 1 < _s.Length && _s[_i] is 'E' or 'e' && (char.IsAsciiDigit(_s[_i + 1]) || _s[_i + 1] is '+' or '-' && _i + 2 < _s.Length && char.IsAsciiDigit(_s[_i + 2])))
        {
            _i += 2;
            while (_i < _s.Length && char.IsAsciiDigit(_s[_i])) _i++;
        }
        return _s[from.._i];
    }

    /// <summary>Errors as formulas have them; the first is what stands for a deleted cell.</summary>
    private static readonly string[] Errors = ["#REF!", "#N/A", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#NULL!"];

    private string Error()
    {
        foreach (var e in Errors)
        {
            if (!_s.AsSpan(_i).StartsWith(e, StringComparison.OrdinalIgnoreCase)) continue;
            _i += e.Length;
            return e;
        }
        throw new Unknown();
    }

    private string Reference()
    {
        var quoted = false;
        var end = _i + 1;
        for (; end < _s.Length; end++)
        {
            if (_s[end] == '\'') quoted = !quoted;
            else if (_s[end] == ']' && !quoted) break;
        }
        if (end >= _s.Length) throw new Unknown();
        var inside = _s.AsSpan(_i + 1, end - _i - 1);
        _i = end + 1;
        if (inside.IndexOf("#REF!") >= 0) return "#REF!";
        if (OdsReference.Parse(inside) is not { } r) throw new Unknown();
        if (r.File is null)
        {
            var on = r.Sheet ?? _sheet;
            return (r with { Sheet = on is null ? null : name?.Invoke(on) ?? on, LastSheet = r.LastSheet is { } last ? name?.Invoke(last) ?? last : null }).ToExcel("", _rows, _columns);
        }
        if (r.Sheet is null || book?.Invoke(r.File) is not (> 0 and var number)) throw new Unknown();
        if (!_outside.TryGetValue(number, out var names)) _outside[number] = names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        names.Add(r.Sheet);
        return r.ToExcel($"[{number}]", _rows, _columns);
    }

    /// <summary>{1;2|3;4} → {1,2;3,4}</summary>
    private string Array()
    {
        var sb = new StringBuilder("{");
        for (_i++; _i < _s.Length;)
        {
            var c = _s[_i];
            switch (c)
            {
                case '}':
                    _i++;
                    return sb.Append('}').ToString();
                case '"': sb.Append(Text()); break;
                case ';':
                    sb.Append(',');
                    _i++;
                    break;
                case '|':
                    sb.Append(';');
                    _i++;
                    break;
                case '#': sb.Append(Error()); break;
                case ' ': _i++; break;
                default:
                    if (char.IsAsciiLetter(c))
                    {
                        // TRUE() is written like a call even here
                        var word = _s[_i..].StartsWith("TRUE", StringComparison.OrdinalIgnoreCase) ? "TRUE" : _s[_i..].StartsWith("FALSE", StringComparison.OrdinalIgnoreCase) ? "FALSE" : throw new Unknown();
                        sb.Append(word);
                        _i += word.Length;
                        if (_s.AsSpan(_i).StartsWith("()")) _i += 2;
                    }
                    else if (char.IsAsciiDigit(c) || c is '-' or '+' or '.')
                    {
                        if (c is '-' or '+')
                        {
                            if (c == '-') sb.Append(c);
                            _i++;
                        }
                        sb.Append(Number());
                    }
                    else throw new Unknown();
                    break;
            }
        }
        throw new Unknown();
    }

    /// <summary>A name or a function with its arguments.</summary>
    private string Word()
    {
        var from = _i;
        while (_i < _s.Length && (char.IsLetterOrDigit(_s[_i]) || _s[_i] is '_' or '.' or '?' or '\\')) _i++;
        var word = _s[from.._i];
        var open = _i;
        while (open < _s.Length && _s[open] == ' ') open++;
        if (open >= _s.Length || _s[open] != '(')
        {
            // errors of LibreOffice by number
            if (word == "Err" && _i < _s.Length && _s[_i] == ':') throw new Unknown();
            // a table of a workbook that came from Excel: its columns stand in brackets
            if (_i < _s.Length && _s[_i] == '[' && (_i + 1 >= _s.Length || _s[_i + 1] is not ('.' or '$' or '\''))) throw new Unknown();
            // "Sheet1.Name": a name of a sheet that needs no apostrophes
            if (word.IndexOf('.') is > 0 and var point && point < word.Length - 1 && isSheet?.Invoke(word[..point]) == true) return OdsReference.Prefix(name?.Invoke(word[..point]) ?? word[..point]) + word[(point + 1)..];
            return word;
        }
        _i = open + 1;
        var arguments = new List<string>();
        while (true)
        {
            var one = Expression(true);
            if (_i >= _s.Length) throw new Unknown();
            var last = _s[_i] == ')';
            if (!last || arguments.Count > 0 || one.Trim().Length > 0) arguments.Add(one);
            _i++;
            if (last) break;
        }
        _word = word;
        return Function(word.ToUpperInvariant(), arguments);
    }

    private string Function(string name, List<string> a)
    {
        string Call(string? called, IEnumerable<string> with) => called is null ? throw new Unknown() : called + "(" + string.Join(',', with) + ")";
        // a value OpenFormula takes for granted and Excel asks for
        void Need(int count, string value)
        {
            while (a.Count > 0 && a.Count < count) a.Add(value);
        }
        if (_old)
        {
            switch (name)
            {
                // the way of writing (A1 or R1C1) came in between
                case "ADDRESS" when a.Count == 4: a.Insert(3, ""); break;
                case "CEILING" or "FLOOR" or "FDIST" or "FINV" or "CHIDIST" or "CHIINV" or "CHITEST" or "TDIST" or "NORMSDIST" or "NORMSINV" when a.Count < 3 || name[0] is 'F' && name != "FLOOR" || name[0] == 'T':
                    return Call(name, a);
            }
        }
        switch (name)
        {
            case "ROUND" or "ROUNDUP" or "ROUNDDOWN": Need(2, "0"); break;
            case "NORMDIST" or "GAMMADIST" or "WEIBULL" or "BINOMDIST": Need(4, "TRUE"); break;
            case "POISSON" or "EXPONDIST": Need(3, "TRUE"); break;
            // cumulative or not is the last argument there and the fourth here
            case "BETADIST" when a.Count <= 5: return Call("BETADIST", a);
            case "BETADIST": return Call("_xlfn.BETA.DIST", [a[0], a[1], a[2], a[5], a[3], a[4]]);
            case "FDIST": Need(4, "TRUE"); break;
            case "LOGNORMDIST" when a.Count < 4:
                Need(2, "0");
                Need(3, "1");
                return Call("LOGNORMDIST", a);
            case "CHISQDIST": Need(3, "TRUE"); break;
            case "HYPGEOMDIST" when a.Count == 5: return Call("_xlfn.HYPGEOM.DIST", a);
            case "NEGBINOMDIST" when a.Count == 4: return Call("_xlfn.NEGBINOM.DIST", a);
            case "BINOM.DIST.RANGE" or "B" when a.Count >= 3: return Call("_xlfn.BINOM.DIST.RANGE", a);
            case "CEILING" or "FLOOR" when a.Count == 0: throw new Unknown();
            case "WEEKNUM_ADD" or "ORG.LIBREOFFICE.WEEKNUM_EXCEL2003": return Call("WEEKNUM", a);
            case "ORG.LIBREOFFICE.WEEKNUM_OOO" when a.Count == 2 && a[1].Trim() == "2": return Call("_xlfn.ISOWEEKNUM", [a[0]]);
            case "ORG.LIBREOFFICE.WEEKNUM_OOO": return Call("WEEKNUM", a);
            // functions of LibreOffice that others can stand for
            case "ORG.OPENOFFICE.DAYSINMONTH" or "DAYSINMONTH" when a.Count == 1: return $"DAY(EOMONTH({a[0]},0))";
            case "ORG.OPENOFFICE.DAYSINYEAR" or "DAYSINYEAR" when a.Count == 1: return $"(DATE(YEAR({a[0]})+1,1,1)-DATE(YEAR({a[0]}),1,1))";
            case "ORG.OPENOFFICE.ISLEAPYEAR" or "ISLEAPYEAR" when a.Count == 1: return $"(DAY(DATE(YEAR({a[0]}),3,0))-28)";
            case "ORG.OPENOFFICE.WEEKSINYEAR" or "WEEKSINYEAR" when a.Count == 1: return $"_xlfn.ISOWEEKNUM(DATE(YEAR({a[0]}),12,28))";
            case "ORG.LIBREOFFICE.RAND.NV" when a.Count == 0: return "RAND()";
            case "ORG.LIBREOFFICE.RANDBETWEEN.NV" when a.Count == 2: return Call("RANDBETWEEN", a);
        }
        if (OdsNames.ToExcel(name) is { } known) return Call(known, a);
        // a function the user wrote has the name the user gave it; those of the programs themselves have a point in it
        if (name.Contains('.')) throw new Unknown();
        return Foreign.Contains(name) ? throw new Unknown() : Call(_word, a);
    }

    private string _word = "";

    /// <summary>Functions of LibreOffice that look like anybody's.</summary>
    private static readonly HashSet<string> Foreign = new(StringComparer.Ordinal)
        { "CURRENT", "STYLE", "EASTERSUNDAY", "MONTHS", "WEEKS", "YEARS", "ROT13", "DDE", "FOURIER", "REGEX", "RAWSUBTRACT", "ROUNDSIG", "COLOR", "EUROCONVERT", "IMTAN_ADD", "OPT_BARRIER", "OPT_TOUCH", "OPT_PROB_HIT", "OPT_PROB_INMONEY" };
}
