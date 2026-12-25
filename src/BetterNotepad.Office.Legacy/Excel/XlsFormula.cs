using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>
/// Writes the stored form of a formula (a list of tokens in the order they are calculated) as text in the A1 style of the new
/// format. Null means it cannot be written — it is damaged or points to something that is left behind — and the cell keeps its value.
/// </summary>
internal sealed class XlsFormula
{
    private const int MaxLength = 32768;

    private readonly XlsBook _book;
    private readonly BiffReader _tokens, _extra;
    private readonly int _row, _column;
        private readonly Stack<string> _stack = new();

    /// <summary>A shared formula reached over the edge of the sheet and came in again on the other side.</summary>
    private bool _wrapped;

    private int _size;

    private XlsFormula(XlsBook book, byte[] data, int length, int row, int column)
    {
        _book = book;
        _tokens = new BiffReader(data, new BiffRecord(0, 0, length), single: true);
        // constants of arrays stand behind the tokens
        _extra = new BiffReader(data, new BiffRecord(0, length, data.Length - length), single: true);
        (_row, _column) = (row, column);
    }

    /// <param name="data">The tokens and what belongs to them.</param>
    /// <param name="length">The size of the tokens alone.</param>
    /// <param name="row">The cell the formula is for: some references are stored as distances from it.</param>
    public static string? ToText(XlsBook book, byte[] data, int length, int row = 0, int column = 0) => ToText(book, data, length, row, column, out _);

    public static string? ToText(XlsBook book, byte[] data, int length, int row, int column, out bool wrapped)
    {
        wrapped = false;
        if (length <= 0 || length > data.Length) return null;
        try
        {
            var f = new XlsFormula(book, data, length, row, column);
            while (f._tokens.Left > 0)
                if (!f.Token()) return null;
            wrapped = f._wrapped;
            return f._stack.Count == 1 ? f._stack.Pop() : null;
        }
        catch (Exception e) when (e is InvalidDataException or InvalidOperationException)
        {
            return null;
        }
    }

    private bool Push(string? text)
    {
        // a formula may use its parts over and over, but text cannot grow without end
        if (text is null || (_size += text.Length) > MaxLength * 64 || text.Length > MaxLength) return false;
        _stack.Push(text);
        return true;
    }

    private bool Binary(string sign)
    {
        var right = _stack.Pop();
        return Push(_stack.Pop() + sign + right);
    }

    private bool Token()
    {
        var token = _tokens.U8();
        switch (token)
        {
            case 0x03: return Binary("+");
            case 0x04: return Binary("-");
            case 0x05: return Binary("*");
            case 0x06: return Binary("/");
            case 0x07: return Binary("^");
            case 0x08: return Binary("&");
            case 0x09: return Binary("<");
            case 0x0A: return Binary("<=");
            case 0x0B: return Binary("=");
            case 0x0C: return Binary(">=");
            case 0x0D: return Binary(">");
            case 0x0E: return Binary("<>");
            case 0x0F: return Binary(" ");
            case 0x10: return Binary(",");
            case 0x11: return Binary(":");
            case 0x12: return Push("+" + _stack.Pop());
            case 0x13: return Push("-" + _stack.Pop());
            case 0x14: return Push(_stack.Pop() + "%");
            case 0x15: return Push("(" + _stack.Pop() + ")");
            case 0x16: return Push("");
            case 0x17: return Push("\"" + _tokens.Text(_tokens.U8()).Replace("\"", "\"\"") + "\"");
            case 0x19: return Attribute();
            case 0x1C: return Push(XlsXml.Error(_tokens.U8()));
            case 0x1D: return Push(_tokens.U8() != 0 ? "TRUE" : "FALSE");
            case 0x1E: return Push(_tokens.U16().ToString(CultureInfo.InvariantCulture));
            case 0x1F: return Push(XlsXml.Number(_tokens.F64()));
        }
        // the same token comes in three classes: reference, value, array
        if (token is < 0x20 or > 0x7F) return false;
        switch (token & 0x1F)
        {
            case 0x00:
                _tokens.Skip(7);
                return Push(ArrayConstant());
            case 0x01:
                var number = _tokens.U16();
                return XlsFunctions.FixedCount(number) is { } fixedCount && Call(XlsFunctions.Name(number), fixedCount);
            case 0x02:
                var count = _tokens.U8() & 0x7F;
                var function = _tokens.U16();
                if ((function & 0x8000) != 0) return false; // a command of a macro sheet
                return function == 0xFF ? CallByName(count) : Call(XlsFunctions.Name(function), count);
            case 0x03: return Push(_book.NameOf((int)_tokens.U32()));
            case 0x04: return Push(Reference(false));
            case 0x05: return Push(Area(false));
            case 0x06 or 0x07 or 0x08:
                // a precalculated area: its parts follow as tokens; the areas themselves stand behind the formula
                _tokens.Skip(6);
                if ((token & 0x1F) == 0x06) _extra.Skip(_extra.U16() * 8L);
                return true;
            case 0x09 or 0x0E or 0x0F: _tokens.Skip(2); return true;
            case 0x0A: _tokens.Skip(4); return Push("#REF!");
            case 0x0B: _tokens.Skip(8); return Push("#REF!");
            case 0x0C: return Push(Reference(true));
            case 0x0D: return Push(Area(true));
            case 0x19:
                var link = _tokens.U16();
                return Push(_book.LinkedNameOf(link, (int)_tokens.U32()));
            case 0x1A: return OtherSheet(_tokens.U16(), () => Reference(false));
            case 0x1B: return OtherSheet(_tokens.U16(), () => Area(false));
            case 0x1C: return OtherSheet(_tokens.U16(), () => { _tokens.Skip(4); return "#REF!"; });
            case 0x1D: return OtherSheet(_tokens.U16(), () => { _tokens.Skip(8); return "#REF!"; });
            default: return false;
        }
    }

    private bool OtherSheet(int index, Func<string> reference)
    {
        var text = reference();
        // a link to another file that is not carried over: only the value of the cell stays; a deleted sheet is an error like in Excel
        if (_book.SheetPrefix(index) is { } prefix) return Push(prefix + text);
        return _book.IsOutside(index) ? false : Push("#REF!");
    }

    private bool Attribute()
    {
        var kind = _tokens.U8();
        var data = _tokens.U16();
        if ((kind & 0x04) != 0) _tokens.Skip((data + 1) * 2L); // the jump table of CHOOSE
        if ((kind & 0x10) != 0) return Push("SUM(" + _stack.Pop() + ")");
        return true; // spaces, jumps of IF, "recalculate always"
    }

    private bool Call(string? name, int count)
    {
        if (name is null) return false;
        var arguments = new string[count];
        for (var i = count - 1; i >= 0; i--) arguments[i] = _stack.Pop();
        return Push(name + "(" + string.Join(',', arguments) + ")");
    }

    /// <summary>Functions of add-ins, of macros, and those added after 2003: the name is the first argument.</summary>
    private bool CallByName(int count)
    {
        if (count == 0) return false;
        var arguments = new string[count - 1];
        for (var i = count - 2; i >= 0; i--) arguments[i] = _stack.Pop();
        return Push(_stack.Pop() + "(" + string.Join(',', arguments) + ")");
    }

    private string Reference(bool near)
    {
        var row = _tokens.U16();
        return Cell(row, _tokens.U16(), near);
    }

    private string Area(bool near)
    {
        int row1 = _tokens.U16(), row2 = _tokens.U16(), column1 = _tokens.U16(), column2 = _tokens.U16();
        // whole rows and columns stay whole on the larger sheet
        if (row1 == 0 && row2 == XlsXml.LastRow && (!near || ((column1 | column2) & 0x8000) == 0))
            return ColumnText(column1, near) + ":" + ColumnText(column2, near);
        if ((column1 & 0xFF) == 0 && (column2 & 0xFF) == XlsXml.LastColumn && (!near || ((column1 | column2) & 0x4000) == 0))
            return RowText(row1, column1, near) + ":" + RowText(row2, column2, near);
        return Cell(row1, column1, near) + ":" + Cell(row2, column2, near);
    }

    private string Cell(int row, int column, bool near) => ColumnText(column, near) + RowText(row, column, near);

    private string ColumnText(int column, bool near)
    {
        var c = column & 0xFF;
        if ((column & 0x4000) == 0) return "$" + XlsXml.Column(c);
        if (near)
        {
            c = _column + (sbyte)c;
            if (c is < 0 or > XlsXml.LastColumn) (_wrapped, c) = (true, c & XlsXml.LastColumn);
        }
        return XlsXml.Column(c);
    }

    private string RowText(int row, int column, bool near)
    {
        if ((column & 0x8000) == 0) return "$" + (row + 1).ToString(CultureInfo.InvariantCulture);
        if (near)
        {
            row = _row + (short)row;
            if (row is < 0 or > XlsXml.LastRow) (_wrapped, row) = (true, row & XlsXml.LastRow);
        }
        return (row + 1).ToString(CultureInfo.InvariantCulture);
    }

    private string? ArrayConstant()
    {
        int columns = _extra.U8() + 1, rows = _extra.U16() + 1;
        var sb = new StringBuilder("{");
        for (var i = 0; i < rows * columns; i++)
        {
            if (i > 0) sb.Append(i % columns == 0 ? ';' : ',');
            switch (_extra.U8())
            {
                case 1: sb.Append(XlsXml.Number(_extra.F64())); break;
                case 2: sb.Append('"').Append(_extra.LongText().Replace("\"", "\"\"")).Append('"'); break;
                case 4: sb.Append(_extra.U8() != 0 ? "TRUE" : "FALSE"); _extra.Skip(7); break;
                case 0x10: sb.Append(XlsXml.Error(_extra.U8())); _extra.Skip(7); break;
                default: _extra.Skip(8); break;
            }
            if (sb.Length > MaxLength) return null;
        }
        return sb.Append('}').ToString();
    }
}

/// <summary>The functions binary files call by number.</summary>
internal static class XlsFunctions
{
    /// <summary>Number:name, and after a slash how many arguments, where that is fixed and not stored with the call.</summary>
    private const string All =
        "0:COUNT 1:IF 2:ISNA/1 3:ISERROR/1 4:SUM 5:AVERAGE 6:MIN 7:MAX 8:ROW 9:COLUMN 10:NA/0 11:NPV 12:STDEV 13:DOLLAR 14:FIXED 15:SIN/1 16:COS/1 17:TAN/1 18:ATAN/1 19:PI/0 20:SQRT/1 " +
        "21:EXP/1 22:LN/1 23:LOG10/1 24:ABS/1 25:INT/1 26:SIGN/1 27:ROUND/2 28:LOOKUP 29:INDEX 30:REPT/2 31:MID/3 32:LEN/1 33:VALUE/1 34:TRUE/0 35:FALSE/0 36:AND 37:OR 38:NOT/1 39:MOD/2 " +
        "40:DCOUNT/3 41:DSUM/3 42:DAVERAGE/3 43:DMIN/3 44:DMAX/3 45:DSTDEV/3 46:VAR 47:DVAR/3 48:TEXT/2 49:LINEST 50:TREND 51:LOGEST 52:GROWTH 56:PV 57:FV 58:NPER 59:PMT 60:RATE 61:MIRR/3 " +
        "62:IRR 63:RAND/0 64:MATCH 65:DATE/3 66:TIME/3 67:DAY/1 68:MONTH/1 69:YEAR/1 70:WEEKDAY 71:HOUR/1 72:MINUTE/1 73:SECOND/1 74:NOW/0 75:AREAS/1 76:ROWS/1 77:COLUMNS/1 78:OFFSET 82:SEARCH " +
        "83:TRANSPOSE/1 86:TYPE/1 97:ATAN2/2 98:ASIN/1 99:ACOS/1 100:CHOOSE 101:HLOOKUP 102:VLOOKUP 105:ISREF/1 109:LOG 111:CHAR/1 112:LOWER/1 113:UPPER/1 114:PROPER/1 115:LEFT 116:RIGHT " +
        "117:EXACT/2 118:TRIM/1 119:REPLACE/4 120:SUBSTITUTE 121:CODE/1 124:FIND 125:CELL 126:ISERR/1 127:ISTEXT/1 128:ISNUMBER/1 129:ISBLANK/1 130:T/1 131:N/1 140:DATEVALUE/1 141:TIMEVALUE/1 " +
        "142:SLN/3 143:SYD/4 144:DDB 148:INDIRECT 162:CLEAN/1 163:MDETERM/1 164:MINVERSE/1 165:MMULT/2 167:IPMT 168:PPMT 169:COUNTA 183:PRODUCT 184:FACT/1 189:DPRODUCT/3 190:ISNONTEXT/1 " +
        "193:STDEVP 194:VARP 195:DSTDEVP/3 196:DVARP/3 197:TRUNC 198:ISLOGICAL/1 199:DCOUNTA/3 204:USDOLLAR 205:FINDB 206:SEARCHB 207:REPLACEB/4 208:LEFTB 209:RIGHTB 210:MIDB/3 211:LENB/1 " +
        "212:ROUNDUP/2 213:ROUNDDOWN/2 214:ASC/1 215:DBCS/1 216:RANK 219:ADDRESS 220:DAYS360 221:TODAY/0 222:VDB 227:MEDIAN 228:SUMPRODUCT 229:SINH/1 230:COSH/1 231:TANH/1 232:ASINH/1 " +
        "233:ACOSH/1 234:ATANH/1 235:DGET/3 244:INFO/1 247:DB 252:FREQUENCY/2 261:ERROR.TYPE/1 269:AVEDEV 270:BETADIST 271:GAMMALN/1 272:BETAINV 273:BINOMDIST/4 274:CHIDIST/2 275:CHIINV/2 " +
        "276:COMBIN/2 277:CONFIDENCE/3 278:CRITBINOM/3 279:EVEN/1 280:EXPONDIST/3 281:FDIST/3 282:FINV/3 283:FISHER/1 284:FISHERINV/1 285:FLOOR/2 286:GAMMADIST/4 287:GAMMAINV/3 288:CEILING/2 " +
        "289:HYPGEOMDIST/4 290:LOGNORMDIST/3 291:LOGINV/3 292:NEGBINOMDIST/3 293:NORMDIST/4 294:NORMSDIST/1 295:NORMINV/3 296:NORMSINV/1 297:STANDARDIZE/3 298:ODD/1 299:PERMUT/2 300:POISSON/3 " +
        "301:TDIST/3 302:WEIBULL/4 303:SUMXMY2/2 304:SUMX2MY2/2 305:SUMX2PY2/2 306:CHITEST/2 307:CORREL/2 308:COVAR/2 309:FORECAST/3 310:FTEST/2 311:INTERCEPT/2 312:PEARSON/2 313:RSQ/2 " +
        "314:STEYX/2 315:SLOPE/2 316:TTEST/4 317:PROB 318:DEVSQ 319:GEOMEAN 320:HARMEAN 321:SUMSQ 322:KURT 323:SKEW 324:ZTEST 325:LARGE/2 326:SMALL/2 327:QUARTILE/2 328:PERCENTILE/2 " +
        "329:PERCENTRANK 330:MODE 331:TRIMMEAN/2 332:TINV/2 336:CONCATENATE 337:POWER/2 342:RADIANS/1 343:DEGREES/1 344:SUBTOTAL 345:SUMIF 346:COUNTIF/2 347:COUNTBLANK/1 350:ISPMT/4 " +
        "351:DATEDIF/3 352:DATESTRING/1 353:NUMBERSTRING/2 354:ROMAN 358:GETPIVOTDATA 359:HYPERLINK 360:PHONETIC/1 361:AVERAGEA 362:MAXA 363:MINA 364:STDEVPA 365:VARPA 366:STDEVA 367:VARA " +
        "368:BAHTTEXT/1 369:THAIDAYOFWEEK/1 370:THAIDIGIT/1 371:THAIMONTHOFYEAR/1 372:THAINUMSOUND/1 373:THAINUMSTRING/1 374:THAISTRINGLENGTH/1 375:ISTHAIDIGIT/1 376:ROUNDBAHTDOWN/1 " +
        "377:ROUNDBAHTUP/1 378:THAIYEAR/1 379:RTD";

    /// <summary>Numbers only an .xlsb has: what Excel 2007 added, most of it taken in from the "Analysis ToolPak".</summary>
    private const string Since2007 =
        " 380:CUBEVALUE 381:CUBEMEMBER 382:CUBEMEMBERPROPERTY/3 383:CUBERANKEDMEMBER 384:HEX2BIN 385:HEX2DEC/1 386:HEX2OCT 387:DEC2BIN 388:DEC2HEX 389:DEC2OCT 390:OCT2BIN 391:OCT2HEX 392:OCT2DEC/1 " +
        "393:BIN2DEC/1 394:BIN2OCT 395:BIN2HEX 396:IMSUB/2 397:IMDIV/2 398:IMPOWER/2 399:IMABS/1 400:IMSQRT/1 401:IMLN/1 402:IMLOG2/1 403:IMLOG10/1 404:IMSIN/1 405:IMCOS/1 406:IMEXP/1 407:IMARGUMENT/1 " +
        "408:IMCONJUGATE/1 409:IMAGINARY/1 410:IMREAL/1 411:COMPLEX 412:IMSUM 413:IMPRODUCT 414:SERIESSUM/4 415:FACTDOUBLE/1 416:SQRTPI/1 417:QUOTIENT/2 418:DELTA 419:GESTEP 420:ISEVEN/1 421:ISODD/1 " +
        "422:MROUND/2 423:ERF 424:ERFC/1 425:BESSELJ/2 426:BESSELK/2 427:BESSELY/2 428:BESSELI/2 429:XIRR 430:XNPV/3 431:PRICEMAT 432:YIELDMAT 433:INTRATE 434:RECEIVED 435:DISC 436:PRICEDISC " +
        "437:YIELDDISC 438:TBILLEQ/3 439:TBILLPRICE/3 440:TBILLYIELD/3 441:PRICE 442:YIELD 443:DOLLARDE/2 444:DOLLARFR/2 445:NOMINAL/2 446:EFFECT/2 447:CUMPRINC/6 448:CUMIPMT/6 449:EDATE/2 " +
        "450:EOMONTH/2 451:YEARFRAC 452:COUPDAYBS 453:COUPDAYS 454:COUPDAYSNC 455:COUPNCD 456:COUPNUM 457:COUPPCD 458:DURATION 459:MDURATION 460:ODDLPRICE 461:ODDLYIELD 462:ODDFPRICE 463:ODDFYIELD " +
        "464:RANDBETWEEN/2 465:WEEKNUM 466:AMORDEGRC 467:AMORLINC 468:CONVERT/3 469:ACCRINT 470:ACCRINTM 471:WORKDAY 472:NETWORKDAYS 473:GCD 474:MULTINOMIAL 475:LCM 476:FVSCHEDULE/2 " +
        "477:CUBEKPIMEMBER 478:CUBESET 479:CUBESETCOUNT/1 480:IFERROR/2 481:COUNTIFS 482:SUMIFS 483:AVERAGEIF 484:AVERAGEIFS";

    /// <summary>
    /// The functions of the "Analysis ToolPak", part of the program since 2007. Old files name them in the language of the Excel
    /// that wrote them: English and Polish are known.
    /// </summary>
    private const string AddIn =
        "ACCRINT:NAL.ODS ACCRINTM:NAL.ODS.WYKUP AMORDEGRC:AMORT.NIELIN AMORLINC:AMORT.LIN BESSELI:BESSEL.I BESSELJ:BESSEL.J BESSELK:BESSEL.K BESSELY:BESSEL.Y " +
        "BIN2DEC:DWÓJK.NA.DZIES BIN2HEX:DWÓJK.NA.SZESN BIN2OCT:DWÓJK.NA.ÓSM COMPLEX:LICZBA.ZESP CONVERT:KONWERTUJ COUPDAYBS:WYPŁ.DNI.OD.POCZ COUPDAYS:WYPŁ.DNI " +
        "COUPDAYSNC:WYPŁ.DNI.NAST COUPNCD:WYPŁ.DATA.NAST COUPNUM:WYPŁ.LICZBA COUPPCD:WYPŁ.DATA.POPRZ CUMIPMT:SPŁAC.ODS CUMPRINC:SPŁAC.KAPIT DEC2BIN:DZIES.NA.DWÓJK " +
        "DEC2HEX:DZIES.NA.SZESN DEC2OCT:DZIES.NA.ÓSM DELTA:CZY.RÓWNE DISC:STOPA.DYSK DOLLARDE:CENA.DZIES DOLLARFR:CENA.UŁAM DURATION:ROCZ.PRZYCH EDATE:NR.SER.DATY " +
        "EFFECT:EFEKTYWNA EOMONTH:NR.SER.OST.DN.MIES ERF:FUNKCJA.BŁ ERFC:KOMP.FUNKCJA.BŁ FACTDOUBLE:SILNIA.DWUKR FVSCHEDULE:WART.PRZYSZŁ.KAP GCD:NAJW.WSP.DZIEL " +
        "GESTEP:SPRAWDŹ.PRÓG HEX2BIN:SZESN.NA.DWÓJK HEX2DEC:SZESN.NA.DZIES HEX2OCT:SZESN.NA.ÓSM IMABS:MODUŁ.LICZBY.ZESP IMAGINARY:CZ.UROJ.LICZBY.ZESP " +
        "IMARGUMENT:ARG.LICZBY.ZESP IMCONJUGATE:SPRZĘŻ.LICZBY.ZESP IMCOS:COS.LICZBY.ZESP IMDIV:ILORAZ.LICZB.ZESP IMEXP:EXP.LICZBY.ZESP IMLN:LN.LICZBY.ZESP " +
        "IMLOG10:LOG10.LICZBY.ZESP IMLOG2:LOG2.LICZBY.ZESP IMPOWER:POTĘGA.LICZBY.ZESP IMPRODUCT:ILOCZYN.LICZB.ZESP IMREAL:CZ.RZECZ.LICZBY.ZESP IMSIN:SIN.LICZBY.ZESP " +
        "IMSQRT:PIERWIASTEK.LICZBY.ZESP IMSUB:RÓŻN.LICZB.ZESP IMSUM:SUMA.LICZB.ZESP INTRATE:STOPA.PROC ISEVEN:CZY.PARZYSTE ISODD:CZY.NIEPARZYSTE LCM:NAJMN.WSP.WIEL " +
        "MDURATION:ROCZ.PRZYCH.M MROUND:ZAOKR.DO.WIELOKR MULTINOMIAL:WIELOMIAN NETWORKDAYS:DNI.ROBOCZE NOMINAL:NOMINALNA OCT2BIN:ÓSM.NA.DWÓJK OCT2DEC:ÓSM.NA.DZIES " +
        "OCT2HEX:ÓSM.NA.SZESN ODDFPRICE:CENA.PIERW.OKR ODDFYIELD:RENT.PIERW.OKR ODDLPRICE:CENA.OST.OKR ODDLYIELD:RENT.OST.OKR PRICE:CENA PRICEDISC:CENA.DYSK " +
        "PRICEMAT:CENA.WYKUP QUOTIENT:CZ.CAŁK.DZIELENIA RANDBETWEEN:LOS.ZAKR RECEIVED:KWOTA.WYKUP SERIESSUM:SUMA.SZER.POT SQRTPI:PIERW.PI TBILLEQ:RENT.EKW.BS " +
        "TBILLPRICE:CENA.BS TBILLYIELD:RENT.BS WEEKNUM:NUM.TYG WORKDAY:DZIEŃ.ROBOCZY XIRR:XIRR XNPV:XNPV YEARFRAC:CZĘŚĆ.ROKU YIELD:RENTOWNOŚĆ YIELDDISC:RENT.DYSK " +
        "YIELDMAT:RENT.WYKUP";

    private static readonly Dictionary<string, string> AddInNames = AddIn.Split(' ').Select(e => e.Split(':')).SelectMany(p => p.Select(n => (Name: n, English: p[0]))).DistinctBy(p => p.Name)
        .ToDictionary(p => p.Name, p => p.English, StringComparer.OrdinalIgnoreCase);

    /// <summary>The English name of an add-in function; null when no add-in of Excel has it, so that nothing could calculate it.</summary>
    public static string? AddInName(string name) => AddInNames.GetValueOrDefault(name);

    private static readonly Dictionary<int, (string Name, int? Count)> Table = (All + Since2007).Split(' ').Select(e => e.Split(':', '/'))
        .ToDictionary(p => int.Parse(p[0], CultureInfo.InvariantCulture), p => (p[1], p.Length > 2 ? int.Parse(p[2], CultureInfo.InvariantCulture) : (int?)null));

    public static string? Name(int number) => Table.TryGetValue(number, out var f) ? f.Name : null;

    public static int? FixedCount(int number) => Table.TryGetValue(number, out var f) ? f.Count : null;
}
