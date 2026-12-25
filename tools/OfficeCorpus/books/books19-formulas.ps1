# Ground truth for the formula engine: every category of functions over one data sheet.

$script:Books['19-formulas'] = @{ FormulaLocal = $true; Write = {
    $excel = $args[0]
    $b = New-Book $excel 'Dane'
    $data = $b.Worksheets.Item(1)

    $regions = 'Północ', 'Południe', 'Wschód', 'Zachód'
    $products = 'Śruba', 'Nakrętka', 'Podkładka', 'Kołek', 'Wkręt', 'Gwóźdź', 'Zawias'
    $people = 'Anna Kowalska', 'Jan Nowak', 'Ewa Wiśniewska', 'Piotr Zając', 'Ola Lis', 'Adam Król'
    $rows = @(, @('Id', 'Region', 'Produkt', 'Osoba', 'Ilość', 'Cena', 'Data', 'Aktywny', 'Liczba', 'Tekst', 'Mieszane', 'Kod'))
    foreach ($i in 1..40) {
        $mixed = switch ($i % 8) { 0 { '' } 1 { $i * 1.5 } 2 { "'$($i * 3)" } 3 { $true } 4 { -$i } 5 { 'abc' } 6 { 0 } 7 { $false } }
        $rows += , @($i, $regions[($i * 3) % 4], $products[($i * 5) % 7], $people[($i * 7) % 6], (($i * 37) % 101 + 1), ([Math]::Round(0.35 + (($i * 53) % 97) / 7.0, 2)),
            (45292 + ($i * 23) % 700), ($i % 3 -ne 0), ([Math]::Round((($i * 7919) % 2003 - 1001) / 8.0, 3)), "  $($products[$i % 7].ToUpper()) nr $i  ", $mixed, ('AB-{0:000}-{1}' -f (($i * 13) % 1000), [char](65 + $i % 26)))
    }
    Set-Block $data 'A1' $rows
    Set-NumberFormat $data.Range('G2:G41') 'yyyy-mm-dd'
    $data.Range('A1:L1').Font.Bold = $true
    Set-ColumnWidths $data @(5, 10, 12, 17, 7, 7, 11, 8, 10, 22, 9, 11)
    # Database criteria and small matrices.
    Set-Block $data 'N1' @(@('Region', 'Ilość', 'Produkt'), @('Północ', '>20', ''), @('Zachód', '', 'W*'))
    Set-Block $data 'N6' @(@(4, 7, 2), @(3, 6, 1), @(2, 5, 3))
    Set-Block $data 'R6' @(@(1, 2), @(0, -1), @(5, 4))
    Set-Block $data 'N11' @(@(45292), @(45299), @(45413), @(45600))
    Set-Block $data 'O11' @(@(-10000), @(2500), @(3200), @(4100), @(2900))
    Set-Block $data 'P11' @(@(45000), @(45180), @(45400), @(45700), @(46000))
    Set-En ($b.Names.Add('Stawka', '=1')) 'RefersTo' '=0.23'
    $null = $b.Names.Add('Ilosci', '=Dane!$E$2:$E$41')
    $null = $b.Names.Add('Ceny', '=Dane!$F$2:$F$41')
    $second = Add-Sheet $b 'Arkusz 2'
    Set-Block $second 'A1' @(@(10, 20, 30), @(40, 50, 60))

    $categories = [ordered]@{}
    $E = 'Dane!$E$2:$E$41'; $F = 'Dane!$F$2:$F$41'; $Bc = 'Dane!$B$2:$B$41'; $C = 'Dane!$C$2:$C$41'; $D = 'Dane!$D$2:$D$41'
    $G = 'Dane!$G$2:$G$41'; $H = 'Dane!$H$2:$H$41'; $I = 'Dane!$I$2:$I$41'; $K = 'Dane!$K$2:$K$41'; $A = 'Dane!$A$2:$A$41'

    # ---- per-row formulas: many different inputs for the same functions
    function Expand([string[]]$Templates, [int[]]$Rows) {
        foreach ($t in $Templates) { foreach ($r in $Rows) { $t.Replace('#', "$r") } }
    }
    $list = @()
    $list += Expand @('=ABS(Dane!I#)', '=SIGN(Dane!I#)', '=INT(Dane!I#)', '=TRUNC(Dane!I#,1)', '=ROUND(Dane!I#,1)', '=ROUND(Dane!I#,-1)', '=ROUNDUP(Dane!I#,0)', '=ROUNDDOWN(Dane!I#,2)',
        '=MOD(Dane!I#,7)', '=CEILING(Dane!I#,5)', '=FLOOR(Dane!I#,5)', '=CEILING.MATH(Dane!I#,4)', '=FLOOR.MATH(Dane!I#,4)', '=MROUND(Dane!E#,8)', '=EVEN(Dane!I#)', '=ODD(Dane!I#)', '=SQRT(ABS(Dane!I#))', '=Dane!E#*Dane!F#') (2..15)
    $list += '=SUM(Dane!E2:E41)', "=SUM($E,$F,100)", '=SUM(Dane!K2:K41)', '=SUM(TRUE,"3",4)', '=SUM({1,2;3,4})', '=PRODUCT(Dane!E2:E6)', '=SUMSQ(Dane!E2:E11)', "=SUMPRODUCT($E,$F)", "=SUMPRODUCT(($Bc=""Północ"")*$E)", "=SUMPRODUCT(--($E>50))",
        '=SUMX2MY2({2,3,4},{1,2,3})', '=SUMXMY2({2,3,4},{1,1,1})', '=SUMX2PY2({2,3},{4,5})', '=QUOTIENT(100,7)', '=QUOTIENT(-100,7)', '=GCD(84,126,210)', '=LCM(4,6,10)', '=FACT(10)', '=FACTDOUBLE(9)', '=COMBIN(10,3)', '=COMBINA(10,3)', '=PERMUT(10,3)',
        '=MULTINOMIAL(2,3,4)', '=POWER(2,10)', '=2^-2', '=-2^2', '=EXP(1)', '=LN(10)', '=LOG(100)', '=LOG(8,2)', '=LOG10(0.001)', '=PI()', '=SQRTPI(2)', '=SIN(PI()/6)', '=COS(PI()/3)', '=TAN(PI()/4)', '=ASIN(0.5)', '=ACOS(0.5)', '=ATAN(1)', '=ATAN2(1,1)',
        '=SINH(1)', '=COSH(1)', '=TANH(1)', '=ASINH(1)', '=ACOSH(2)', '=ATANH(0.5)', '=DEGREES(PI())', '=RADIANS(180)', '=COT(1)', '=SEC(1)', '=CSC(1)', '=ACOT(2)', '=ROMAN(2026)', '=ARABIC("MMXXVI")', '=BASE(255,2,10)', '=DECIMAL("FF",16)',
        "=SUMIF($Bc,""Północ"",$E)", "=SUMIF($E,"">50"")", "=SUMIF($C,""*a*"",$E)", "=SUMIF($C,""?????"",$E)", "=SUMIF($A,""<=10"",$F)", "=SUMIFS($E,$Bc,""Zachód"",$E,"">20"")", "=SUMIFS($F,$C,""W*"",$H,TRUE)", "=SUMIFS($E,$G,"">=""&DATE(2024,6,1),$G,""<""&DATE(2025,1,1))", "=SUMIFS($E,$Bc,""<>Północ"")",
        '=MMULT(Dane!N6:P8,Dane!R6:S8)', '=MINVERSE(Dane!N6:P8)', '=MDETERM(Dane!N6:P8)', '=MUNIT(3)', '=TRANSPOSE(Dane!R6:S8)', '=SERIESSUM(2,0,1,{1,1,1,1})', '=CEILING.PRECISE(-4.3)', '=FLOOR.PRECISE(-4.3)', '=ISO.CEILING(4.3,2)', '=AGGREGATE(9,6,Dane!E2:E41)'
    $categories['Matematyka'] = $list

    $list = @()
    foreach ($col in $E, $F, $I, $K) {
        foreach ($fn in 'AVERAGE', 'AVERAGEA', 'MEDIAN', 'MIN', 'MAX', 'MINA', 'MAXA', 'COUNT', 'COUNTA', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P') { $list += "=$fn($col)" }
    }
    $list += "=COUNTBLANK($K)", "=COUNTIF($Bc,""Północ"")", "=COUNTIF($E,"">50"")", "=COUNTIF($C,""*ó*"")", "=COUNTIF($C,""<>Śruba"")", "=COUNTIF($K,""abc"")", "=COUNTIF($K,0)", "=COUNTIF($K,"""")", "=COUNTIF($K,""<>"")", "=COUNTIF($H,TRUE)", "=COUNTIF($D,""? *"")",
        "=COUNTIFS($Bc,""Wschód"",$E,"">30"")", "=COUNTIFS($C,""*k*"",$H,FALSE)", "=AVERAGEIF($Bc,""Południe"",$E)", "=AVERAGEIF($E,"">1000"")", "=AVERAGEIFS($F,$Bc,""Północ"",$E,"">10"")", "=MAXIFS($E,$Bc,""Zachód"")", "=MINIFS($F,$C,""Kołek"")",
        "=LARGE($E,1)", "=LARGE($E,3)", "=SMALL($F,2)", "=RANK.EQ(Dane!E2,$E)", "=RANK.AVG(Dane!E3,$E,1)", "=RANK(Dane!F4,$F)", "=PERCENTILE.INC($E,0.9)", "=PERCENTILE.EXC($E,0.9)", "=QUARTILE.INC($F,1)", "=QUARTILE.EXC($F,3)", "=PERCENTRANK.INC($E,Dane!E5)", "=PERCENTRANK.EXC($E,Dane!E5)",
        "=MODE.SNGL(1,2,2,3,3,3)", "=GEOMEAN($E)", "=HARMEAN($E)", "=TRIMMEAN($E,0.2)", "=AVEDEV($E)", "=DEVSQ($E)", "=SKEW($I)", "=SKEW.P($I)", "=KURT($I)", "=CORREL($E,$F)", "=PEARSON($E,$F)", "=RSQ($E,$F)", "=COVARIANCE.P($E,$F)", "=COVARIANCE.S($E,$F)",
        "=SLOPE($E,$A)", "=INTERCEPT($E,$A)", "=STEYX($E,$A)", "=FORECAST.LINEAR(50,$E,$A)", "=FORECAST(45,$F,$A)", "=TREND($E,$A,50)", "=GROWTH({2,4,8,16},{1,2,3,4},5)", "=LINEST($E,$A)", "=STANDARDIZE(5,3,2)", "=NORM.DIST(1,0,1,TRUE)", "=NORM.INV(0.975,0,1)", "=NORM.S.DIST(1.96,TRUE)", "=NORM.S.INV(0.5)",
        "=BINOM.DIST(3,10,0.5,FALSE)", "=POISSON.DIST(2,3,TRUE)", "=EXPON.DIST(1,2,TRUE)", "=T.DIST(2,10,TRUE)", "=T.INV.2T(0.05,10)", "=CHISQ.DIST(3,4,TRUE)", "=CHISQ.INV.RT(0.05,4)", "=F.DIST(2,3,8,TRUE)", "=GAMMA(5.5)", "=GAMMALN(10)", "=BETA.DIST(0.4,2,3,TRUE)", "=WEIBULL.DIST(1,2,3,TRUE)", "=LOGNORM.DIST(2,0,1,TRUE)",
        "=CONFIDENCE.NORM(0.05,2,50)", "=PROB({1,2,3},{0.2,0.3,0.5},1,2)", "=FREQUENCY($E,{20,40,60,80})", "=FISHER(0.5)", "=PHI(1)", "=GAUSS(1)", "=COUNT(""5"",TRUE,""a"")", "=AVERAGE(""5"",TRUE)", "=MAX(Dane!K2:K9)", "=AVERAGE(Dane!J2:J5)"
    $categories['Statystyka'] = $list

    $list = @()
    $list += Expand @('=LEN(Dane!J#)', '=TRIM(Dane!J#)', '=LOWER(Dane!J#)', '=PROPER(Dane!J#)', '=UPPER(Dane!D#)', '=LEFT(Dane!D#,4)', '=RIGHT(Dane!L#,5)', '=MID(Dane!L#,4,3)', '=FIND("-",Dane!L#)', '=SEARCH("a",Dane!D#)', '=SUBSTITUTE(Dane!L#,"-","/",2)', '=REPLACE(Dane!L#,1,2,"XY")',
        '=CONCATENATE(Dane!D#," (",Dane!B#,")")', '=Dane!C#&" x"&Dane!E#', '=TEXT(Dane!F#,"0.00 zł")', '=TEXT(Dane!G#,"yyyy-mm-dd")', '=VALUE(MID(Dane!L#,4,3))', '=REPT("*",MOD(Dane!E#,9))', '=EXACT(Dane!C#,UPPER(Dane!C#))', '=CODE(Dane!D#)', '=TEXTBEFORE(Dane!D#," ")', '=TEXTAFTER(Dane!D#," ")') (2..21)
    $list += '=CONCAT(Dane!C2:C5)', '=TEXTJOIN(", ",TRUE,Dane!C2:C6)', '=TEXTJOIN(";",FALSE,Dane!K2:K10)', '=TEXTSPLIT("a,b;c,d",",",";")', '=CHAR(65)', '=CHAR(185)', '=UNICHAR(8364)', '=UNICODE("ż")', '=LEN("zażółć")', '=FIND("ó","zażółć")', '=SEARCH("?ó*","zażółć")', '=SEARCH("~?","co?")',
        '=FIND("x","abc")', '=LEFT("abc",-1)', '=LEFT("abc",10)', '=MID("abc",5,2)', '=FIXED(1234567.891,1)', '=FIXED(-1234.5678,-2,TRUE)', '=DOLLAR(1234.567,2)', '=TEXT(1234567.891,"#,##0.00")', '=TEXT(0.256,"0.0%")', '=TEXT(45123.75,"dd.mm.yyyy hh:mm")', '=TEXT(45123,"dddd")', '=TEXT(45123,"mmmm")', '=TEXT(1.5,"[h]:mm")', '=TEXT(5,"000")', '=TEXT(-5,"0;(0);-")', '=TEXT("abc","@@")', '=TEXT(12.3456,"General")', '=TEXT(1234,"0.00E+00")', '=TEXT(2.75,"# ?/?")',
        '=NUMBERVALUE("1.234,5",",",".")', '=VALUE("12%")', '=VALUE("2026-03-14")', '=VALUE("14:30")', '=VALUE("abc")', '=T("x")', '=T(5)', '=N("x")', '=N(TRUE)', '=CLEAN("a"&CHAR(10)&"b")', '=PROPER("ŻÓŁTA łódź o''neil 2nd")', '=ARRAYTOTEXT({1,2,3})', '=VALUETOTEXT("a",1)', '=ENCODEURL("a b&ż")', '=BAHTTEXT(12)', '=ASC("abc")', '=LEN("")', '=""&1/3', '=1&2', '="a"<"B"', '="abc"="ABC"'
    # TEXT takes format codes of the current locale (decimal comma, "rrrr" for the year in Polish).
    $list += Expand @('=TEXT(Dane!F#,"0,00 zł")', '=TEXT(Dane!G#,"rrrr-mm-dd")', '=TEXT(Dane!G#,"dddd, d mmmm rrrr")', '=TEXT(Dane!I#,"# ##0,00;[Czerwony]-# ##0,00")') (2..11)
    $categories['Tekst'] = $list

    $list = @()
    $list += Expand @('=IF(Dane!E#>50,"dużo","mało")', '=IF(Dane!H#,Dane!E#,-Dane!E#)', '=IFS(Dane!E#<25,"A",Dane!E#<50,"B",Dane!E#<75,"C",TRUE,"D")', '=SWITCH(Dane!B#,"Północ",1,"Południe",2,"Wschód",3,4)', '=AND(Dane!E#>10,Dane!H#)', '=OR(Dane!I#<0,Dane!F#>5)', '=XOR(Dane!H#,Dane!E#>50)', '=NOT(Dane!H#)', '=IFERROR(1/MOD(Dane!E#,3),"dzielenie przez zero")') (2..13)
    $list += '=TRUE()', '=FALSE()', '=AND(TRUE,"TRUE")', '=OR(0,0)', '=AND(1,2,3)', '=AND(Dane!K2:K10)', '=IF(0,"tak")', '=IF(1,,5)', '=IFNA(NA(),"brak")', '=IFNA(1/0,"brak")', '=IFERROR(SQRT(-1),0)', '=IF(""="","puste","nie")', '=IF("a",1,2)',
        '=LET(x,5,y,x*2,x+y)', '=LET(ile,COUNTA(Dane!C2:C41),ile&" pozycji")', '=LAMBDA(a,b,a*b)(6,7)', '=MAP({1,2,3},LAMBDA(x,x*x))', '=REDUCE(0,{1,2,3,4},LAMBDA(s,x,s+x))', '=SCAN(0,{1,2,3},LAMBDA(s,x,s+x))', '=BYROW({1,2;3,4},LAMBDA(r,SUM(r)))', '=BYCOL({1,2;3,4},LAMBDA(c,MAX(c)))', '=MAKEARRAY(2,3,LAMBDA(r,c,r*c))'
    $categories['Logika'] = $list

    $list = @()
    $list += Expand @('=VLOOKUP(Dane!C#,Dane!$C$2:$F$41,4,FALSE)', '=HLOOKUP("Cena",Dane!$A$1:$L$41,#,FALSE)', '=INDEX(Dane!$D$2:$D$41,MATCH(#,Dane!$A$2:$A$41,0))', '=MATCH(Dane!C#,Dane!$C$2:$C$41,0)', '=XLOOKUP(Dane!D#,Dane!$D$2:$D$41,Dane!$E$2:$E$41)', '=XMATCH(Dane!E#,Dane!$E$2:$E$41)', '=OFFSET(Dane!$A$1,#,3)', '=INDIRECT("Dane!D"&#)') (2..9)
    $list += '=VLOOKUP(25.5,Dane!A2:F41,3)', '=VLOOKUP(100,Dane!A2:F41,4)', '=VLOOKUP(0,Dane!A2:F41,2)', '=VLOOKUP("Pod*",Dane!C2:F41,3,FALSE)', '=VLOOKUP("brak",Dane!C2:F41,2,FALSE)', '=VLOOKUP(1,Dane!A2:F41,9,FALSE)', '=MATCH(33,Dane!A2:A41,1)', '=MATCH(5,{9,7,5,3},-1)', '=MATCH("*czarn*",Dane!C2:C41,0)', '=LOOKUP(20,Dane!A2:A41,Dane!E2:E41)', '=LOOKUP(2,{1,2,3},{"a","b","c"})',
        '=INDEX(Dane!A2:F41,3,4)', '=SUM(INDEX(Dane!E2:F41,0,1))', '=INDEX({1,2;3,4},2,1)', '=INDEX(Dane!A2:F41,99,1)', '=XLOOKUP("brak",Dane!C2:C41,Dane!E2:E41,"nie ma")', '=XLOOKUP(33.5,Dane!A2:A41,Dane!D2:D41,,-1)', '=XLOOKUP(33.5,Dane!A2:A41,Dane!D2:D41,,1)', '=XLOOKUP("No*",Dane!C2:C41,Dane!F2:F41,,2)', '=XLOOKUP("Śruba",Dane!C2:C41,Dane!A2:A41,,0,-1)', '=XLOOKUP(5,Dane!A2:A41,Dane!B2:D41)', '=XMATCH("Zawias",Dane!C2:C41,0,-1)',
        '=CHOOSE(2,"a","b","c")', '=SUM(CHOOSE({1,2},Dane!E2:E5,Dane!F2:F5))', '=ROW()', '=COLUMN()', '=ROW(Dane!C7)', '=COLUMN(Dane!C7)', '=ROWS(Dane!A2:F41)', '=COLUMNS(Dane!A2:F41)', '=AREAS((Dane!A1:B2,Dane!D1))', '=ADDRESS(3,4)', '=ADDRESS(3,4,4,TRUE,"Arkusz 2")', '=SUM(OFFSET(Dane!E2,0,0,5,1))', '=SUM(INDIRECT("Dane!E2:E6"))', '=SUM(''Arkusz 2''!A1:C2)', '=''Arkusz 2''!B2*Stawka', '=SUM(Ilosci)', '=SUMPRODUCT(Ilosci,Ceny)*(1+Stawka)', '=FORMULATEXT(Dane!N1)', '=HYPERLINK("https://www.example.com","odnośnik")', '=SUM(Dane!E2:E5 Dane!E4:E8)', '=SUM((Dane!E2:E3,Dane!E6:E7))', '=SUM(Dane!E:E)', '=COUNTA(Dane!1:1)',
        '=SORT(Dane!E2:E11)', '=SORT(Dane!C2:F9,3,-1)', '=SORTBY(Dane!C2:C11,Dane!E2:E11,1)', '=UNIQUE(Dane!B2:B41)', '=UNIQUE(Dane!C2:C41,FALSE,TRUE)', '=FILTER(Dane!C2:E41,Dane!E2:E41>80)', '=FILTER(Dane!C2:C41,Dane!E2:E41>1000,"nic")', '=SEQUENCE(3,4)', '=SEQUENCE(4,1,10,-2)', '=TAKE(Dane!A2:C41,3)', '=DROP(Dane!A2:C6,3)', '=CHOOSECOLS(Dane!A2:F5,1,-1)', '=CHOOSEROWS(Dane!A2:C9,2,4)', '=HSTACK({1;2},{3;4})', '=VSTACK({1,2},{3,4})', '=TOCOL({1,2;3,4})', '=TOROW({1,2;3,4})', '=WRAPROWS({1,2,3,4,5},2)', '=WRAPCOLS({1,2,3,4,5},2,0)', '=EXPAND({1},2,2,0)', '=TRANSPOSE({1,2,3})'
    $categories['Wyszukiwanie'] = $list

    $list = @()
    $list += Expand @('=YEAR(Dane!G#)', '=MONTH(Dane!G#)', '=DAY(Dane!G#)', '=WEEKDAY(Dane!G#)', '=WEEKDAY(Dane!G#,2)', '=WEEKNUM(Dane!G#)', '=ISOWEEKNUM(Dane!G#)', '=EOMONTH(Dane!G#,1)', '=EDATE(Dane!G#,-2)', '=DATEDIF(DATE(2024,1,1),Dane!G#,"m")', '=DAYS(DATE(2026,1,1),Dane!G#)', '=NETWORKDAYS(DATE(2024,1,1),Dane!G#)', '=WORKDAY(Dane!G#,10)', '=YEARFRAC(DATE(2024,1,1),Dane!G#,1)') (2..11)
    $list += '=DATE(2026,3,14)', '=DATE(2026,14,1)', '=DATE(2026,1,-1)', '=DATE(1900,2,29)', '=TIME(13,45,30)', '=TIME(25,0,0)', '=DATEVALUE("2026-03-14")', '=TIMEVALUE("23:59:59")', '=HOUR(0.75)', '=MINUTE(0.5423)', '=SECOND(0.54231)', '=DAYS360(DATE(2025,1,31),DATE(2025,3,31))', '=DAYS360(DATE(2025,1,31),DATE(2025,3,31),TRUE)',
        '=DATEDIF(DATE(1990,5,17),DATE(2026,3,14),"y")', '=DATEDIF(DATE(1990,5,17),DATE(2026,3,14),"ym")', '=DATEDIF(DATE(1990,5,17),DATE(2026,3,14),"md")', '=DATEDIF(DATE(1990,5,17),DATE(2026,3,14),"yd")', '=DATEDIF(DATE(1990,5,17),DATE(2026,3,14),"d")', '=NETWORKDAYS(DATE(2026,1,1),DATE(2026,12,31),Dane!N11:N14)', '=NETWORKDAYS.INTL(DATE(2026,1,1),DATE(2026,1,31),11)', '=WORKDAY.INTL(DATE(2026,1,1),20,"0000111")', '=YEARFRAC(DATE(2025,1,1),DATE(2026,7,1))', '=YEARFRAC(DATE(2025,1,1),DATE(2026,7,1),2)', '=YEARFRAC(DATE(2025,1,1),DATE(2026,7,1),3)', '=YEARFRAC(DATE(2025,1,1),DATE(2026,7,1),4)', '=DATE(2026,3,14)-DATE(2025,3,14)', '=DATE(2026,3,14)+0.5', '="2026-03-14"-"2026-01-01"'
    $categories['Daty'] = $list

    $categories['Finanse'] = '=PMT(0.05/12,120,-100000)', '=PMT(0.05/12,120,-100000,0,1)', '=IPMT(0.05/12,1,120,-100000)', '=PPMT(0.05/12,1,120,-100000)', '=PV(0.08/12,240,-500)', '=FV(0.06/12,120,-200,-1000)', '=NPER(0.01,-100,1000)', '=RATE(48,-200,8000)', '=NPV(0.1,Dane!O12:O15)+Dane!O11', '=IRR(Dane!O11:O15)', '=MIRR(Dane!O11:O15,0.1,0.12)', '=XNPV(0.09,Dane!O11:O15,Dane!P11:P15)', '=XIRR(Dane!O11:O15,Dane!P11:P15)',
        '=CUMIPMT(0.09/12,360,125000,13,24,0)', '=CUMPRINC(0.09/12,360,125000,13,24,0)', '=ISPMT(0.1/12,1,36,8000000)', '=SLN(30000,7500,10)', '=SYD(30000,7500,10,1)', '=DB(1000000,100000,6,1,7)', '=DB(1000000,100000,6,3)', '=DDB(2400,300,10,1)', '=DDB(2400,300,120,1)', '=VDB(2400,300,120,6,18)', '=EFFECT(0.0525,4)', '=NOMINAL(0.053543,4)', '=RRI(96,10000,11000)', '=PDURATION(0.025,2000,2200)', '=FVSCHEDULE(1,{0.09,0.11,0.1})', '=DOLLARDE(1.02,16)', '=DOLLARFR(1.125,16)',
        '=DISC(DATE(2025,1,1),DATE(2025,7,1),97.975,100,1)', '=PRICEDISC(DATE(2025,2,16),DATE(2025,3,1),0.0525,100,2)', '=YIELDDISC(DATE(2025,2,16),DATE(2025,3,1),99.795,100,2)', '=INTRATE(DATE(2025,2,15),DATE(2025,5,15),1000000,1014420,2)', '=RECEIVED(DATE(2025,2,15),DATE(2025,5,15),1000000,0.0575,2)', '=ACCRINTM(DATE(2025,4,1),DATE(2025,6,15),0.1,1000,3)', '=TBILLEQ(DATE(2025,3,31),DATE(2025,6,1),0.0914)', '=TBILLPRICE(DATE(2025,3,31),DATE(2025,6,1),0.09)', '=TBILLYIELD(DATE(2025,3,31),DATE(2025,6,1),98.45)',
        '=PRICE(DATE(2025,2,15),DATE(2034,11,15),0.0575,0.065,100,2,0)', '=YIELD(DATE(2025,2,15),DATE(2034,11,15),0.0575,95.04287,100,2,0)', '=DURATION(DATE(2025,7,1),DATE(2048,1,1),0.08,0.09,2,1)', '=MDURATION(DATE(2025,1,1),DATE(2033,1,1),0.08,0.09,2,1)', '=COUPNUM(DATE(2025,1,25),DATE(2025,11,15),2,1)', '=COUPPCD(DATE(2025,1,25),DATE(2025,11,15),2,1)', '=COUPNCD(DATE(2025,1,25),DATE(2025,11,15),2,1)', '=COUPDAYS(DATE(2025,1,25),DATE(2025,11,15),2,1)'

    $list = @()
    foreach ($x in 'Dane!A1', 'Dane!E2', 'Dane!H2', 'Dane!K2', 'Dane!K8', '1/0', 'NA()') {
        foreach ($fn in 'ISBLANK', 'ISNUMBER', 'ISTEXT', 'ISNONTEXT', 'ISLOGICAL', 'ISERROR', 'ISERR', 'ISNA', 'TYPE') { $list += "=$fn($x)" }
    }
    $list += '=ISEVEN(4)', '=ISODD(-3)', '=ISEVEN("a")', '=ISREF(Dane!A1)', '=ISREF("A1")', '=ISFORMULA(Dane!A1)', '=N(Dane!E2)', '=NA()', '=ERROR.TYPE(1/0)', '=ERROR.TYPE(NA())', '=ERROR.TYPE(1)', '=SHEET()', '=SHEETS()', '=SHEET(''Arkusz 2''!A1)', '=CELL("address",Dane!C3)', '=CELL("row",Dane!C3)', '=CELL("col",Dane!C3)', '=CELL("contents",Dane!C3)', '=CELL("type",Dane!C3)', '=TYPE({1,2})', '=TYPE("a")', '=TYPE(TRUE)'
    $categories['Informacje'] = $list

    $categories['Inżynierskie'] = '=BIN2DEC("1010")', '=BIN2DEC("1111111111")', '=BIN2HEX("11111011",4)', '=BIN2OCT("1001",3)', '=DEC2BIN(9,4)', '=DEC2BIN(-100)', '=DEC2BIN(1000)', '=DEC2HEX(255,4)', '=DEC2HEX(-54)', '=DEC2OCT(58,3)', '=HEX2DEC("A5")', '=HEX2DEC("FFFFFFFF5B")', '=HEX2BIN("F",8)', '=HEX2OCT("3B4E")', '=OCT2DEC("54")', '=OCT2BIN("3",3)', '=OCT2HEX("100",4)', '=BITAND(13,25)', '=BITOR(23,10)', '=BITXOR(5,3)', '=BITLSHIFT(4,2)', '=BITRSHIFT(13,2)', '=DELTA(5,4)', '=DELTA(5,5)', '=GESTEP(5,4)', '=ERF(1)', '=ERF(0,1.5)', '=ERFC(1)', '=ERF.PRECISE(0.745)',
        '=COMPLEX(3,4)', '=COMPLEX(0,1,"j")', '=IMABS("5+12i")', '=IMAGINARY("3+4i")', '=IMREAL("6-9i")', '=IMARGUMENT("3+4i")', '=IMCONJUGATE("3+4i")', '=IMSUM("3+4i","5-3i")', '=IMSUB("13+4i","5+3i")', '=IMPRODUCT("3+4i","5-3i")', '=IMDIV("-238+240i","10+24i")', '=IMSQRT("1+i")', '=IMPOWER("2+3i",3)', '=IMEXP("1+i")', '=IMLN("3+4i")',
        '=CONVERT(1,"lbm","kg")', '=CONVERT(68,"F","C")', '=CONVERT(2.5,"ft","m")', '=CONVERT(1,"mi","km")', '=CONVERT(1024,"byte","kibyte")', '=CONVERT(1,"day","mn")', '=CONVERT(5,"km","lbm")', '=BESSELJ(1.9,2)', '=BESSELY(2.5,1)', '=BESSELI(1.5,1)', '=BESSELK(1.5,1)'

    $list = @()
    foreach ($fn in 'DSUM', 'DAVERAGE', 'DCOUNT', 'DCOUNTA', 'DMAX', 'DMIN', 'DPRODUCT', 'DSTDEV', 'DSTDEVP', 'DVAR', 'DVARP') {
        $list += "=$fn(Dane!A1:L41,""Ilość"",Dane!N1:P3)", "=$fn(Dane!A1:L41,6,Dane!N1:N2)"
    }
    $list += '=DGET(Dane!A1:L41,"Osoba",Dane!N1:P3)', '=DSUM(Dane!A1:L41,"Cena",Dane!P1:P3)'
    $categories['Bazy danych'] = $list

    $list = @()
    foreach ($k in 1..11) { $list += "=SUBTOTAL($k,Dane!E2:E41)", "=SUBTOTAL($(100 + $k),Dane!F2:F41)" }
    foreach ($k in 1..13) { $list += "=AGGREGATE($k,6,Dane!E2:E41,1)" }
    foreach ($k in 14..19) { $list += "=AGGREGATE($k,6,Dane!E2:E41,$(if ($k -le 15) { '2' } else { '0.25' }))" }
    $list += '=AGGREGATE(9,0,Dane!E2:E10)', '=AGGREGATE(1,6,Dane!K2:K10)', '=AGGREGATE(14,6,Dane!E2:E41/(Dane!E2:E41>50),1)'
    $categories['Sumy częściowe'] = $list

    $categories['Operatory i błędy'] = '=1+2*3', '=(1+2)*3', '=10/4', '=1/0', '=0/0', '=2^0.5', '=(-8)^(1/3)', '=50%', '=50%*200', '=-(-3)', '=+"5"', '="5"+3', '="5"*"2"', '="a"+1', '=TRUE+1', '=--TRUE', '="1 234,5"+0', '="12%"*100', '="2026-01-01"+1', '="1:30"*24', '=""+1', '=Dane!K8+1', '=Dane!K8&"x"', '=1=1.0000000000000001', '=0.1+0.2', '=0.1+0.2=0.3', '=(0.1+0.2)-0.3', '=1E+307*100', '=1E-307/1E10', '=1234567890123456', '=100000*100000000000', '=1/3*3', '=2>1', '="b">"a"', '=TRUE>100', '="1">1', '=1<>2', '="ą"<"b"', '="ż">"z"', '=Dane!E2:E5*2', '={1,2,3}*{10;20}', '=SUM({1,2,3}*{4,5,6})', '=MAX(Dane!E2:E41*Dane!F2:F41)', '=SUM(IF(Dane!E2:E41>50,Dane!F2:F41))', '=AVERAGE(IF(Dane!B2:B41="Północ",Dane!E2:E41))', '=SUM(LEN(Dane!C2:C41))', '=INDEX(Dane!C2:C41,MATCH(MAX(Dane!E2:E41),Dane!E2:E41,0))', '=@Dane!E2:E41', '=#REF!', '=#N/A', '=SUM(1,#DIV/0!)', '=NIEMA_NAZWY+1', '=NIEMA(1)', '=SUM(Dane!E2:E3 Dane!F5:F6)'

    $errors = @()
    foreach ($name in @($categories.Keys)) {
        $sheet = Add-Sheet $b $name
        Set-ColumnWidths $sheet @(62, 24, 14, 14, 14, 14, 14, 14)
        $sheet.Range('A1').Value2 = 'formuła'
        $sheet.Range('B1').Value2 = 'wynik'
        $sheet.Range('A1:B1').Font.Bold = $true
        $row = 1
        foreach ($formula in $categories[$name]) {
            $row++
            $sheet.Cells.Item($row, 1).Value2 = "'$formula"
            $cell = $sheet.Cells.Item($row, 2)
            try { $cell.Formula2 = [string]$formula }
            catch { $errors += "$name : $formula"; $cell.Value2 = 'odrzucona przez Excela'; continue }
            # A spilled result gets room below, so that it does not end in #SPILL!.
            if ($cell.HasSpill) { $row += $cell.SpillingToRange.Rows.Count - 1 }
        }
    }
    # Classic array formulas, entered with Ctrl+Shift+Enter.
    $arrays = Add-Sheet $b 'Tablicowe CSE'
    Set-ColumnWidths $arrays @(14, 14, 14, 14, 14, 14)
    Set-En $arrays.Range('A1:A5') 'FormulaArray' '=Dane!E2:E6*Dane!F2:F6'
    Set-En $arrays.Range('C1') 'FormulaArray' '=SUM(Dane!E2:E41*(Dane!B2:B41="Zachód"))'
    Set-En $arrays.Range('D1:E3') 'FormulaArray' '={1,2;3,4;5,6}*10'
    Set-En $arrays.Range('A7:C9') 'FormulaArray' '=TRANSPOSE(Dane!A2:C4)'
    Set-En $arrays.Range('E7:F9') 'FormulaArray' '={1,2}'
    foreach ($e in $errors) { Write-Host "  rejected: $e" }
} }
