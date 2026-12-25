namespace SlidesCorpus.Xml;

/// <summary>Equations written as PowerPoint writes them: math runs carry DrawingML run properties. "@SZ@" is replaced by the size.</summary>
public static class Omml
{
    public const string Ns = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    private static string RPr(bool italic) => $"<a:rPr lang=\"{Txt.Lang}\" sz=\"@SZ@\" i=\"{(italic ? 1 : 0)}\" dirty=\"0\"><a:latin typeface=\"Cambria Math\" panose=\"02040503050406030204\" pitchFamily=\"18\" charset=\"0\"/></a:rPr>";

    private static string Ctrl => $"<m:ctrlPr>{RPr(true)}</m:ctrlPr>";

    /// <summary>Letters and signs.</summary>
    public static string T(string text) => $"<m:r>{RPr(true)}<m:t>{Xt.Esc(text)}</m:t></m:r>";

    /// <summary>Upright text such as function names.</summary>
    public static string Up(string text) => $"<m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr>{RPr(false)}<m:t>{Xt.Esc(text)}</m:t></m:r>";

    public static string Frac(string num, string den, string type = "") => $"<m:f><m:fPr>{(type.Length > 0 ? $"<m:type m:val=\"{type}\"/>" : "")}{Ctrl}</m:fPr><m:num>{num}</m:num><m:den>{den}</m:den></m:f>";

    public static string Sup(string e, string sup) => $"<m:sSup><m:sSupPr>{Ctrl}</m:sSupPr><m:e>{e}</m:e><m:sup>{sup}</m:sup></m:sSup>";

    public static string Sub(string e, string sub) => $"<m:sSub><m:sSubPr>{Ctrl}</m:sSubPr><m:e>{e}</m:e><m:sub>{sub}</m:sub></m:sSub>";

    public static string SubSup(string e, string sub, string sup) => $"<m:sSubSup><m:sSubSupPr>{Ctrl}</m:sSubSupPr><m:e>{e}</m:e><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup></m:sSubSup>";

    public static string Root(string e, string? degree = null) => $"<m:rad><m:radPr>{(degree is null ? "<m:degHide m:val=\"1\"/>" : "")}{Ctrl}</m:radPr>{(degree is null ? "<m:deg/>" : $"<m:deg>{degree}</m:deg>")}<m:e>{e}</m:e></m:rad>";

    /// <summary>∑, ∫, ∏ with limits; <paramref name="where"/> is undOvr or subSup.</summary>
    public static string Nary(string sign, string sub, string sup, string e, string where = "undOvr") => $"<m:nary><m:naryPr><m:chr m:val=\"{sign}\"/><m:limLoc m:val=\"{where}\"/>{Ctrl}</m:naryPr><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup><m:e>{e}</m:e></m:nary>";

    public static string Paren(string e, string open = "(", string close = ")") => $"<m:d><m:dPr>{(open == "(" && close == ")" ? "" : $"<m:begChr m:val=\"{open}\"/><m:endChr m:val=\"{close}\"/>")}{Ctrl}</m:dPr><m:e>{e}</m:e></m:d>";

    public static string Matrix(params string[][] rows) => $"<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val=\"{rows[0].Length}\"/><m:mcJc m:val=\"center\"/></m:mcPr></m:mc></m:mcs>{Ctrl}</m:mPr>{string.Concat(rows.Select(r => $"<m:mr>{string.Concat(r.Select(c => $"<m:e>{c}</m:e>"))}</m:mr>"))}</m:m>";

    public static string Func(string name, string e) => $"<m:func><m:funcPr>{Ctrl}</m:funcPr><m:fName>{Up(name)}</m:fName><m:e>{e}</m:e></m:func>";

    public static string LimLow(string name, string lim, string e) => $"<m:func><m:funcPr>{Ctrl}</m:funcPr><m:fName><m:limLow><m:limLowPr>{Ctrl}</m:limLowPr><m:e>{Up(name)}</m:e><m:lim>{lim}</m:lim></m:limLow></m:fName><m:e>{e}</m:e></m:func>";

    public static string Accent(string e, string mark = "̂") => $"<m:acc><m:accPr><m:chr m:val=\"{mark}\"/>{Ctrl}</m:accPr><m:e>{e}</m:e></m:acc>";

    public static string Bar(string e) => $"<m:bar><m:barPr><m:pos m:val=\"top\"/>{Ctrl}</m:barPr><m:e>{e}</m:e></m:bar>";

    public static string Lines(params string[] rows) => $"<m:eqArr><m:eqArrPr>{Ctrl}</m:eqArrPr>{string.Concat(rows.Select(r => $"<m:e>{r}</m:e>"))}</m:eqArr>";

    public static string Cases(params string[] rows) => $"<m:d><m:dPr><m:begChr m:val=\"{{\"/><m:endChr m:val=\"\"/>{Ctrl}</m:dPr><m:e>{Lines(rows)}</m:e></m:d>";
}
