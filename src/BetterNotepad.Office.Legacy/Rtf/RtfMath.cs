using System.Text;
using BetterNotepad.Office.Rtf;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>An equation: groups named like the elements of Office Math with an m in front ({\mf{\mnum …}{\mden …}} is m:f with m:num and m:den).</summary>
internal sealed class RtfMath : RtfDest
{
    private const string Names = " xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";

    private static readonly HashSet<string> Elements = new(StringComparer.Ordinal)
    {
        "oMathPara", "oMath", "acc", "bar", "box", "borderBox", "d", "eqArr", "f", "func", "groupChr", "limLow", "limUpp", "m", "nary", "phant", "rad", "sPre", "sSub", "sSubSup", "sSup", "r", "e", "sub", "sup", "num", "den", "deg", "lim",
        "fName", "mr", "accPr", "barPr", "boxPr", "borderBoxPr", "dPr", "eqArrPr", "fPr", "funcPr", "groupChrPr", "limLowPr", "limUppPr", "mPr", "naryPr", "phantPr", "radPr", "sPrePr", "sSubPr", "sSubSupPr", "sSupPr", "oMathParaPr", "mcs", "mc",
        "mcPr", "ctrlPr", "argPr",
    };

    private static readonly HashSet<string> Values = new(StringComparer.Ordinal)
    {
        "chr", "pos", "vertJc", "hideTop", "hideBot", "hideLeft", "hideRight", "strikeH", "strikeV", "strikeBLTR", "strikeTLBR", "opEmu", "noBreak", "diff", "brk", "aln", "begChr", "endChr", "sepChr", "grow", "shp", "baseJc", "maxDist", "objDist",
        "rSpRule", "rSp", "type", "limLoc", "subHide", "supHide", "show", "zeroWid", "zeroAsc", "zeroDesc", "transp", "degHide", "alnScr", "plcHide", "cGpRule", "cGp", "cSp", "count", "mcJc", "jc", "argSz", "nor", "lit", "sty", "scr",
    };

    private readonly RtfReader _reader;
    private readonly StringBuilder _sb = new(), _value = new();
    private readonly Stack<(string Name, int Start)> _open = new();
    private readonly List<(string Look, StringBuilder Text)> _runs = [];
    private string _runProps = "";

    public RtfMath(RtfReader reader, string word)
    {
        _reader = reader;
        Start(word[1..]);
    }

    private bool InProperties => _open.TryPeek(out var top) && (top.Name.EndsWith("Pr", StringComparison.Ordinal) || Values.Contains(top.Name));

    /// <summary>A group with the name of an element begins.</summary>
    public bool Open(string word)
    {
        if (word.Length < 2 || word[0] != 'm') return false;
        var name = word[1..];
        if (!Elements.Contains(name) && !(InProperties && Values.Contains(name))) return false;
        Start(name);
        return true;
    }

    private void Start(string name)
    {
        _open.Push((name, _sb.Length));
        if (Values.Contains(name)) _value.Clear();
        else _sb.Append("<m:").Append(name).Append(_open.Count == 1 ? Names : "").Append('>');
        if (name != "r") return;
        _runs.Clear();
        _runProps = "";
    }

    public override void Word(RtfState s, RtfScanner t)
    {
        if (_open.TryPeek(out var top) && top.Name == "r")
        {
            var property = t.Word switch
            {
                "msty" => $"<m:sty m:val=\"{t.Number switch { 0 => "p", 1 => "b", 3 => "bi", _ => "i" }}\"/>",
                "mscr" when t.Number > 0 => $"<m:scr m:val=\"{t.Number switch { 1 => "script", 2 => "fraktur", 3 => "double-struck", 4 => "sans-serif", _ => "monospace" }}\"/>",
                "mnor" => "<m:nor/>", "mlit" => "<m:lit/>", "maln" => "<m:aln/>", "mbrk" => "<m:brk/>", _ => null,
            };
            if (property is not null)
            {
                _runProps += property;
                return;
            }
        }
        _reader.Chars.Word(s, t);
    }

    public override void Text(RtfState s, string text)
    {
        if (!_open.TryPeek(out var top)) return;
        if (Values.Contains(top.Name))
        {
            _value.Append(text);
            return;
        }
        if (top.Name != "r") return;
        var look = _reader.Chars.Xml(s.C, _reader.Styles.Under(s.P[(int)Pa.Style], 0));
        if (_runs.Count > 0 && _runs[^1].Look == look) _runs[^1].Text.Append(text);
        else _runs.Add((look, new StringBuilder(text)));
    }

    /// <summary>The group of the innermost element ends.</summary>
    public void End(RtfState s)
    {
        if (!_open.TryPop(out var top)) return;
        if (Values.Contains(top.Name))
        {
            _sb.Append("<m:").Append(top.Name).Append(" m:val=\"").Append(XmlText.Attr(_value.ToString())).Append("\"/>");
            return;
        }
        if (top.Name == "ctrlPr")
        {
            // how the signs of a structure look: they follow the text around them without it
            _sb.Length = top.Start;
            return;
        }
        if (top.Name == "r")
        {
            _sb.Length = top.Start;
            foreach (var (look, text) in _runs)
                _sb.Append("<m:r>").Append(_runProps.Length > 0 ? "<m:rPr>" + _runProps + "</m:rPr>" : "").Append(look.Length > 0 ? "<w:rPr>" + look + "</w:rPr>" : "").Append("<m:t xml:space=\"preserve\">").Append(XmlText.Content(text.ToString())).Append("</m:t></m:r>");
            _runs.Clear();
            return;
        }
        _sb.Append("</m:").Append(top.Name).Append('>');
    }

    public string ToXml()
    {
        while (_open.Count > 0) End(null!);
        return _sb.ToString();
    }
}
