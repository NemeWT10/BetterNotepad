using System.Xml;
using System.Xml.XPath;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>Why a function is not computed: it asks something outside of the workbook, which this program does not do.</summary>
internal enum Outside : byte
{
    No, Internet, Program, Cube,
    /// <summary>Works only in the Office of a certain language; gives the same error as Excel everywhere else.</summary>
    Language,
}

/// <summary>Ends an evaluation that met such a function: the cell keeps the result it came with.</summary>
internal sealed class NotComputed : Exception;

internal static partial class FunctionLibrary
{
    static partial void RegisterElsewhere()
    {
        void Known(Outside why, string names, int max = 255)
        {
            foreach (var name in names.Split(' ')) Add(new FunctionDef { Name = name, Min = 0, Max = max, Spec = "R", Outside = why, Lazy = (_, _) => throw new NotComputed() });
        }
        void Foreign(string name, int count, CellError result) => Add(new FunctionDef { Name = name, Min = count, Max = count, Outside = Outside.Language, Body = (_, _) => result });

        Known(Outside.Internet, "WEBSERVICE STOCKHISTORY IMAGE TRANSLATE DETECTLANGUAGE COPILOT PY FIELDVALUE");
        Known(Outside.Program, "RTD IMPORTTEXT IMPORTCSV CALL REGISTER.ID");
        Known(Outside.Cube, "CUBEKPIMEMBER CUBEMEMBER CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE");

        // Without Thai or Japanese as an Office language these give nothing but their error.
        foreach (var name in (string[])["THAIDIGIT", "THAINUMSOUND", "THAINUMSTRING", "THAIMONTHOFYEAR", "THAIDAYOFWEEK", "THAIYEAR", "THAISTRINGLENGTH", "ISTHAIDIGIT", "ROUNDBAHTDOWN", "ROUNDBAHTUP"]) Foreign(name, 1, CellError.Value);
        Foreign("NUMBERSTRING", 2, CellError.NA);
        Foreign("DATESTRING", 1, CellError.NA);
        Scalar("BAHTTEXT", 1, 1, (ev, a) => Baht(ev.Num(a, 0)));
        Fn("FILTERXML", 2, 2, "SS", (ev, a) => FilterXml(ev, ev.Str(a, 0), ev.Str(a, 1)));
    }

    /// <summary>The texts of the nodes an XPath expression finds, numbers and dates among them as such.</summary>
    private static Operand FilterXml(Evaluator ev, string xml, string path)
    {
        var found = new List<CellValue>();
        try
        {
            // Nothing outside of the text is ever read.
            using var reader = XmlReader.Create(new StringReader(xml), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            var document = new XPathDocument(reader).CreateNavigator();
            var names = new XmlNamespaceManager(document.NameTable);
            document.MoveToFirstChild();
            foreach (var (prefix, uri) in document.GetNamespacesInScope(XmlNamespaceScope.ExcludeXml)) names.AddNamespace(prefix, uri);
            document.MoveToRoot();
            if (document.Evaluate(path, names) is not XPathNodeIterator nodes) return CellError.Value;
            foreach (XPathNavigator node in nodes)
            {
                ev.Cancel.ThrowIfCancellationRequested();
                var text = node.Value.Trim();
                found.Add(text.Length == 0 ? CellValue.Of(CellError.Value) : ev.TryNumber(text, out var number) ? CellValue.Of(number) : CellValue.Of(text));
            }
        }
        catch (Exception e) when (e is XmlException or XPathException or ArgumentException) { return CellError.Value; }
        if (found.Count == 0) return CellError.Value;
        if (found.Count == 1) return found[0];
        var r = ev.NewArray(found.Count, 1);
        for (var i = 0; i < found.Count; i++) r[i, 0] = found[i];
        return r;
    }

    private static readonly string[] ThaiDigits = ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"], ThaiPlaces = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

    /// <summary>An amount of money in Thai words.</summary>
    private static string Baht(double value)
    {
        var satang = Math.Round(Math.Abs(value) * 100, MidpointRounding.AwayFromZero);
        Args.Require(satang < 1e18);
        long whole = (long)Math.Floor(satang / 100), rest = (long)(satang - whole * 100.0);
        var s = value < 0 ? "ลบ" : "";
        if (whole > 0 || rest == 0) s += Words(whole) + "บาท";
        return s + (rest == 0 ? "ถ้วน" : Words(rest) + "สตางค์");

        static string Words(long n)
        {
            if (n == 0) return ThaiDigits[0];
            var s = "";
            if (n >= 1_000_000) s = Words(n / 1_000_000) + "ล้าน";
            var tail = (int)(n % 1_000_000);
            var digits = tail.ToString(Evaluator.Invariant);
            for (var i = 0; i < digits.Length && tail > 0; i++)
            {
                int d = digits[i] - '0', place = digits.Length - 1 - i;
                if (d == 0) continue;
                s += (place, d) switch { (1, 1) => "", (1, 2) => "ยี่", (0, 1) when n > 1 => "เอ็ด", _ => ThaiDigits[d] } + ThaiPlaces[place];
            }
            return s;
        }
    }
}
