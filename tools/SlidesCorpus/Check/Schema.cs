using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace SlidesCorpus.Check;

/// <summary>Reads the table of allowed children and attributes and compares elements with it.</summary>
public sealed class Schema
{
    private sealed record Kind(string Name, Dictionary<string, (string Type, bool Required)>? Attributes, Regex? Content, Dictionary<string, (char Letter, string Kind)> Children);

    private static readonly Dictionary<string, string> Prefixes = new()
    {
        ["http://schemas.openxmlformats.org/presentationml/2006/main"] = "p", ["http://schemas.openxmlformats.org/drawingml/2006/main"] = "a",
        ["http://schemas.openxmlformats.org/officeDocument/2006/relationships"] = "r", ["http://schemas.openxmlformats.org/drawingml/2006/chart"] = "c",
        ["http://schemas.openxmlformats.org/drawingml/2006/diagram"] = "dgm", ["http://schemas.microsoft.com/office/drawing/2008/diagram"] = "dsp",
        ["http://schemas.openxmlformats.org/officeDocument/2006/math"] = "m", ["http://schemas.openxmlformats.org/markup-compatibility/2006"] = "mc",
        ["http://schemas.microsoft.com/office/powerpoint/2010/main"] = "p14", ["http://schemas.microsoft.com/office/powerpoint/2012/main"] = "p15", ["http://schemas.microsoft.com/office/powerpoint/2015/09/main"] = "p159",
        ["http://schemas.microsoft.com/office/powerpoint/2018/8/main"] = "p188", ["http://schemas.microsoft.com/office/drawing/2010/main"] = "a14", ["http://schemas.microsoft.com/office/drawing/2014/main"] = "a16",
        ["http://schemas.microsoft.com/office/drawing/2016/SVG/main"] = "asvg", ["http://schemas.microsoft.com/office/drawing/2007/8/2/chart"] = "c14",
        ["http://schemas.microsoft.com/office/drawing/2013/main/command"] = "ac", ["http://schemas.microsoft.com/office/powerpoint/2013/main/command"] = "pc",
    };

    private readonly Dictionary<string, Kind> _kinds = [];
    private readonly HashSet<string> _unknown = [];

    public Schema()
    {
        using var reader = new StreamReader(typeof(Schema).Assembly.GetManifestResourceStream("Schema.txt")!);
        var groups = new Dictionary<string, string>();
        while (reader.ReadLine() is { } line)
        {
            if (line.Length == 0 || line[0] == '#') continue;
            if (line[0] == '@') { var cut = line.IndexOf('='); groups[line[..cut].Trim()] = line[(cut + 1)..].Trim(); continue; }
            var columns = line.Split('|', 3);
            var name = columns[0].Trim();
            var attributes = columns[1].Trim() == "*" ? null : columns[1].Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(a =>
            {
                // The kind follows the last colon, except inside braces; the name itself may have a prefix.
                var brace = a.IndexOf('{');
                var at = brace > 0 ? brace - 1 : a.LastIndexOf(':');
                var n = a[..at];
                return (Name: n.TrimEnd('!'), Type: a[(at + 1)..], Required: n.EndsWith('!'));
            }).ToDictionary(a => a.Name, a => (a.Type, a.Required));
            _kinds.Add(name, Content(name, attributes, columns.Length > 2 ? columns[2].Trim() : "", groups));
        }
        // A kind named by mistake would make the check blind.
        var lost = _kinds.Values.SelectMany(k => k.Children.Where(c => c.Value.Kind != "any" && !_kinds.ContainsKey(c.Value.Kind)).Select(c => $"{k.Name} → {c.Value.Kind}")).ToArray();
        if (lost.Length > 0) throw new InvalidOperationException($"Schema.txt names unknown kinds: {string.Join(", ", lost)}.");
    }

    private static Kind Content(string name, Dictionary<string, (string, bool)>? attributes, string text, Dictionary<string, string> groups)
    {
        var children = new Dictionary<string, (char, string)>();
        if (text == "any") return new Kind(name, attributes, null, children);
        foreach (var (g, body) in groups) text = Regex.Replace(text, Regex.Escape(g) + @"(?=[?*+\s]|$)", body);
        var sb = new StringBuilder("^");
        foreach (var token in text.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (token[0] is '(' or ')' or '|') { sb.Append(token == "(" ? "(?:" : token); continue; }
            var end = token.Length;
            while (token[end - 1] is '?' or '*' or '+') end--;
            var parts = token[..end].Split('=');
            var kind = parts.Length > 1 ? parts[1] : parts[0];
            if (!children.TryGetValue(parts[0], out var known)) children[parts[0]] = known = ((char)(0x4E00 + children.Count), kind);
            else if (known.Item2 != kind) throw new InvalidOperationException($"Schema.txt: {name} gives {parts[0]} two kinds.");
            sb.Append(known.Item1).Append(token[end..]);
        }
        return new Kind(name, attributes, new Regex(sb.Append('$').ToString(), RegexOptions.CultureInvariant), children);
    }

    public static string NameOf(XName name) => name.NamespaceName.Length == 0 ? name.LocalName : (Prefixes.GetValueOrDefault(name.NamespaceName) ?? "?") + ":" + name.LocalName;

    /// <summary>The children a program sees that takes the first choice (or the fallback) of every mc:AlternateContent.</summary>
    public static IEnumerable<XElement> See(XElement parent, bool fallback)
    {
        foreach (var e in parent.Elements())
        {
            if (NameOf(e.Name) != "mc:AlternateContent") { yield return e; continue; }
            var branch = e.Elements().FirstOrDefault(b => b.Name.LocalName == (fallback ? "Fallback" : "Choice"));
            if (branch is null) continue;
            foreach (var inner in See(branch, fallback)) yield return inner;
        }
    }

    public void Check(XElement root, Action<string> report)
    {
        foreach (var fallback in root.Descendants().Any(d => NameOf(d.Name) == "mc:AlternateContent") ? new[] { false, true } : [false])
            Visit(root, NameOf(root.Name), NameOf(root.Name), fallback, report);
    }

    private void Visit(XElement e, string kindName, string path, bool fallback, Action<string> report)
    {
        if (kindName == "any")
        {
            // Unknown ground, but elements inside may be known by name again.
            foreach (var child in See(e, fallback)) Visit(child, _kinds.ContainsKey(NameOf(child.Name)) && NameOf(child.Name).Split(':')[0] is "p14" or "a16" or "asvg" ? NameOf(child.Name) : "any", path + "/" + NameOf(child.Name), fallback, report);
            return;
        }
        if (!_kinds.TryGetValue(kindName, out var kind)) { if (_unknown.Add(kindName)) report($"{path}: not in the table"); return; }
        if (kind.Attributes is { } allowed)
        {
            foreach (var a in e.Attributes())
            {
                if (a.IsNamespaceDeclaration || NameOf(a.Name).StartsWith("mc:", StringComparison.Ordinal)) continue;
                if (!allowed.TryGetValue(NameOf(a.Name), out var rule)) report($"{path}: attribute {NameOf(a.Name)} is not known here");
                else if (!Fits(rule.Type, a.Value)) report($"{path}: {NameOf(a.Name)}=\"{a.Value}\" is not {rule.Type}");
            }
            foreach (var (name, rule) in allowed)
                if (rule.Required && !e.Attributes().Any(a => NameOf(a.Name) == name)) report($"{path}: attribute {name} is missing");
        }
        if (kind.Content is null)
        {
            if (kind.Name == "p:ext" || kind.Name == "a:ext") foreach (var child in See(e, fallback)) Visit(child, _kinds.ContainsKey(NameOf(child.Name)) ? NameOf(child.Name) : "any", path + "/" + NameOf(child.Name), fallback, report);
            return;
        }
        var letters = new StringBuilder();
        var seen = See(e, fallback).ToArray();
        foreach (var child in seen)
        {
            var name = NameOf(child.Name);
            if (kind.Children.TryGetValue(name, out var c) || kind.Children.TryGetValue(name.Split(':')[0] + ":any", out c)) letters.Append(c.Letter);
            else { report($"{path}: {name} may not be here"); letters.Append('?'); }
        }
        var text = letters.ToString();
        if (!text.Contains('?') && !kind.Content.IsMatch(text)) report($"{path}: wrong order or number of children: {string.Join(' ', seen.Select(s => NameOf(s.Name)))}");
        if (!seen.Any() && e.Value.Trim().Length > 0) report($"{path}: text where none belongs");
        for (var i = 0; i < seen.Length; i++)
        {
            var name = NameOf(seen[i].Name);
            if (kind.Children.TryGetValue(name, out var c)) Visit(seen[i], c.Kind, seen.Length > 1 ? $"{path}/{name}[{i}]" : $"{path}/{name}", fallback, report);
        }
    }

    private static bool Fits(string type, string v) => type switch
    {
        "s" => true,
        "b" => v is "0" or "1" or "true" or "false",
        "i" => long.TryParse(v, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var i) && i is >= int.MinValue and <= int.MaxValue,
        "u" => uint.TryParse(v, NumberStyles.None, CultureInfo.InvariantCulture, out _),
        "l" => long.TryParse(v, NumberStyles.None, CultureInfo.InvariantCulture, out var l) && l <= 27273042316900,
        "r" => v.Length > 0,
        "h" => v.Length == 6 && v.All(char.IsAsciiHexDigit),
        "g" => v.Length == 38 && v[0] == '{' && Guid.TryParse(v, out _) && v == v.ToUpperInvariant(),
        ['{', .. var list, '}'] => list.Split(',').Contains(v),
        _ => throw new InvalidOperationException($"Schema.txt: unknown attribute kind {type}."),
    };
}
