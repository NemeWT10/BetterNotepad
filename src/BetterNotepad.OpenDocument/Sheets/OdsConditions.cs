namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>The little language conditions are written in: "cell-content-is-between(1,100)", "duplicate", "&gt;5".</summary>
internal static class OdsConditions
{
    /// <summary>"name(a;b)" taken apart; null when it is something else.</summary>
    public static (string Name, List<string> Arguments)? Call(string s)
    {
        s = s.Trim();
        var open = s.IndexOf('(');
        if (open <= 0 || s[^1] != ')' || s.AsSpan(0, open).IndexOfAnyExceptInRange('-', 'z') >= 0) return null;
        return (s[..open], Split(s[(open + 1)..^1], ";,"));
    }

    /// <summary>Cuts at a separator that stands in no text, bracket or parenthesis.</summary>
    public static List<string> Split(string s, string separators)
    {
        var list = new List<string>();
        int depth = 0, from = 0;
        char quote = '\0';
        for (var i = 0; i < s.Length; i++)
        {
            var c = s[i];
            if (quote != '\0')
            {
                if (c == quote) quote = '\0';
            }
            else if (c is '"' or '\'') quote = c;
            else if (c is '(' or '[' or '{') depth++;
            else if (c is ')' or ']' or '}') depth--;
            else if (depth == 0 && separators.Contains(c))
            {
                list.Add(s[from..i].Trim());
                from = i + 1;
            }
        }
        if (s.Length > 0) list.Add(s[from..].Trim());
        return list;
    }

    private static readonly (string Sign, string Name)[] Signs = [("<=", "lessThanOrEqual"), (">=", "greaterThanOrEqual"), ("!=", "notEqual"), ("<>", "notEqual"), ("<", "lessThan"), (">", "greaterThan"), ("=", "equal")];

    /// <summary>"&gt;=5" → greaterThanOrEqual, "5".</summary>
    public static (string Operator, string Value)? Compare(string s)
    {
        s = s.Trim();
        foreach (var (sign, name) in Signs)
            if (s.StartsWith(sign, StringComparison.Ordinal)) return s.Length > sign.Length ? (name, s[sign.Length..].Trim()) : null;
        return null;
    }

    /// <summary>The mark of the formula language in front: "of:", "oooc:".</summary>
    public static (string Mark, string Text) Mark(string s) => s.StartsWith("of:", StringComparison.Ordinal) ? ("of:", s[3..].TrimStart('=')) : s.StartsWith("oooc:", StringComparison.Ordinal) ? ("oooc:", s[5..].TrimStart('=')) : ("", s);

    /// <summary>A text in quotation marks without them; null for something else.</summary>
    public static string? Literal(string s) => s.Length >= 2 && s[0] == '"' && s[^1] == '"' && !s[1..^1].Replace("\"\"", "").Contains('"') ? s[1..^1].Replace("\"\"", "\"") : null;
}
