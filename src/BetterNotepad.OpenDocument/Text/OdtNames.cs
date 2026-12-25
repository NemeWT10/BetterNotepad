using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Text;

/// <summary>
/// The usual styles under the names the programs give them: Word's own (English in every docx), LibreOffice's, and the translated ones Word writes
/// into an .odt. Headings, a table of contents and notes only work when they are recognized.
/// </summary>
internal static class OdtNames
{
    /// <summary>Word's name, Word's id, LibreOffice's name, further names (what Polish and English versions of Word write).</summary>
    private static readonly (string Word, string Id, string? Libre, string[] Others)[] Paragraphs =
    [
        ("Normal", "Normal", "Standard", ["Normalny"]),
        ("Body Text", "BodyText", "Text body", ["Tekst podstawowy"]),
        ("Title", "Title", "Title", ["Tytuł"]),
        ("Subtitle", "Subtitle", "Subtitle", ["Podtytuł"]),
        ("caption", "Caption", "Caption", ["Legenda"]),
        ("header", "Header", "Header", ["Nagłówek"]),
        ("footer", "Footer", "Footer", ["Stopka"]),
        ("footnote text", "FootnoteText", "Footnote", ["Tekst przypisu dolnego"]),
        ("endnote text", "EndnoteText", "Endnote", ["Tekst przypisu końcowego"]),
        ("annotation text", "CommentText", "Comment", ["Tekst komentarza"]),
        ("TOC Heading", "TOCHeading", "Contents Heading", ["Nagłówek spisu treści"]),
        ("table of figures", "TableofFigures", null, ["Spis ilustracji"]),
        ("List Paragraph", "ListParagraph", null, ["Akapit z listą"]),
        ("List", "List", "List", ["Lista"]),
        ("Quote", "Quote", "Quotations", ["Cytat"]),
        ("Intense Quote", "IntenseQuote", null, ["Cytat intensywny"]),
        ("No Spacing", "NoSpacing", null, ["Bez odstępów"]),
        ("Signature", "Signature", "Signature", ["Podpis"]),
        ("Salutation", "Salutation", "Salutation", ["Zwrot grzecznościowy"]),
        ("envelope address", "EnvelopeAddress", "Addressee", []),
        ("envelope return", "EnvelopeReturn", "Sender", []),
        ("index heading", "IndexHeading", "Index Heading", []),
    ];

    private static readonly (string Word, string Id, string? Libre, string[] Others)[] Characters =
    [
        ("Default Paragraph Font", "DefaultParagraphFont", null, ["Domyślna czcionka akapitu"]),
        ("Hyperlink", "Hyperlink", "Internet link", ["Internet Link", "Hiperłącze"]),
        ("FollowedHyperlink", "FollowedHyperlink", "Visited Internet Link", ["UżyteHiperłącze"]),
        ("footnote reference", "FootnoteReference", "Footnote anchor", ["Footnote Anchor", "Odwołanie przypisu dolnego"]),
        ("endnote reference", "EndnoteReference", "Endnote anchor", ["Endnote Anchor", "Odwołanie przypisu końcowego"]),
        ("annotation reference", "CommentReference", null, ["Odwołanie do komentarza"]),
        ("page number", "PageNumber", "Page Number", ["Numer strony"]),
        ("line number", "LineNumber", "Line numbering", ["Numer wiersza"]),
        ("Placeholder Text", "PlaceholderText", "Placeholder", ["Tekst zastępczy"]),
        ("Strong", "Strong", "Strong Emphasis", ["Pogrubienie"]),
        ("Emphasis", "Emphasis", "Emphasis", ["Uwydatnienie"]),
        ("Subtle Emphasis", "SubtleEmphasis", null, ["Wyróżnienie delikatne"]),
        ("Intense Emphasis", "IntenseEmphasis", null, ["Wyróżnienie intensywne"]),
        ("Book Title", "BookTitle", null, ["Tytuł książki"]),
    ];

    private static readonly Dictionary<string, (string Name, string Id)> ParagraphNames = Index(Paragraphs), CharacterNames = Index(Characters);

    private static readonly Dictionary<string, string> LibreParagraphs = Back(Paragraphs), LibreCharacters = Back(Characters);

    private static Dictionary<string, (string, string)> Index((string Word, string Id, string? Libre, string[] Others)[] list)
    {
        var all = new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase);
        foreach (var (word, id, libre, others) in list)
            foreach (var n in others.Append(word).Append(libre))
                if (n is not null) all.TryAdd(n.Replace(" ", ""), (word, id));
        return all;
    }

    private static Dictionary<string, string> Back((string Word, string Id, string? Libre, string[] Others)[] list) =>
        list.Where(l => l.Libre is not null).ToDictionary(l => l.Word, l => l.Libre!, StringComparer.OrdinalIgnoreCase);

    /// <summary>Styles that come nine or ten times: Word's name, id, LibreOffice's, Word's in Polish.</summary>
    private static readonly (string Word, string Id, string Libre, string Polish, int Shift)[] Numbered =
    [
        ("heading", "Heading", "Heading", "Nagłówek", 0), ("toc", "TOC", "Contents", "Spis treści", 0), ("index", "Index", "Index", "Indeks", 0),
    ];

    /// <summary>Word's name and id of a style of the file; null when it is one of the user's own.</summary>
    public static (string Name, string Id)? Known(string shown, bool character)
    {
        var plain = shown.Replace(" ", "");
        if ((character ? CharacterNames : ParagraphNames).TryGetValue(plain, out var found)) return found;
        if (character) return null;
        foreach (var (word, id, libre, polish, _) in Numbered)
            foreach (var name in new[] { word, libre, polish })
                if (plain.Length == name.Replace(" ", "").Length + 1 && plain.StartsWith(name.Replace(" ", ""), StringComparison.OrdinalIgnoreCase) && plain[^1] is >= '1' and <= '9') return ($"{word} {plain[^1]}", $"{id}{plain[^1]}");
        return null;
    }

    /// <summary>The name LibreOffice knows a style of Word by; the same name when it has none.</summary>
    public static string Libre(string word, bool character)
    {
        if ((character ? LibreCharacters : LibreParagraphs).TryGetValue(word, out var name)) return name;
        if (!character && word.Length > 2 && word[^1] is >= '1' and <= '9' && word[^2] == ' ')
            foreach (var n in Numbered)
                if (word[..^2].Equals(n.Word, StringComparison.OrdinalIgnoreCase)) return $"{n.Libre} {word[^1]}";
        return word;
    }

    /// <summary>An id for a style of Word: letters and digits of its name.</summary>
    public static string MakeId(string name)
    {
        var id = new string([.. name.Where(char.IsLetterOrDigit)]);
        return id.Length == 0 ? "Style" : id;
    }

    /// <summary>A bookmark as Word wants it: letters, digits and underscores, at most 40, not starting with a digit.</summary>
    public static string Bookmark(string name)
    {
        var clean = new string([.. name.Select(c => char.IsLetterOrDigit(c) ? c : '_')]);
        if (clean.Length == 0 || char.IsDigit(clean[0])) clean = "_" + clean;
        return clean.Length <= 40 ? clean : clean[..31] + "_" + (Hash(name) & 0xFFFFFFF).ToString("x7");
    }

    private static uint Hash(string s)
    {
        var h = 2166136261u;
        foreach (var c in s) h = unchecked((h ^ c) * 16777619);
        return h;
    }

    public static string A(string s) => XmlText.Attr(s);
}
