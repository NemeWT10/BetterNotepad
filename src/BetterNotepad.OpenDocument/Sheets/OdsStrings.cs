using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>The shared texts of the new workbook.</summary>
internal sealed class OdsStrings
{
    private readonly Dictionary<string, int> _plain = new(StringComparer.Ordinal), _rich = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int>.AlternateLookup<ReadOnlySpan<char>> _look;
    private readonly List<string> _texts = [];
    private readonly Utf8Xml _items = new();
    private const int MaxText = 32767;

    public OdsStrings() => _look = _plain.GetAlternateLookup<ReadOnlySpan<char>>();

    public int Count => _texts.Count;

    public string this[int index] => _texts[index];

    public int Add(ReadOnlySpan<char> text)
    {
        if (text.Length > MaxText) text = text[..MaxText];
        if (_look.TryGetValue(text, out var at)) return at;
        var own = text.ToString();
        _items.Raw(own.Length > 0 && (own[0] is ' ' or '\n' or '\t' || own[^1] is ' ' or '\n' or '\t' || own.Contains('\n')) ? "<si><t xml:space=\"preserve\">"u8 : "<si><t>"u8).Text(own).Raw("</t></si>"u8);
        _texts.Add(own);
        return _plain[own] = _texts.Count - 1;
    }

    public int AddRich(string text, string runs)
    {
        if (runs.Length == 0 || text.Length > MaxText) return Add(text);
        if (_rich.TryGetValue(runs, out var at)) return at;
        _items.Raw("<si>"u8).Raw(runs).Raw("</si>"u8);
        _texts.Add(text);
        return _rich[runs] = _texts.Count - 1;
    }

    public ReadOnlyMemory<byte> ToXml()
    {
        var xml = new Utf8Xml();
        xml.Raw(Utf8Xml.Head).Raw($"<sst xmlns=\"{Namespaces.X}\" uniqueCount=\"{_texts.Count}\">").Raw(_items.Written.Span).Raw("</sst>"u8);
        return xml.Written;
    }
}
