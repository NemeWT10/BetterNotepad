using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>What the types of text in a shape are.</summary>
internal static class PptTextType
{
    public const int Title = 0, Body = 1, Notes = 2, Other = 4, CenterBody = 5, CenterTitle = 6, HalfBody = 7, QuarterBody = 8;
}

/// <summary>The text of one shape: its letters, the runs of properties over them, fields and links.</summary>
internal sealed class PptTextBox
{
    private const int MaxLetters = 4 << 20;

    private readonly record struct Run(int End, PptProps Props, int Level);

    private readonly List<Run> _paragraphs = [], _letters = [];
    private readonly List<(int End, int Language)> _languages = [];
    private readonly List<PptProps> _added = [];
    private readonly Dictionary<int, (string Type, string Shown)> _fields = [];
    private readonly List<(int From, int To, EscherRecord Action)> _links = [];
    private readonly PptProps[]? _ruler;

    public int Type { get; }

    /// <summary>Paragraphs end with a return; there is none behind the last.</summary>
    public string Text { get; } = "";

    /// <param name="box">The records in the shape, or those of the outline that stand in its place.</param>
    /// <param name="added">What version 2000 added to the runs.</param>
    public PptTextBox(IReadOnlyList<EscherRecord> box, EscherRecord? added)
    {
        Type = PptTextType.Other;
        EscherRecord? action = null;
        foreach (var r in box)
        {
            switch (r.Type)
            {
                case Ppt.TextHeader: Type = r.Int(0); break;
                case Ppt.TextChars: Text = Encoding.Unicode.GetString(r.Data.Span[..Math.Min(r.Data.Length & ~1, MaxLetters)]); break;
                case Ppt.TextBytes: Text = Encoding.Latin1.GetString(r.Data.Span[..Math.Min(r.Data.Length, MaxLetters)]); break;
                case Ppt.TextStyle: Runs(r); break;
                case Ppt.MasterTextStyle: Levels(r); break;
                case Ppt.SpecialInfo: Languages(r); break;
                case Ppt.Ruler: _ruler = PptProps.Ruler(r); break;
                case Ppt.NumberField: _fields[r.Int(0)] = ("slidenum", "‹#›"); break;
                case Ppt.DateField: _fields[r.Int(0)] = PptFields.Date(r.Byte(4)); break;
                case Ppt.GenericDateField or Ppt.RtfDateField: _fields[r.Int(0)] = PptFields.Date(0); break;
                case Ppt.HeaderField: _fields[r.Int(0)] = ("header", ""); break;
                case Ppt.FooterField: _fields[r.Int(0)] = ("footer", ""); break;
                case Ppt.Action: action = r; break;
                case Ppt.LinkRange when action is not null:
                    if (_links.Count < 10_000) _links.Add((r.Int(0), r.Int(4), action));
                    action = null;
                    break;
            }
        }
        if (added is null) return;
        var a = new PptReader(added.Data);
        while (!a.AtEnd && _added.Count < 10_000) _added.Add(PptProps.Added9(ref a));
    }

    public bool IsEmpty => Text.Length == 0;

    private void Runs(EscherRecord r)
    {
        var d = new PptReader(r.Data);
        // the runs also cover a return behind the last paragraph that is not in the text
        for (var at = 0L; at <= Text.Length && !d.AtEnd;)
        {
            at += Math.Max(1, (long)(uint)d.I32());
            var level = d.U16();
            _paragraphs.Add(new((int)Math.Min(at, Text.Length + 1), PptProps.Paragraph(ref d), Math.Min(level, 4)));
        }
        int added = 0;
        for (var at = 0L; at <= Text.Length && !d.AtEnd;)
        {
            at += Math.Max(1, (long)(uint)d.I32());
            var p = PptProps.Characters(ref d);
            // only the lower four bits of the number are there: it never goes back
            if ((added & 15) != p.Added) added += (p.Added - added) & 15;
            p.Added = added;
            _letters.Add(new((int)Math.Min(at, Text.Length + 1), p, 0));
        }
    }

    /// <summary>In a master only the levels of the paragraphs are told.</summary>
    private void Levels(EscherRecord r)
    {
        var d = new PptReader(r.Data);
        for (var at = 0L; at <= Text.Length && !d.AtEnd;)
        {
            at += Math.Max(1, (long)(uint)d.I32());
            _paragraphs.Add(new((int)Math.Min(at, Text.Length + 1), new PptProps(), Math.Min(d.U16(), 4)));
        }
    }

    private void Languages(EscherRecord r)
    {
        var d = new PptReader(r.Data);
        for (var at = 0L; at <= Text.Length && !d.AtEnd;)
        {
            at += Math.Max(1, (long)(uint)d.I32());
            _languages.Add(((int)Math.Min(at, Text.Length + 1), PptProps.Special(ref d)));
        }
    }

    /// <summary>Where the paragraph begins that a letter is in; for animations of single paragraphs.</summary>
    public int ParagraphOf(int letter)
    {
        var n = 0;
        for (var i = 0; i < Math.Min(letter, Text.Length); i++) if (Text[i] == '\r') n++;
        return n;
    }

    /// <summary>The level of every paragraph, from 0.</summary>
    public List<int> ParagraphLevels()
    {
        var levels = new List<int>();
        for (int at = 0, run = 0; at <= Text.Length;)
        {
            while (run < _paragraphs.Count - 1 && _paragraphs[run].End <= at) run++;
            levels.Add(_paragraphs.Count == 0 ? 0 : _paragraphs[run].Level);
            var next = Text.IndexOf('\r', at);
            if (next < 0) break;
            at = next + 1;
        }
        return levels;
    }

    /// <summary>What the first paragraph and its first letters say themselves.</summary>
    public PptLook First(PptPage page) => page.Deck.Looks.All((_letters.Count > 0 ? _letters[0].Props : new PptProps()).Over(_paragraphs.Count > 0 ? _paragraphs[0].Props : null), page);

    /// <summary>The paragraphs as a:p.</summary>
    /// <param name="styles">The five levels of the old format this text stands on.</param>
    /// <param name="inherited">What the new format gives it anyway.</param>
    public string Write(PptPage page, PptProps[] styles, PptLook[] inherited)
    {
        var sb = new StringBuilder();
        int run = 0, letters = 0, language = 0;
        for (var at = 0; ;)
        {
            var end = Text.IndexOf('\r', at);
            if (end < 0) end = Text.Length;
            while (run < _paragraphs.Count - 1 && _paragraphs[run].End <= at) run++;
            while (letters < _letters.Count - 1 && _letters[letters].End <= at) letters++;
            while (language < _languages.Count - 1 && _languages[language].End <= at) language++;
            var own = _paragraphs.Count > 0 ? _paragraphs[run] : new Run(int.MaxValue, new PptProps(), 0);
            var extra = _letters.Count > 0 && _letters[letters].Props.Added < _added.Count ? _added[_letters[letters].Props.Added] : null;
            var paragraph = own.Props.Over(extra).Over(_ruler?[own.Level]).Over(styles[own.Level]);
            var under = inherited[own.Level];
            var (attributes, inside) = page.Deck.Looks.Paragraph(paragraph, page).Without(under).Paragraph();
            if (own.Level > 0) attributes = $" lvl=\"{own.Level.S()}\"" + attributes;
            sb.Append("<a:p>");
            if (attributes.Length + inside.Length > 0) sb.Append($"<a:pPr{attributes}{(inside.Length == 0 ? "/>" : $">{inside}</a:pPr>")}");

            string Props(string name, int place, string link)
            {
                var look = page.Deck.Looks.Characters((_letters.Count > 0 ? _letters[letters].Props : new PptProps()).Over(styles[own.Level]), page).Without(under);
                var (a, e) = look.Characters();
                return $"<a:{name}{page.Deck.Language(_languages.Count > 0 ? _languages[language].Language : 0)}{a}{(e.Length + link.Length == 0 ? "/>" : $">{e}{link}</a:{name}>")}";
            }

            for (var i = at; i < end;)
            {
                while (letters < _letters.Count - 1 && _letters[letters].End <= i) letters++;
                while (language < _languages.Count - 1 && _languages[language].End <= i) language++;
                var to = end;
                if (letters < _letters.Count) to = Math.Min(to, Math.Max(i + 1, _letters[letters].End));
                if (language < _languages.Count) to = Math.Min(to, Math.Max(i + 1, _languages[language].End));
                var link = "";
                foreach (var (from, until, action) in _links)
                {
                    if (from > i) to = Math.Min(to, from);
                    else if (until > i) (to, link) = (Math.Min(to, until), link + page.Deck.Links.Write(action, page, true));
                }
                if (Text[i] == '\v')
                {
                    sb.Append("<a:br>").Append(Props("rPr", i, "")).Append("</a:br>");
                    i++;
                    continue;
                }
                if (_fields.TryGetValue(i, out var field))
                {
                    var props = Props("rPr", i, link);
                    if (field.Type is "header" or "footer") sb.Append($"<a:r>{props}<a:t>{XmlText.Content(field.Type == "footer" ? page.Footer : page.Header)}</a:t></a:r>");
                    else sb.Append($"<a:fld id=\"{PptFields.Id(field.Type)}\" type=\"{field.Type}\">{props}<a:t>{XmlText.Content(field.Type == "slidenum" && page.Number > 0 ? page.Number.S() : field.Shown)}</a:t></a:fld>");
                    i++;
                    continue;
                }
                for (var k = i + 1; k < to; k++)
                    if (Text[k] == '\v' || _fields.ContainsKey(k)) to = k;
                sb.Append("<a:r>").Append(Props("rPr", i, link)).Append("<a:t>").Append(XmlText.Content(Clean(Text.AsSpan(i, to - i)))).Append("</a:t></a:r>");
                i = to;
            }
            if (end == at)
            {
                // an empty paragraph is as high as the letters it would have
                sb.Append(Props("endParaRPr", at, ""));
            }
            sb.Append("</a:p>");
            if (end >= Text.Length) break;
            at = end + 1;
        }
        return sb.ToString();
    }

    public static string Clean(ReadOnlySpan<char> text)
    {
        if (text.IndexOfAnyInRange('\0', '\b') < 0 && text.IndexOfAnyInRange('\n', '\u001F') < 0) return text.ToString();
        var sb = new StringBuilder(text.Length);
        foreach (var c in text) if (c is >= ' ' or '\t') sb.Append(c);
        return sb.ToString();
    }

    /// <summary>Stands for a field in <see cref="Marked"/>.</summary>
    public const char FieldMark = '\uFFFC';

    /// <summary>The text with a mark for every field.</summary>
    public string Marked => _fields.Count == 0 ? Text : string.Concat(Text.Select((c, i) => _fields.ContainsKey(i) ? FieldMark : c));
}

/// <summary>Dates and slide numbers that write themselves.</summary>
internal static class PptFields
{
    /// <summary>The formats of dates in the order of their numbers, as they look in English.</summary>
    private static readonly string[] Formats =
        ["M/d/yyyy", "dddd, MMMM d, yyyy", "d MMMM yyyy", "MMMM d, yyyy", "d-MMM-yy", "MMMM yy", "MMM-yy", "M/d/yyyy h:mm tt", "M/d/yyyy h:mm:ss tt", "H:mm", "H:mm:ss", "h:mm tt", "h:mm:ss tt"];

    public static (string Type, string Shown) Date(int format)
    {
        var n = format >= 0 && format < Formats.Length ? format : 0;
        return ("datetime" + (n + 1).S(), DateTime.Now.ToString(Formats[n], CultureInfo.InvariantCulture));
    }

    /// <summary>Fields of one type may share their id.</summary>
    public static string Id(string type)
    {
        var n = 0u;
        foreach (var c in type) n = n * 31 + c;
        return $"{{{n:X8}-51B2-4B4C-9A6E-2D3C5F7A9B10}}";
    }
}
