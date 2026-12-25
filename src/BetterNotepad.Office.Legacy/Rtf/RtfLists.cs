using System.Text;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>
/// Bullets and numbering of both generations: the tables in front of the text (\listtable, \ls) and the description with every
/// paragraph (\pn) of Word up to 95 and WordPad.
/// </summary>
internal sealed class RtfLists(RtfChars chars, RtfParas paras, RtfTables tables, RtfStyles styles)
{
    public sealed class Level
    {
        public int Format, Align, Follow, Start = 1, Style, Picture = -1;
        public bool Legal, NoRestart;
        public string Text = "";
        public int[] C = RtfState.NoChars, P = RtfState.NoPara;
    }

    public sealed class List
    {
        public int Id;
        public bool Simple, Hybrid;
        public readonly List<Level> Levels = [];
    }

    public sealed class Use
    {
        public int List, Number;
        public readonly SortedDictionary<int, (int? Start, Level? Level)> Changes = [];
    }

    private readonly List<List> _lists = [];
    private readonly Dictionary<int, Use> _uses = [];
    private readonly List<(RtfOldList List, int Number)> _old = [];

    public bool Any => _uses.Count + _old.Count > 0;

    /// <summary>There is such a list.</summary>
    public bool Knows(int number) => _uses.TryGetValue(number, out var u) && _lists.Exists(l => l.Id == u.List);

    /// <summary>The formatting a level gives its paragraphs, null when it is not known.</summary>
    public Level? LevelOf(int number, int level) =>
        !_uses.TryGetValue(number, out var u) ? null : u.Changes.TryGetValue(level, out var c) && c.Level is { } own ? own : _lists.Find(l => l.Id == u.List)?.Levels.ElementAtOrDefault(level);

    /// <summary>A number for a new run of paragraphs in an old kind of list.</summary>
    public int AddOld(RtfOldList list)
    {
        var number = 5000 + _old.Count;
        _old.Add((list, number));
        return number;
    }

    // ───────────── writing ─────────────

    /// <param name="bullets">The definitions of picture bullets.</param>
    /// <param name="hasBullet">There is a picture of that number.</param>
    public string ToXml(string bullets, Func<int, bool> hasBullet)
    {
        var all = new StringBuilder();
        var uses = new StringBuilder();
        for (var i = 0; i < _lists.Count; i++)
        {
            var l = _lists[i];
            all.Append($"<w:abstractNum w:abstractNumId=\"{i}\"><w:nsid w:val=\"{l.Id:X8}\"/><w:multiLevelType w:val=\"{(l.Simple ? "singleLevel" : l.Hybrid ? "hybridMultilevel" : "multilevel")}\"/>");
            for (var n = 0; n < l.Levels.Count && n < 9; n++) all.Append(LevelXml(l.Levels[n], n, hasBullet));
            all.Append("</w:abstractNum>");
        }
        foreach (var u in _uses.Values.OrderBy(static u => u.Number))
        {
            var list = _lists.FindIndex(l => l.Id == u.List);
            if (list < 0) continue;
            uses.Append($"<w:num w:numId=\"{u.Number}\"><w:abstractNumId w:val=\"{list}\"/>");
            foreach (var (level, change) in u.Changes)
                uses.Append($"<w:lvlOverride w:ilvl=\"{level}\">{(change.Start is { } start ? $"<w:startOverride w:val=\"{start}\"/>" : "")}{(change.Level is { } own ? LevelXml(own, level, hasBullet) : "")}</w:lvlOverride>");
            uses.Append("</w:num>");
        }
        for (var i = 0; i < _old.Count; i++)
        {
            var id = _lists.Count + i;
            all.Append($"<w:abstractNum w:abstractNumId=\"{id}\"><w:multiLevelType w:val=\"singleLevel\"/>{OldXml(_old[i].List)}</w:abstractNum>");
            uses.Append($"<w:num w:numId=\"{_old[i].Number}\"><w:abstractNumId w:val=\"{id}\"/></w:num>");
        }
        return "<w:numbering " + DocConverter.Names + ">" + bullets + all + uses + "</w:numbering>";
    }

    private string LevelXml(Level l, int number, Func<int, bool> hasBullet)
    {
        var sb = new StringBuilder($"<w:lvl w:ilvl=\"{number}\"><w:start w:val=\"{Math.Max(0, l.Start)}\"/><w:numFmt w:val=\"{DocLook.NumberFormat(l.Format)}\"/>");
        if (l.NoRestart) sb.Append("<w:lvlRestart w:val=\"0\"/>");
        if (l.Style > 0 && styles.IdOf(l.Style) is { } id) sb.Append($"<w:pStyle w:val=\"{id}\"/>");
        if (l.Legal) sb.Append("<w:isLgl/>");
        sb.Append(l.Follow switch { 1 => "<w:suff w:val=\"space\"/>", 2 => "<w:suff w:val=\"nothing\"/>", _ => "" });
        sb.Append($"<w:lvlText w:val=\"{DocLook.Attr(TextOf(l))}\"/>{(l.Picture >= 0 && hasBullet(l.Picture) ? $"<w:lvlPicBulletId w:val=\"{l.Picture}\"/>" : "")}<w:lvlJc w:val=\"{l.Align switch { 1 => "center", 2 => "right", _ => "left" }}\"/>");
        if (paras.Xml(l.P, RtfState.NoPara) is { Length: > 0 } p) sb.Append($"<w:pPr>{p}</w:pPr>");
        if (chars.Xml(l.C, RtfState.NoChars) is { Length: > 0 } r) sb.Append($"<w:rPr>{r}</w:rPr>");
        return sb.Append("</w:lvl>").ToString();
    }

    /// <summary>The first character says how long the text is; characters from 0 to 8 stand for the numbers of levels.</summary>
    private static string TextOf(Level l)
    {
        if (l.Text.Length == 0) return "";
        var text = l.Text.AsSpan(1, Math.Min(l.Text[0], l.Text.Length - 1));
        var sb = new StringBuilder();
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] <= 8 && l.Format != 23) sb.Append('%').Append((char)('1' + text[i]));
            else if (text[i] >= ' ') sb.Append(text[i]);
        }
        return sb.ToString();
    }

    private string OldXml(RtfOldList l)
    {
        var sb = new StringBuilder($"<w:lvl w:ilvl=\"0\"><w:start w:val=\"{Math.Max(0, l.Start)}\"/><w:numFmt w:val=\"{DocLook.NumberFormat(l.Format)}\"/>");
        sb.Append($"<w:lvlText w:val=\"{DocLook.Attr(l.Format == 23 ? l.Before : l.Before + (l.Format == 255 ? "" : "%1") + l.After)}\"/><w:lvlJc w:val=\"{l.Align switch { 1 => "center", 2 => "right", _ => "left" }}\"/>");
        if (l.Font > 0 && tables.FontName(l.Font) is { } font) sb.Append($"<w:rPr><w:rFonts w:ascii=\"{DocLook.Attr(font)}\" w:hAnsi=\"{DocLook.Attr(font)}\"/></w:rPr>");
        return sb.Append("</w:lvl>").ToString();
    }

    // ───────────── reading ─────────────

    /// <summary>{\*\listtable …}: lists and their levels, and {\*\listoverridetable …}: the numbers paragraphs use.</summary>
    public sealed class Table(RtfLists lists) : RtfDest
    {
        private List? _list;
        private Use? _use;
        private Level? _level;
        private int _number;
        private int? _start;
        private bool _own;

        /// <summary>What a word opens inside the table: where the group goes and what happens at its end; null for words that open nothing.</summary>
        public (RtfDest Dest, Action<RtfState>? End)? Open(string word, RtfState s)
        {
            switch (word)
            {
                case "list":
                    var list = _list = new List();
                    return (this, _ =>
                    {
                        lists._lists.Add(list);
                        _list = null;
                    });
                case "listoverride":
                    var use = _use = new Use();
                    _number = 0;
                    return (this, _ =>
                    {
                        if (use.Number > 0) lists._uses[use.Number] = use;
                        _use = null;
                    });
                case "lfolevel" when _use is { } changed:
                    (_start, _own) = (null, false);
                    return (this, _ =>
                    {
                        if (_number < 9) changed.Changes[_number++] = (_own && _level is not null ? null : _start, _own ? _level : null);
                        _level = null;
                    });
                case "listlevel":
                    var level = _level = new Level();
                    s.Plain();
                    s.Pard();
                    var of = _list;
                    return (this, inner =>
                    {
                        (level.C, level.P) = (inner.C, inner.P);
                        of?.Levels.Add(level);
                        if (of is not null) _level = null;
                    });
                case "leveltext" when _level is { } l: return (new RtfCollect((t, _) => l.Text = WithoutEnd(t)), null);
                case "levelnumbers" or "listname" or "liststylename": return (RtfNothing.I, null);
                default: return null;
            }
        }

        // the group ends with a semicolon that is not part of it
        private static string WithoutEnd(string text) => text.EndsWith(';') ? text[..^1] : text;

        public override void Word(RtfState s, RtfScanner t)
        {
            if (_level is { } l) LevelWord(l, s, t);
            else if (_list is { } list)
                switch (t.Word)
                {
                    case "listid": list.Id = t.Number; break;
                    case "listsimple": list.Simple = t.On; break;
                    case "listhybrid": list.Hybrid = true; break;
                }
            else
                switch (t.Word)
                {
                    case "listid" when _use is not null: _use.List = t.Number; break;
                    case "ls" when _use is not null: _use.Number = t.Number; break;
                    case "listoverridestartat": _start ??= 1; break;
                    case "listoverrideformat": _own = true; break;
                    case "levelstartat": _start = t.Number; break;
                }
        }

        private void LevelWord(Level l, RtfState s, RtfScanner t)
        {
            switch (t.Word)
            {
                case "levelnfc" or "levelnfcn": l.Format = t.Number; break;
                case "leveljc" or "leveljcn": l.Align = t.Number; break;
                case "levelfollow": l.Follow = t.Number; break;
                case "levelstartat": l.Start = t.Number; break;
                case "levellegal": l.Legal = t.On; break;
                case "levelnorestart": l.NoRestart = t.On; break;
                case "levelpicture": l.Picture = t.Number; break;
                case "s": l.Style = t.Number + 1; break;
                case "jclisttab" or "levelspace" or "levelindent" or "levelold" or "levelprev" or "levelprevspace" or "leveltemplateid": break;
                default:
                    if (!lists.Paras.Word(s, t)) lists.Chars.Word(s, t);
                    break;
            }
        }
    }

    private RtfParas Paras => paras;

    private RtfChars Chars => chars;
}
