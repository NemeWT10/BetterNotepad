using System.Text;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>Bullets and numbering: the lists of a .doc and the places that use them.</summary>
internal sealed class DocLists
{
    private sealed record Level(int Start, int Format, int Flags, int Follow, int Restart, List<Sprm> Paragraph, List<Sprm> Character, string Text);

    private sealed record List(int Id, bool Simple, int Style, int Kind, Level?[] Levels);

    private readonly DocStyles _styles;
    private readonly List<List> _lists = [];
    private readonly StringBuilder _uses = new();

    /// <summary>Pictures used as bullets, by their place in the hidden bookmark that keeps them.</summary>
    private readonly SortedSet<int> _pictures = [];

    public bool Any => _lists.Count > 0;

    public IReadOnlyCollection<int> Pictures => _pictures;

    public DocLists(DocFile file, DocStyles styles)
    {
        _styles = styles;
        ReadLists(file.Entry(DocFile.Lists), file.EntryAndMore(DocFile.Lists));
        ReadUses(file.Entry(DocFile.ListUses));
    }

    private void ReadLists(ReadOnlyMemory<byte> entry, ReadOnlyMemory<byte> all)
    {
        if (entry.Length < 2) return;
        var count = DocFile.U16(entry.Span, 0);
        // the levels of all lists follow behind the lists themselves
        var at = 2 + count * 28;
        for (var i = 0; i < count && 2 + (i + 1) * 28 <= all.Length; i++)
        {
            var d = all.Span.Slice(2 + i * 28, 28);
            var simple = (d[26] & 1) != 0;
            var levels = new Level?[simple ? 1 : 9];
            for (var n = 0; n < levels.Length; n++) levels[n] = ReadLevel(all, ref at);
            _lists.Add(new List(DocFile.I32(d, 0), simple, DocFile.U16(d, 8), d[26], levels));
            for (var n = 0; n < 9; n++) _levelStyles[(i, n)] = DocFile.U16(d, 8 + n * 2);
        }
    }

    private readonly Dictionary<(int List, int Level), int> _levelStyles = [];

    private static Level? ReadLevel(ReadOnlyMemory<byte> all, ref int at)
    {
        if (at + 28 > all.Length) return null;
        var d = all.Span[at..];
        int characters = d[24], paragraphs = d[25], text = 28 + characters + paragraphs;
        if (text + 2 > d.Length) return null;
        var length = Math.Min(DocFile.U16(d, text), (d.Length - text - 2) / 2);
        var level = new Level(DocFile.I32(d, 0), d[4], d[5], d[15], d[26], Sprm.Read(all.Slice(at + 28, paragraphs)), Sprm.Read(all.Slice(at + 28 + paragraphs, characters)),
            Encoding.Unicode.GetString(d.Slice(text + 2, length * 2)));
        at += text + 2 + length * 2;
        return level;
    }

    private void ReadUses(ReadOnlyMemory<byte> d)
    {
        if (d.Length < 4) return;
        var count = Math.Min(DocFile.I32(d.Span, 0), (d.Length - 4) / 16);
        var at = 4 + count * 16;
        for (var i = 0; i < count; i++)
        {
            var id = DocFile.I32(d.Span, 4 + i * 16);
            var changes = d.Span[4 + i * 16 + 12];
            var list = _lists.FindIndex(l => l.Id == id);
            var inner = new StringBuilder();
            at += 4;
            for (var n = 0; n < changes && at + 8 <= d.Length; n++)
            {
                var start = DocFile.I32(d.Span, at);
                var flags = DocFile.I32(d.Span, at + 4);
                at += 8;
                var number = flags & 15;
                var level = (flags & 0x20) != 0 ? ReadLevel(d, ref at) : null;
                if (number > 8) continue;
                inner.Append($"<w:lvlOverride w:ilvl=\"{number}\">{((flags & 0x10) != 0 && level is null ? $"<w:startOverride w:val=\"{start}\"/>" : "")}{(level is null ? "" : LevelXml(level, number, -1))}</w:lvlOverride>");
            }
            if (list >= 0) _uses.Append($"<w:num w:numId=\"{i + 1}\"><w:abstractNumId w:val=\"{list}\"/>{inner}</w:num>");
        }
    }

    private string LevelXml(Level level, int number, int list)
    {
        var sb = new StringBuilder($"<w:lvl w:ilvl=\"{number}\"><w:start w:val=\"{Math.Max(0, level.Start)}\"/><w:numFmt w:val=\"{DocLook.NumberFormat(level.Format)}\"/>");
        if ((level.Flags & 0x08) != 0) sb.Append($"<w:lvlRestart w:val=\"{level.Restart}\"/>");
        if (_levelStyles.GetValueOrDefault((list, number), 0xFFF) is var style && _styles.IdOf(style, 1) is { } id) sb.Append($"<w:pStyle w:val=\"{id}\"/>");
        if ((level.Flags & 0x04) != 0) sb.Append("<w:isLgl/>");
        sb.Append(level.Follow switch { 1 => "<w:suff w:val=\"space\"/>", 2 => "<w:suff w:val=\"nothing\"/>", _ => "" });
        var text = new StringBuilder();
        // numbers of levels are kept as the characters 0 to 8
        foreach (var c in level.Text) text.Append(c <= 8 && level.Format != 23 ? "%" + (char)('1' + c) : c.ToString());
        sb.Append($"<w:lvlText w:val=\"{DocLook.Attr(text.ToString())}\"/>");
        foreach (var s in level.Character)
        {
            if (s.Code != 0x6887 || level.Character.Find(x => x.Code == 0x4888) is var look && (look.Code == 0 || (look.U16 & 1) == 0)) continue;
            _pictures.Add(s.I32);
            sb.Append($"<w:lvlPicBulletId w:val=\"{s.I32}\"/>");
        }
        sb.Append((level.Flags & 3) switch { 1 => "<w:lvlJc w:val=\"center\"/>", 2 => "<w:lvlJc w:val=\"right\"/>", _ => "<w:lvlJc w:val=\"left\"/>" });
        var p = new PropSet(PropSet.ParagraphOrder);
        DocProps.Paragraph(p, level.Paragraph);
        p.Drop("numPr");
        if (p.ToXml() is { Length: > 0 } paragraph) sb.Append($"<w:pPr>{paragraph}</w:pPr>");
        var r = new PropSet(PropSet.RunOrder);
        DocProps.Characters(r, level.Character, _styles, _ => false);
        if (r.ToXml() is { Length: > 0 } run) sb.Append($"<w:rPr>{run}</w:rPr>");
        return sb.Append("</w:lvl>").ToString();
    }

    /// <param name="picture">Gives the drawing of a picture bullet; null when it cannot be found.</param>
    public string ToXml(Func<int, string?> picture)
    {
        var lists = new StringBuilder();
        for (var i = 0; i < _lists.Count; i++)
        {
            var l = _lists[i];
            lists.Append($"<w:abstractNum w:abstractNumId=\"{i}\"><w:nsid w:val=\"{l.Id:X8}\"/><w:multiLevelType w:val=\"{(l.Simple ? "singleLevel" : (l.Kind & 0x10) != 0 ? "hybridMultilevel" : "multilevel")}\"/>");
            for (var n = 0; n < l.Levels.Length; n++)
                if (l.Levels[n] is { } level) lists.Append(LevelXml(level, n, i));
            lists.Append("</w:abstractNum>");
        }
        var pictures = new StringBuilder();
        var text = lists.ToString();
        foreach (var number in _pictures)
        {
            if (picture(number) is { } xml) pictures.Append($"<w:numPicBullet w:numPicBulletId=\"{number}\">{xml}</w:numPicBullet>");
            else text = text.Replace($"<w:lvlPicBulletId w:val=\"{number}\"/>", "");
        }
        return "<w:numbering " + DocConverter.Names + ">" + pictures + text + _uses + "</w:numbering>";
    }
}
