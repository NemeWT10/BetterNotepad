using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Rtf;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>Where the text of groups goes: tables in front of the document, headers, notes, comments, fields, bookmarks, objects.</summary>
internal sealed partial class RtfReader
{
    private static readonly HashSet<string> Skipped = new(StringComparer.Ordinal)
    {
        "nonshppict", "shprslt", "nonesttables", "mmathPict", "mmathPr", "filetbl", "private", "objdata", "objclass", "objname", "objalias", "objsect", "tc", "tcn", "xe", "rxe", "txe", "bxe", "ixe", "comment", "generator", "rsidtbl",
        "latentstyles", "datastore", "xmlnstbl", "wgrffmtfilter", "pgdsctbl", "panose", "fname", "fontemb", "datafield", "ftnsep", "ftnsepc", "ftncn", "aftnsep", "aftnsepc", "aftncn", "oldcprops", "oldpprops", "oldtprops", "oldsprops",
        "pnseclvl", "blipuid", "hsv", "template", "passwordhash", "password", "protusertbl", "userprops", "docvar", "keycode", "colorschememapping", "defchp", "defpap", "factoidname", "htmltag", "mhtmltag",
        "atnparent", "atntime", "atnicn", "fldtype", "pgptbl", "ffname", "ffhelptext", "ffstattext", "ffentrymcr", "ffexitmcr", "ffformat",
    };

    private readonly SortedDictionary<LossKind, int> _losses = [];
    private readonly StringBuilder _footnotes = new(), _endnotes = new(), _comments = new();
    private readonly Dictionary<string, int> _bookmarks = new(StringComparer.Ordinal), _ranges = new(StringComparer.Ordinal);
    private readonly HashSet<int> _commented = [];
    private int _footnoteCount, _endnoteCount, _heads, _id = 1000, _commentIds, _date;
    private string _initials = "", _author = "", _reference = "";

    public int NextId() => ++_id;

    private void Lose(LossKind kind) => _losses[kind] = _losses.GetValueOrDefault(kind) + 1;

    /// <summary>False: the word sends nothing anywhere.</summary>
    private bool Destination(string word)
    {
        if (word == "ud")
        {
            // {\upr {the text}{\*\ud {the same in Unicode}}}: the first is left out, this goes where the whole would
            foreach (var (state, _) in _stack)
            {
                if (state.Dest == RtfNothing.I) continue;
                Go(state.Dest, static _ => { });
                break;
            }
            return true;
        }
        if (Skipped.Contains(word))
        {
            if (word is "objdata") Lose(LossKind.EmbeddedObjects);
            Go(RtfNothing.I);
            return true;
        }
        switch (_s.Dest)
        {
            case RtfLists.Table lists when lists.Open(word, _s) is { } inner:
                Go(inner.Dest, inner.End);
                return true;
            case FontTable fonts when word == "falt":
                Go(new RtfCollect((t, _) => fonts.Other(t)));
                return true;
            case RtfMath math when math.Open(word):
                Go(math, math.End);
                return true;
            case RtfShapeDest shape when InShape(word, shape.Shape): return true;
            case Value value when word == "pict":
                var file = new RtfPicture();
                Go(file, _ =>
                {
                    if (value.Name == "pib") value.Shape.Picture = file;
                    else if (value.Name == "fillBlip") value.Shape.FillPicture = file;
                });
                return true;
            case Bullets when word == "pict":
                var bullet = new RtfPicture();
                _bullets.Add(bullet);
                Go(bullet);
                return true;
            case RtfPicture picture when word == "picprop":
                Go(new RtfShapeDest(picture.Shape));
                return true;
            case RtfOldDrawing drawing when word == "dptxbxtext":
                var box = new RtfStory(this, PartAround(), RtfStoryKind.Box);
                _s.Pard();
                Go(box, s => drawing.Shape.Text = box.Finish(s, out string? _));
                return true;
            case FormField form when word is "ffl" or "ffdeftext":
                Go(word == "ffl" ? new RtfCollect((t, _) => form.Items.Add(t)) : RtfNothing.I);
                return true;
        }
        var story = _s.Dest as RtfStory;
        switch (word)
        {
            case "fonttbl": Go(new FontTable(this)); return true;
            case "colortbl": Go(new ColorTable(Tables)); return true;
            case "stylesheet": Go(new RtfStyles.Sheet(Styles, Chars, Paras)); return true;
            case "listtable" or "listoverridetable": Go(new RtfLists.Table(Lists)); return true;
            case "revtbl": Go(new Authors(Tables)); return true;
            case "info": Go(new Info(this)); return true;
            case "themedata": Go(new ThemeData(this)); return true;
            case "upr": Go(RtfNothing.I); return true;
            case "background":
                var sheet = new RtfShape();
                Go(new RtfShapeDest(sheet), _ => _background = sheet);
                return true;
            case "shppict": return true;
            case "listpicture": Go(new Bullets()); return true;
        }
        return _s.Dest is Holder holder ? InHolder(word, holder) : story is not null && InText(word, story);
    }

    private bool InText(string word, RtfStory story)
    {
        switch (word)
        {
            case "header" or "headerl" or "headerr" or "headerf" or "footer" or "footerl" or "footerr" or "footerf" when story.Kind == RtfStoryKind.Body: Head(word); return true;
            case "field":
                var field = story.StartField();
                Go(new Holder(story, field), s => story.EndField(field, s));
                return true;
            case "object" or "mmath": Go(new Holder(story, null)); return true;
            case "listtext" or "pntext": Go(new RtfCollect(story.Marker)); return true;
            case "pn":
                var outside = Outside;
                Go(new OldList(this, number => outside.Set(Pa.OldList, number)));
                return true;
            case "footnote" when story.Kind == RtfStoryKind.Body: Note(story); return true;
            case "annotation" when story.Kind == RtfStoryKind.Body: Comment(story); return true;
            case "footnote" or "annotation": Go(RtfNothing.I); return true;
            case "atrfstart": Go(new RtfCollect((t, _) => CommentRange(story, t.Trim(), true))); return true;
            case "atrfend": Go(new RtfCollect((t, _) => CommentRange(story, t.Trim(), false))); return true;
            case "atnid": Go(new RtfCollect((t, _) => _initials = t.Trim())); return true;
            case "atnauthor": Go(new RtfCollect((t, _) => _author = t.Trim())); return true;
            case "atnref": Go(new RtfCollect((t, _) => _reference = t.Trim())); return true;
            case "atndate": Go(new RtfCollect((t, _) => _date = int.TryParse(t.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var d) ? d : 0)); return true;
            case "bkmkstart": Go(new RtfCollect((t, _) => StartBookmark(story, t.Trim()))); return true;
            case "bkmkend": Go(new RtfCollect((t, _) => EndBookmark(story, t.Trim()))); return true;
            case "nesttableprops":
                var row = Row;
                Go(story, _ => Row = row);
                return true;
            case "pict":
                var look = Outside;
                var picture = new RtfPicture();
                Go(picture, _ => ShowPicture(story, look, picture));
                return true;
            case "shp" or "shpgrp":
                var around = Outside;
                var shape = new RtfShape { IsGroup = word == "shpgrp" };
                Go(new RtfShapeDest(shape), _ => ShowShape(story, around, shape));
                return true;
            case "do":
                var before = Outside;
                var old = new RtfOldDrawing();
                Go(old, _ => ShowOldDrawing(story, before, old));
                return true;
            case "moMath" or "moMathPara": Equation(word, story); return true;
            case "formfield" when story.OpenField is { } form:
                var data = new FormField();
                Go(data, _ =>
                {
                    form.Shown = data.Shown;
                    Lose(LossKind.FormControls);
                });
                return true;
            default: return false;
        }
    }

    private void Equation(string word, RtfStory story)
    {
        var math = new RtfMath(this, word);
        Go(math, s =>
        {
            math.End(s);
            story.Between(math.ToXml(), content: true);
        });
    }

    /// <summary>Groups inside a field, an object or an equation.</summary>
    private bool InHolder(string word, Holder holder)
    {
        switch (word)
        {
            case "fldinst" when holder.Field is { } f:
                holder.Story.StartCode(f);
                Go(holder.Story, s => holder.Story.EndCode(f, s));
                return true;
            case "fldrslt" or "result":
                Go(holder.Story, static _ => { });
                return true;
            case "moMath" or "moMathPara": Equation(word, holder.Story); return true;
            default: return false;
        }
    }

    /// <summary>A group that has no text of its own, only groups that have: \field, \object, \mmath.</summary>
    private sealed class Holder(RtfStory story, RtfStory.Field? open) : RtfDest
    {
        public RtfStory Story => story;

        public RtfStory.Field? Field => open;

        public override void Word(RtfState s, RtfScanner t)
        {
            if (open is not null && t.Word == "fldlock") open.Locked = true;
        }
    }

    // ───────────── headers, notes, comments ─────────────

    private void Head(string word)
    {
        var name = word.StartsWith("header", StringComparison.Ordinal) ? "header" : "footer";
        var pages = word[name.Length..] switch { "l" => "even", "f" => "first", _ => "default" };
        var part = $"word/{name}{++_heads}.xml";
        var story = new RtfStory(this, part, RtfStoryKind.Head);
        var section = _section;
        Go(story, s =>
        {
            var root = name == "header" ? "hdr" : "ftr";
            _package.SetText(part, Head_ + $"<w:{root} {DocConverter.Names}>{story.Finish(s, out string? _)}</w:{root}>", Type + name + "+xml");
            section.Heads[name + pages] = $"<w:{name}Reference w:type=\"{pages}\" r:id=\"{_package.AddRel(Main, name, part)}\"/>";
        });
    }

    private void Note(RtfStory around)
    {
        var outside = Outside;
        // which of the two kinds it is stands inside: pictures of either are linked from the footnotes, and from the endnotes below
        var story = new RtfStory(this, NotesPart(NextIsEndnote()), RtfStoryKind.Footnote);
        Go(story, s =>
        {
            var text = story.Finish(s, out string? _);
            var end = story.Endnote;
            var id = end ? ++_endnoteCount : ++_footnoteCount;
            (end ? _endnotes : _footnotes).Append(end ? $"<w:endnote w:id=\"{id}\">{text}</w:endnote>" : $"<w:footnote w:id=\"{id}\">{text}</w:footnote>");
            around.NoteReference(outside, end, id);
        });
    }

    private static string NotesPart(bool endnotes) => endnotes ? "word/endnotes.xml" : "word/footnotes.xml";

    /// <summary>\ftnalt comes right behind \footnote.</summary>
    private bool NextIsEndnote() => _scan.StartsWith(@"\ftnalt"u8);

    private int RangeId(string reference)
    {
        if (!_ranges.TryGetValue(reference, out var id)) _ranges[reference] = id = _commentIds++;
        return id;
    }

    private void CommentRange(RtfStory story, string reference, bool start) => story.Between(start ? $"<w:commentRangeStart w:id=\"{RangeId(reference)}\"/>" : $"<w:commentRangeEnd w:id=\"{RangeId(reference)}\"/>");

    private void Comment(RtfStory around)
    {
        var outside = Outside;
        (_reference, _date) = ("", 0);
        var story = new RtfStory(this, "word/comments.xml", RtfStoryKind.Comment);
        Go(story, s =>
        {
            var text = story.Finish(s, out string? _);
            var id = _reference.Length > 0 ? RangeId(_reference) : _commentIds++;
            if (!_commented.Add(id)) return;
            _comments.Append($"<w:comment w:id=\"{id}\" w:author=\"{DocLook.Attr(_author.Length > 0 ? _author : _initials)}\"{(DocStory.Date(_date) is { Length: > 0 } d ? $" w:date=\"{d}\"" : "")} w:initials=\"{DocLook.Attr(_initials)}\">{text}</w:comment>");
            around.Element(outside, $"<w:commentReference w:id=\"{id}\"/>");
            (_author, _initials) = ("", "");
        });
    }

    private void StartBookmark(RtfStory story, string name)
    {
        if (name.Length == 0 || name.Length > 200 || _bookmarks.ContainsKey(name)) return;
        var id = _bookmarks[name] = NextId();
        story.Between($"<w:bookmarkStart w:id=\"{id}\" w:name=\"{DocLook.Attr(name)}\"/>");
    }

    private void EndBookmark(RtfStory story, string name)
    {
        // (kept with its number: a second one of that name is a mistake of the file)
        if (!_bookmarks.TryGetValue(name, out var id) || id < 0) return;
        _bookmarks[name] = -id;
        story.Between($"<w:bookmarkEnd w:id=\"{id}\"/>");
    }

    // ───────────── tables in front of the text ─────────────

    /// <summary>{\fonttbl{\f0\fswiss\fcharset238 Arial CE;}…}, with or without a group for each font.</summary>
    private sealed class FontTable(RtfReader reader) : RtfDest
    {
        private readonly StringBuilder _name = new();
        private int _font;

        public override void Word(RtfState s, RtfScanner t)
        {
            var f = reader.Tables.FontAt(_font);
            switch (t.Word)
            {
                case "f":
                    _name.Clear();
                    // the name is written in the letters of the font itself
                    s.TextFont = _font = t.Number;
                    break;
                case "fcharset": f.Charset = t.Number; break;
                case "cpg": f.Page = t.Number; break;
                case "fprq": f.Pitch = t.Number; break;
                case "froman" or "fswiss" or "fmodern" or "fscript" or "fdecor": f.Family = t.Word is "fdecor" ? "decorative" : t.Word[1..]; break;
            }
        }

        public override void Text(RtfState s, string text)
        {
            foreach (var c in text)
            {
                if (c != ';')
                {
                    _name.Append(c);
                    continue;
                }
                var f = reader.Tables.FontAt(_font);
                f.Name = RtfEncodings.CleanName(_name.ToString(), f.Charset);
                _name.Clear();
            }
        }

        public void Other(string name) => reader.Tables.FontAt(_font).Other = name.Trim().TrimEnd(';');

        public override void Close(RtfState s)
        {
            if (_name.Length > 0) Text(s, ";");
        }
    }

    private sealed class ColorTable(RtfTables tables) : RtfDest
    {
        private int? _red;
        private int _green, _blue, _tint, _shade;
        private string? _theme;

        public override void Word(RtfState s, RtfScanner t)
        {
            switch (t.Word)
            {
                case "red": _red = t.Number; break;
                case "green": (_green, _red) = (t.Number, _red ?? 0); break;
                case "blue": (_blue, _red) = (t.Number, _red ?? 0); break;
                case "ctint": _tint = t.Number; break;
                case "cshade": _shade = t.Number; break;
                default:
                    _theme = t.Word switch
                    {
                        "cmaindarkone" => "dark1", "cmainlightone" => "light1", "cmaindarktwo" => "dark2", "cmainlighttwo" => "light2", "caccentone" => "accent1", "caccenttwo" => "accent2", "caccentthree" => "accent3",
                        "caccentfour" => "accent4", "caccentfive" => "accent5", "caccentsix" => "accent6", "chyperlink" => "hyperlink", "cfollowedhyperlink" => "followedHyperlink", "cbackgroundone" => "background1",
                        "ctextone" => "text1", "cbackgroundtwo" => "background2", "ctexttwo" => "text2", _ => _theme,
                    };
                    break;
            }
        }

        public override void Text(RtfState s, string text)
        {
            foreach (var c in text)
            {
                if (c != ';') continue;
                tables.AddColor(_red, _green, _blue, _theme, _tint, _shade);
                (_red, _green, _blue, _theme, _tint, _shade) = (null, 0, 0, null, 0, 0);
            }
        }
    }

    /// <summary>{\*\revtbl{Unknown;}{Name;}}</summary>
    private sealed class Authors(RtfTables tables) : RtfDest
    {
        private readonly StringBuilder _name = new();

        public override void Text(RtfState s, string text)
        {
            foreach (var c in text)
            {
                if (c != ';')
                {
                    _name.Append(c);
                    continue;
                }
                tables.Authors.Add(_name.ToString().Trim());
                _name.Clear();
            }
        }
    }

    /// <summary>{\*\pn …}: a list as described with a paragraph itself.</summary>
    private sealed class OldList(RtfReader reader, Action<int> done) : RtfDest
    {
        private int _level = 1, _format, _start = 1, _indent, _font, _align;
        private bool _hanging, _none;
        private string _before = "", _after = "";

        public override void Word(RtfState s, RtfScanner t)
        {
            switch (t.Word)
            {
                case "pnlvl": _level = Math.Clamp(t.Number, 1, 9); break;
                case "pnlvlblt": _format = 23; break;
                case "pnlvlcont": _none = true; break;
                case "pncard": _format = 6; break;
                case "pndec": _format = 0; break;
                case "pnucltr": _format = 3; break;
                case "pnucrm": _format = 1; break;
                case "pnlcltr": _format = 4; break;
                case "pnlcrm": _format = 2; break;
                case "pnord": _format = 5; break;
                case "pnordt": _format = 7; break;
                case "pnstart": _start = t.Number; break;
                case "pnindent": _indent = t.Number; break;
                case "pnhang": _hanging = true; break;
                case "pnf": _font = t.Number + 1; break;
                case "pnqc": _align = 1; break;
                case "pnqr": _align = 2; break;
                case "pntxtb": reader.Go(new RtfCollect((x, _) => _before = Letters(x))); break;
                case "pntxta": reader.Go(new RtfCollect((x, _) => _after = Letters(x))); break;
            }
        }

        /// <summary>A bullet of a symbol font is a place in it.</summary>
        private string Letters(string text) => _format == 23 && _font > 0 && reader.Tables.IsSymbol(_font - 1) ? string.Concat(text.Select(static c => c is >= ' ' and < '\u0100' ? (char)(0xF000 + c) : c)) : text;

        public override void Close(RtfState s) => done(_none ? 0 : reader.Store.Add(new RtfOldList(_level, _format, _start, _before, _after, _indent, _hanging, _font, _align)));
    }

    /// <summary>{\*\listpicture …}: pictures levels of lists name by number.</summary>
    private sealed class Bullets : RtfDest;

    /// <summary>{\*\formfield …}: what a form shows is all that is kept of it.</summary>
    private sealed class FormField : RtfDest
    {
        private int _type, _result = 25, _default;

        public List<string> Items { get; } = [];

        public override void Word(RtfState s, RtfScanner t)
        {
            switch (t.Word)
            {
                case "fftype": _type = t.Number; break;
                case "ffres": _result = t.Number; break;
                case "ffdefres": _default = t.Number; break;
            }
        }

        public string? Shown => (_result == 25 ? _default : _result) is var value && _type == 1 ? value != 0 ? "\u2612" : "\u2610" : _type == 2 ? Items.ElementAtOrDefault(value) : null;
    }
}
