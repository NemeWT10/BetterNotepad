using System.Buffers;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>
/// Reads Rich Text Format (up to 1.9.1, as Word, WordPad, LibreOffice and others write it) into a docx. Every group inherits a state and
/// gives it back; some words send the text of their group somewhere else (<see cref="RtfDest"/>). This part walks through the file, the others
/// say where things go and put the docx together. Embedded objects are never touched: the picture beside them is shown.
/// </summary>
internal sealed partial class RtfReader
{
    /// <summary>Deeper than any real file.</summary>
    private const int MaxDepth = 4000;

    private readonly RtfScanner _scan;
    private readonly Stack<(RtfState State, Action<RtfState>? End)> _stack = new();
    private readonly ArrayBufferWriter<byte> _bytes = new();
    private RtfState _s;
    private Action<RtfState>? _end;
    private int _skip;
    private char _high;

    public RtfTables Tables { get; } = new();

    public RtfStore Store { get; } = new();

    public RtfChars Chars { get; }

    public RtfParas Paras { get; }

    public RtfStyles Styles { get; }

    public RtfLists Lists { get; }

    /// <summary>The row being described.</summary>
    public RtfRow? Row { get; set; }

    private RtfReader(ReadOnlyMemory<byte> file)
    {
        _scan = new RtfScanner(file);
        Chars = new RtfChars(Tables, Store);
        Paras = new RtfParas(Tables, Store);
        Styles = new RtfStyles(Tables);
        Lists = new RtfLists(Chars, Paras, Tables, Styles);
        _section = _pages.New();
        _body = new RtfStory(this, Main, RtfStoryKind.Body);
        _s = new RtfState { Dest = _body };
    }

    /// <exception cref="InvalidDataException">Not RTF at all.</exception>
    public static ForeignResult Convert(byte[] file)
    {
        ReadOnlySpan<byte> start = file;
        if (start.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF])) start = start[3..];
        if (!start.TrimStart(" \t\r\n"u8).StartsWith(@"{\rt"u8)) throw new ForeignException(ForeignProblem.Unsupported, "This is not Rich Text Format.");
        var r = new RtfReader(file.AsMemory(file.Length - start.Length));
        r.Read();
        return new ForeignResult(r.Finish(), [.. r._losses.Select(static l => new ForeignLoss(l.Key, l.Value))]);
    }

    // ───────────── the walk ─────────────

    private void Read()
    {
        while (true)
        {
            switch (_scan.Next())
            {
                case RtfToken.End:
                    Flush();
                    while (_stack.Count > 0) CloseGroup();
                    return;
                case RtfToken.Open:
                    Flush();
                    _skip = 0;
                    OpenGroup();
                    break;
                case RtfToken.Close:
                    Flush();
                    _skip = 0;
                    if (_stack.Count == 1)
                    {
                        // the state at the end is the one a last paragraph without its mark has; what follows is not part of the document
                        _stack.Pop();
                        return;
                    }
                    if (_stack.Count > 0) CloseGroup();
                    break;
                case RtfToken.Hex:
                    if (_skip > 0) _skip--;
                    else if (!_s.Dest.Raw) Byte(_scan.Byte);
                    break;
                case RtfToken.Text: Text(_scan.Bytes.Span); break;
                case RtfToken.Binary:
                    Flush();
                    if (_skip > 0) _skip--;
                    else _s.Dest.Binary(_scan.Bytes);
                    break;
                case RtfToken.Symbol: Symbol((char)_scan.Byte); break;
                case RtfToken.Word: Word(); break;
            }
        }
    }

    private void OpenGroup()
    {
        if (_stack.Count >= MaxDepth) throw new InvalidDataException("Groups are nested too deep.");
        _stack.Push((_s, _end));
        _s = _s.Clone();
        _end = null;
        // the styles have no word of their own at their start
        if (_s.Dest is RtfStyles.Sheet sheet) Go(sheet.Open(_s));
    }

    private void CloseGroup()
    {
        var (inner, end) = (_s, _end);
        // the end of a group works in the state inside it, what it adds goes to the outside
        end?.Invoke(inner);
        (_s, _end) = _stack.Pop();
    }

    /// <summary>The group goes somewhere else from here on.</summary>
    /// <param name="end">At the end of the group; without it a destination made for the group is closed.</param>
    private void Go(RtfDest dest, Action<RtfState>? end = null)
    {
        // a second one in the same group: the first is over
        _end?.Invoke(_s);
        _s.Dest = dest;
        _end = end ?? dest.Close;
    }

    /// <summary>The state outside of the current group.</summary>
    private RtfState Outside => _stack.Peek().State;

    private void Text(ReadOnlySpan<byte> bytes)
    {
        if (_skip > 0)
        {
            var n = Math.Min(_skip, bytes.Length);
            _skip -= n;
            bytes = bytes[n..];
        }
        if (bytes.IsEmpty) return;
        if (_s.Dest.Raw) _s.Dest.Bytes(bytes);
        else _bytes.Write(bytes);
    }

    private void Byte(byte b)
    {
        _bytes.GetSpan(1)[0] = b;
        _bytes.Advance(1);
    }

    /// <summary>Bytes collected so far become letters: only together, as a letter may take two of them.</summary>
    private void Flush()
    {
        if (_bytes.WrittenCount == 0) return;
        var font = _s.TextFont >= 0 ? _s.TextFont : Tables.DefaultFont;
        var bytes = _bytes.WrittenSpan;
        var text = !bytes.ContainsAnyExceptInRange((byte)0x20, (byte)0x7E) ? Encoding.ASCII.GetString(bytes) : (Tables.IsSymbol(font) ? Encoding.Latin1 : Tables.EncodingOf(font)).GetString(bytes);
        _bytes.ResetWrittenCount();
        _s.Dest.Text(_s, text);
    }

    private void Symbol(char c)
    {
        if (c == '*')
        {
            _s.Optional = true;
            return;
        }
        if (_skip > 0)
        {
            _skip--;
            return;
        }
        if (c is '\\' or '{' or '}')
        {
            if (!_s.Dest.Raw) Byte((byte)c);
            return;
        }
        Flush();
        var story = _s.Dest as RtfStory;
        switch (c)
        {
            case '~': _s.Dest.Text(_s, "\u00A0"); break;
            case '_' when story is not null: story.Element(_s, "<w:noBreakHyphen/>"); break;
            case '-' when story is not null: story.Element(_s, "<w:softHyphen/>"); break;
            case '\n' when story is not null: story.Paragraph(_s); break;
        }
    }

    private void Word()
    {
        if (_skip > 0)
        {
            _skip--;
            return;
        }
        var word = _scan.Word;
        Flush();
        var optional = _s.Optional;
        _s.Optional = false;
        if (_s.Dest == RtfNothing.I && word != "ud") return;
        if (word == "u")
        {
            // letters for programs that do not know it follow
            _skip = _s.Skip;
            Unicode((char)(_scan.Number & 0xFFFF));
        }
        else if (word == "uc") _s.Skip = Math.Clamp(_scan.Number, 0, 100);
        else if (LetterOf(word) is { } letter) _s.Dest.Text(_s, letter);
        else if (!Destination(word))
        {
            // (styles are optional too, all but the oldest kind)
            if (optional && _s.Dest is not RtfStyles.Entry) Go(RtfNothing.I);
            else _s.Dest.Word(_s, _scan);
        }
    }

    /// <summary>Characters outside the first plane come as two halves.</summary>
    private void Unicode(char c)
    {
        if (char.IsHighSurrogate(c))
        {
            _high = c;
            return;
        }
        var text = !char.IsLowSurrogate(c) ? c.ToString() : _high != 0 ? new string([_high, c]) : "";
        _high = '\0';
        // (small numbers mean something in the texts of lists only)
        if (text.Length > 0 && (c >= ' ' || _s.Dest is not RtfStory)) _s.Dest.Text(_s, text);
    }

    private static string? LetterOf(string word) => word switch
    {
        "emdash" => "—", "endash" => "–", "lquote" => "‘", "rquote" => "’", "ldblquote" => "“", "rdblquote" => "”", "bullet" => "•", "emspace" => "\u2003", "enspace" => "\u2002", "qmspace" => "\u2005",
        "zwj" => "\u200D", "zwnj" => "\u200C", "zwbo" => "\u200B", "zwnbo" => "\u2060", "ltrmark" => "\u200E", "rtlmark" => "\u200F", _ => null,
    };

    // ───────────── formatting ─────────────

    /// <summary>A word that is neither text nor a place to send text to.</summary>
    public void Format(RtfState s, RtfScanner t)
    {
        if (Border(s, t) || Chars.Word(s, t) || Paras.Word(s, t) || (Row ??= new RtfRow(Tables)).Word(s, t)) return;
        if (s.Dest == _body && _section.Word(s, t)) return;
        DocumentWord(t);
    }

    /// <summary>Words that describe the border begun last (\brdrt \brdrs \brdrw10 …).</summary>
    private bool Border(RtfState s, RtfScanner t)
    {
        if (s.BorderPlace == RtfBorderPlace.None || !t.Word.StartsWith("brdr", StringComparison.Ordinal) && t.Word != "brsp") return false;
        var n = t.Number;
        Func<RtfBorder, RtfBorder>? change = t.Word switch
        {
            "brdrw" => b => b with { Width = Math.Clamp(n, 0, 255) }, "brsp" => b => b with { Space = Math.Clamp(n, 0, 620) }, "brdrcf" => b => b with { Color = n }, "brdrsh" => static b => b with { Shadow = true },
            _ when RtfTables.Line(t.Word) is { } line => b => b with { Line = line }, _ => null,
        };
        if (change is null) return false;
        int Kept(int number) => Store.Add(change(number == 0 ? RtfBorder.New : Store.Value<RtfBorder>(number)));
        switch (s.BorderPlace)
        {
            case RtfBorderPlace.Character: s.Set(Ch.Border, Kept(s.C[(int)Ch.Border])); break;
            case RtfBorderPlace.Paragraph:
                foreach (var side in s.BorderSide == 0 ? (ReadOnlySpan<Pa>)[Pa.BorderTop, Pa.BorderLeft, Pa.BorderBottom, Pa.BorderRight] : [(Pa)s.BorderSide]) s.Set(side, Kept(s.P[(int)side]));
                break;
            case RtfBorderPlace.Page: _section.SetBorder(s.BorderSide, change); break;
            default: (Row ??= new RtfRow(Tables)).SetBorder(s.BorderPlace, s.BorderSide, change); break;
        }
        return true;
    }
}
