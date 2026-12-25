namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>What the next \brdr… words describe.</summary>
internal enum RtfBorderPlace { None, Paragraph, Character, Cell, Row, Page }

/// <summary>What a group inherits and gives back at its end: where text goes and how it looks.</summary>
internal sealed class RtfState
{
    private static readonly int[] PlainChars = MakePlain();
    private static readonly int[] PlainPara = new int[(int)Pa.Count];

    private static int[] MakePlain()
    {
        var c = new int[(int)Ch.Count];
        (c[(int)Ch.Size], c[(int)Ch.SizeCs]) = (24, 24);
        return c;
    }

    public static int[] NoChars => PlainChars;

    public static int[] NoPara => PlainPara;

    private bool _ownChars, _ownPara;

    public required RtfDest Dest;

    /// <summary>\* was read: the next word names a destination that may be left out.</summary>
    public bool Optional;

    public int[] C = PlainChars;
    public int[] P = PlainPara;

    /// <summary>The language \plain gives.</summary>
    public int PlainLanguage, PlainLanguageAsia;

    /// <summary>The font bytes of text are written in.</summary>
    public int TextFont = -1;

    /// <summary>Characters that follow a \u for programs that do not know it.</summary>
    public int Skip = 1;

    public RtfChars.Scope Scope;

    public RtfBorderPlace BorderPlace;
    public int BorderSide;

    public RtfState Clone()
    {
        _ownChars = _ownPara = false;
        var s = (RtfState)MemberwiseClone();
        s.Optional = false;
        return s;
    }

    public void Set(Ch p, int value)
    {
        if (C[(int)p] == value) return;
        if (!_ownChars) C = (int[])C.Clone();
        _ownChars = true;
        C[(int)p] = value;
        Version = ++_versions;
    }

    private static long _versions;

    /// <summary>Changes with every change of <see cref="C"/>.</summary>
    public long Version { get; private set; }

    public void Set(Pa p, int value)
    {
        if (P[(int)p] == value) return;
        if (!_ownPara) P = (int[])P.Clone();
        _ownPara = true;
        P[(int)p] = value;
    }

    public void Plain()
    {
        (C, _ownChars, TextFont, Scope) = (PlainChars, false, -1, RtfChars.Scope.None);
        Version = ++_versions;
        Set(Ch.Language, PlainLanguage);
        Set(Ch.LanguageAsia, PlainLanguageAsia);
    }

    public void Pard() => (P, _ownPara) = (PlainPara, false);

    public void Chars(int[] c) => (C, _ownChars, Version) = (c, false, ++_versions);

    public void StartBorder(RtfBorderPlace place, int side = 0) => (BorderPlace, BorderSide) = (place, side);
}

/// <summary>Where a group's content goes: the text, a table of fonts, a picture… One object may serve several nested groups.</summary>
internal abstract class RtfDest
{
    /// <summary>Bytes are wanted as they are (pictures), not as letters.</summary>
    public virtual bool Raw => false;

    public virtual void Word(RtfState s, BetterNotepad.Office.Rtf.RtfScanner t)
    {
    }

    public virtual void Text(RtfState s, string text)
    {
    }

    public virtual void Bytes(ReadOnlySpan<byte> bytes)
    {
    }

    /// <summary>Bytes counted by \bin.</summary>
    public virtual void Binary(ReadOnlyMemory<byte> bytes)
    {
    }

    /// <summary>The group it was made for ends.</summary>
    /// <param name="s">The state inside, at the end.</param>
    public virtual void Close(RtfState s)
    {
    }
}

/// <summary>Left out.</summary>
internal sealed class RtfNothing : RtfDest
{
    public static readonly RtfNothing I = new();

    public override bool Raw => true;
}

/// <summary>Text for one purpose: a bookmark's name, a title.</summary>
internal sealed class RtfCollect(Action<string, RtfState> done) : RtfDest
{
    private readonly System.Text.StringBuilder _text = new();

    public override void Text(RtfState s, string text) => _text.Append(text);

    public override void Close(RtfState s) => done(_text.ToString(), s);
}
