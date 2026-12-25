using System.Globalization;
using BetterNotepad.Office;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Word.Editing;

// Character and paragraph formatting, styles.
public sealed partial class DocumentEditor
{
    // ───────────── reading ─────────────

    /// <summary>What the table styles around a paragraph give its text; null outside of tables.</summary>
    public static TableContext? TableContextOf(WordDocument d, StoryId story, BlockPath path)
    {
        if (!path.InTable || d.BlockAt(story, path.Table) is not Table t) return null;
        var props = d.Styles.ResolveTable(t.Props);
        var grid = new TableGrid(t);
        var cell = grid[path.Row, path.Cell];
        var look = props.Look ?? TableLook.None;
        return d.Styles.CellContext(t.Props.Style, StyleSheet.PartsOf(look, StyleSheet.HeadRows(t, look), path.Row, t.Rows.Length, cell.Column, grid.Columns,
            props.RowBandSize ?? 1, props.ColumnBandSize ?? 1));
    }

    /// <summary>Resolves the formatting of the text of one paragraph.</summary>
    private readonly struct Looks(WordDocument d, StoryId story, BlockPath path, ParaProps props)
    {
        private readonly TableContext? _table = TableContextOf(d, story, path);

        public ParaFormat Paragraph => d.Styles.Resolve(props, _table);

        public RunFormat Of(RunProps run) => d.Styles.Resolve(run, Paragraph.StyleId, _table);
    }

    /// <summary>The state of the toolbar for the selection (with nothing selected: for the text typed next).</summary>
    public SelectionFormat GetFormat()
    {
        var d = Document;
        var parts = d.PartsOf(Selection);
        if (parts.Count == 0) parts.Add(new RangePart(Selection.Start.Path, d.ParagraphAt(Selection.Start), Selection.Start.Offset, Selection.Start.Offset, false));
        SelectionFormat? all = null;
        var seen = new HashSet<(RunProps, string?)>();
        foreach (var part in parts)
        {
            var looks = new Looks(d, Selection.Story, part.Path, part.Paragraph.Props);
            var para = looks.Paragraph;
            if (part.From == part.To) Take(looks, para, Selection.IsEmpty ? TypingFormat(Selection.Start) : part.Paragraph.Text.Length == 0 ? part.Paragraph.MarkProps : null, part);
            var at = 0;
            foreach (var r in part.Paragraph.Runs)
            {
                if (r.End > part.From && at < part.To && seen.Add((r.Props, part.Path.InTable ? part.Path.ToString() : para.StyleId))) Take(looks, para, r.Props, part);
                at = r.End;
                if (at >= part.To) break;
            }
        }
        return (all ?? new SelectionFormat { Paragraph = new Looks(d, Selection.Story, parts[0].Path, parts[0].Paragraph.Props).Paragraph }) with { InTable = Selection.Start.Path.InTable,
            Link = LinkAt(Caret) is { } l ? l.Address ?? "#" + l.Bookmark : null };

        void Take(Looks looks, ParaFormat para, RunProps? run, RangePart part)
        {
            if (run is null) return;
            var f = looks.Of(run);
            var one = new SelectionFormat
            {
                Bold = f.Bold, Italic = f.Italic, Strike = f.Strike, DoubleStrike = f.DoubleStrike, Superscript = f.Superscript, Subscript = f.Subscript, SmallCaps = f.SmallCaps, Caps = f.Caps,
                    Hidden = f.Hidden,
                Underline = f.Underline ?? "none", Font = f.Ascii, Size = f.Size, Color = f.Props.Color ?? WColor.Automatic, Highlight = f.Highlight ?? "none", Language = f.Props.Lang,
                    CharacterStyle = run.Style ?? "",
                ParagraphStyle = para.StyleId, Align = para.Align, Paragraph = para, List = para.List,
            };
            if (all is null)
            {
                all = one;
                return;
            }
            all = all with
            {
                Bold = Same(all.Bold, one.Bold), Italic = Same(all.Italic, one.Italic), Strike = Same(all.Strike, one.Strike), DoubleStrike = Same(all.DoubleStrike, one.DoubleStrike),
                Superscript = Same(all.Superscript, one.Superscript), Subscript = Same(all.Subscript, one.Subscript), SmallCaps = Same(all.SmallCaps, one.SmallCaps), Caps = Same(all.Caps, one.Caps),
                Hidden = Same(all.Hidden, one.Hidden), Size = Same(all.Size, one.Size), Color = Same(all.Color, one.Color), Align = Same(all.Align, one.Align),
                Underline = Text(all.Underline, one.Underline), Font = Text(all.Font, one.Font), Highlight = Text(all.Highlight, one.Highlight), Language = Text(all.Language, one.Language),
                CharacterStyle = Text(all.CharacterStyle, one.CharacterStyle), ParagraphStyle = Text(all.ParagraphStyle, one.ParagraphStyle),
            };
        }

        static T? Same<T>(T? a, T? b) where T : struct => a is not null && b is not null && a.Value.Equals(b.Value) ? a : null;
        static string? Text(string? a, string? b) => a == b ? a : null;
    }

    // ───────────── characters ─────────────

    /// <summary>
    /// Changes character formatting of the selection. With nothing selected: of the word around the caret, else of what is typed next.
    /// A value the style already gives is not written into the text.
    /// </summary>
    public void Format(TextFormat change) => ChangeRuns((props, looks) => Formatted(props, looks, change));

    private static RunProps Formatted(RunProps p, Looks looks, TextFormat c)
    {
        if (c.Font is not null)
        {
            p = p with { Fonts = null };
            var f = looks.Of(p);
            if (!f.Ascii.Equals(c.Font, StringComparison.OrdinalIgnoreCase) || !f.HAnsi.Equals(c.Font, StringComparison.OrdinalIgnoreCase)) p = p with { Fonts = WFonts.All(c.Font) };
        }
        if (c.Size is { } size)
        {
            p = p with { Size = null, SizeComplex = null };
            if (looks.Of(p).Size != size) p = p with { Size = (int)Math.Round(size * 2), SizeComplex = (int)Math.Round(size * 2) };
        }
        if (c.Bold is { } b) p = Switch(p with { Bold = null, BoldComplex = null }, b, x => x.Bold, x => x with { Bold = b, BoldComplex = b });
        if (c.Italic is { } i) p = Switch(p with { Italic = null, ItalicComplex = null }, i, x => x.Italic, x => x with { Italic = i, ItalicComplex = i });
        if (c.Strike is { } s)
        {
            if (s) p = p with { DoubleStrike = null };
            p = Switch(p with { Strike = null }, s, x => x.Strike, x => x with { Strike = s });
        }
        if (c.DoubleStrike is { } ds)
        {
            if (ds) p = p with { Strike = null };
            p = Switch(p with { DoubleStrike = null }, ds, x => x.DoubleStrike, x => x with { DoubleStrike = ds });
        }
        if (c.SmallCaps is { } sc)
        {
            if (sc) p = p with { Caps = null };
            p = Switch(p with { SmallCaps = null }, sc, x => x.SmallCaps, x => x with { SmallCaps = sc });
        }
        if (c.Caps is { } ac)
        {
            if (ac) p = p with { SmallCaps = null };
            p = Switch(p with { Caps = null }, ac, x => x.Caps, x => x with { Caps = ac });
        }
        if (c.Hidden is { } h) p = Switch(p with { Hidden = null }, h, x => x.Hidden, x => x with { Hidden = h });
        if (c.Superscript is { } sup) p = Script(p, sup, "superscript", x => x.Superscript);
        if (c.Subscript is { } sub) p = Script(p, sub, "subscript", x => x.Subscript);
        if (c.Underline is not null)
        {
            p = p with { Underline = null, UnderlineColor = c.UnderlineColor ?? (c.Underline == "none" ? null : p.UnderlineColor) };
            if ((looks.Of(p).Underline ?? "none") != c.Underline) p = p with { Underline = c.Underline };
        }
        else if (c.UnderlineColor is not null) p = p with { UnderlineColor = c.UnderlineColor };
        if (c.Color is { } color)
        {
            p = p with { Color = null };
            if ((looks.Of(p).Props.Color ?? WColor.Automatic) != color) p = p with { Color = color };
        }
        if (c.Highlight is not null) p = p with { Highlight = c.Highlight == "none" ? looks.Of(p with { Highlight = null }).Highlight is null ? null : "none" : c.Highlight };
        if (c.Shading is { } shade) p = p with { Shading = shade.Auto ? null : new WShading("clear", WColor.Automatic, shade) };
        if (c.Spacing is { } sp) p = p with { Spacing = sp == 0 && looks.Of(p with { Spacing = null }).Spacing == 0 ? null : (int)Math.Round(sp * 20) };
        if (c.Raise is { } raise) p = p with { Position = raise == 0 && looks.Of(p with { Position = null }).Raise == 0 ? null : (int)Math.Round(raise * 2) };
        if (c.Scale is { } scale) p = p with { Scale = scale == 100 && looks.Of(p with { Scale = null }).Scale == 1 ? null : scale };
        if (c.Language is not null) p = p with { Lang = c.Language };
        return p;

        RunProps Switch(RunProps without, bool on, Func<RunFormat, bool> get, Func<RunProps, RunProps> set) => get(looks.Of(without)) == on ? without : set(without);

        RunProps Script(RunProps q, bool on, string value, Func<RunFormat, bool> get)
        {
            if (!on && !get(looks.Of(q))) return q;
            q = q with { VertAlign = null };
            return get(looks.Of(q)) == on ? q : q with { VertAlign = on ? value : "baseline" };
        }
    }

    /// <summary>Applies a function to the formatting of everything selected (or the word at the caret, or what is typed next).</summary>
    private void ChangeRuns(Func<RunProps, Looks, RunProps> change, EditKind kind = EditKind.Format, bool wholeWord = true)
    {
        var d = Document;
        var story = Selection.Story;
        if (Selection.IsEmpty)
        {
            var at = Caret;
            var p = d.ParagraphAt(at);
            var (start, end) = TextNavigator.WordAt(p.Text, at.Offset);
            var looks = new Looks(d, story, at.Path, p.Props);
            if (wholeWord && _pending is null && start < at.Offset && at.Offset < end)
            {
                Apply(kind, d.WithBlock(story, at.Path, ParaEdit.Format(p, start, end, r => change(r, looks))), Selection);
                return;
            }
            var next = change(TypingFormat(at), looks);
            if (p.Text.Length == 0)
            {
                // an empty paragraph remembers it itself
                if (next != p.MarkProps) Apply(kind, d.WithBlock(story, at.Path, p.With(markProps: next)), Selection);
                return;
            }
            _pending = next;
            Seal();
            if (_group == 0) SelectionChanged?.Invoke();
            return;
        }
        d = Change(d, story, d.PartsOf(Selection), part =>
        {
            var looks = new Looks(Document, story, part.Path, part.Paragraph.Props);
            var p = ParaEdit.Format(part.Paragraph, part.From, part.To, r => change(r, looks));
            if (!part.Mark) return p;
            var mark = change(p.MarkProps, looks);
            return mark == p.MarkProps ? p : p.With(markProps: mark);
        });
        Apply(kind, d, Selection);
    }

    /// <summary>
    /// Replaces the paragraphs of a selection one to one. Those of one container are put in together, so that a change of many
    /// paragraphs does not copy the document as many times.
    /// </summary>
    private static WordDocument Change(WordDocument d, StoryId story, IReadOnlyList<RangePart> parts, Func<RangePart, Paragraph> change)
    {
        foreach (var g in parts.GroupBy(p => p.Path.Container))
        {
            var blocks = d.ContainerArray(story, g.Key);
            int first = g.Min(p => p.Path.Last), last = g.Max(p => p.Path.Last);
            var with = blocks[first..(last + 1)];
            var any = false;
            foreach (var part in g)
            {
                var p = change(part);
                any |= !ReferenceEquals(p, part.Paragraph);
                with[part.Path.Last - first] = p;
            }
            if (any) d = d.Splice(story, g.Key, first, with.Length, with);
        }
        return d;
    }

    /// <summary>Is it on everywhere in the selection? Then the button switches it off, else on (as in Word).</summary>
    private void Toggle(Func<SelectionFormat, bool?> get, Func<bool, TextFormat> set) => Format(set(get(GetFormat()) != true));

    public void ToggleBold() => Toggle(f => f.Bold, on => new TextFormat { Bold = on });
    public void ToggleItalic() => Toggle(f => f.Italic, on => new TextFormat { Italic = on });
    public void ToggleUnderline(string style = "single") => Toggle(f => f.Underline == style, on => new TextFormat { Underline = on ? style : "none" });
    public void ToggleStrike() => Toggle(f => f.Strike, on => new TextFormat { Strike = on });
    public void ToggleSuperscript() => Toggle(f => f.Superscript, on => new TextFormat { Superscript = on });
    public void ToggleSubscript() => Toggle(f => f.Subscript, on => new TextFormat { Subscript = on });

    private static readonly double[] FontSteps = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

    /// <summary>The next size in the list of the size box; below 8 by ones, above 72 by tens.</summary>
    internal static double NextFontSize(double size, bool larger)
    {
        if (larger)
        {
            if (size < 8) return Math.Min(8, Math.Floor(size) + 1);
            foreach (var s in FontSteps)
                if (s > size) return s;
            return Math.Min(1638, Math.Floor(size / 10) * 10 + 10);
        }
        if (size <= 8) return Math.Max(1, Math.Ceiling(size) - 1);
        if (size > 80) return Math.Ceiling(size / 10) * 10 - 10;
        for (var i = FontSteps.Length - 1; i >= 0; i--)
            if (FontSteps[i] < size) return FontSteps[i];
        return 8;
    }

    /// <summary>One step larger; every run from its own size on.</summary>
    public void GrowFont() => ChangeRuns((p, looks) => Formatted(p, looks, new TextFormat { Size = NextFontSize(looks.Of(p).Size, true) }));

    public void ShrinkFont() => ChangeRuns((p, looks) => Formatted(p, looks, new TextFormat { Size = NextFontSize(looks.Of(p).Size, false) }));

    /// <summary>Changes the case of the selected text (or the word at the caret); formatting and objects stay.</summary>
    public void ChangeCase(CaseChange change)
    {
        var d = Document;
        var parts = d.PartsOf(Selection);
        if (Selection.IsEmpty)
        {
            var p = d.ParagraphAt(Caret);
            var (start, end) = TextNavigator.WordAt(p.Text, Caret.Offset);
            if (start == end) return;
            parts = [new RangePart(Caret.Path, p, start, end, false)];
        }
        d = Change(d, Selection.Story, parts, part =>
        {
            var language = new Looks(Document, Selection.Story, part.Path, part.Paragraph.Props).Of(part.Paragraph.PropsAt(part.From)).Props.Lang;
            return ParaEdit.WithSameLengthText(part.Paragraph, Recase(part.Paragraph.Text, part.From, part.To, change, language));
        });
        Apply(EditKind.Format, d, Selection);
    }

    /// <summary>Case rules per character, so that lengths (and all offsets) stay.</summary>
    internal static string Recase(string text, int from, int to, CaseChange change, string? language) => TextNavigator.Recase(text, from, to, (TextCase)change, language);

    /// <summary>
    /// Back to the plain look: direct formatting and character styles go; when whole paragraphs are selected (or only the caret stands
    /// in one) they become the default style too. Links stay links.
    /// </summary>
    public void ClearFormatting()
    {
        var whole = Selection.IsEmpty || Document.PartsOf(Selection).Exists(p => p.IsWhole || p is { From: 0, Paragraph.Text.Length: var n } && p.To == n);
        Group(EditKind.Format, () =>
        {
            ChangeRuns((p, _) => new RunProps { Style = p.Style is not null && Document.Styles.Get(p.Style)?.Name is "Hyperlink" or "footnote reference" or "endnote reference" ? p.Style : null,
                Lang = p.Lang, NoProof = p.NoProof },
                wholeWord: false);
            if (whole) FormatParagraphs(_ => ParaProps.Empty);
        });
    }

    /// <summary>Takes the formatting at the start of the selection; with a whole paragraph selected (or none of it) the paragraph's too.</summary>
    public FormatPainter CopyFormat()
    {
        var part = Document.PartsOf(Selection)[0];
        var run = part.To > part.From ? part.Paragraph.PropsAt(part.From) : TypingFormat(new DocPosition(Selection.Story, part.Path, part.From));
        return new FormatPainter(run, Selection.IsEmpty || part.IsWhole ? part.Paragraph.Props : null);
    }

    public void PasteFormat(FormatPainter painter) => Group(EditKind.Format, () =>
    {
        ChangeRuns((p, _) => painter.Run with { Lang = p.Lang, NoProof = p.NoProof });
        if (painter.Paragraph is { } props) FormatParagraphs(_ => props);
    });

    // ───────────── paragraphs ─────────────

    /// <summary>Changes the properties of every paragraph the selection touches.</summary>
    public void FormatParagraphs(Func<ParaProps, ParaProps> change) => FormatParagraphs(change, EditKind.ParagraphFormat);

    private void FormatParagraphs(Func<ParaProps, ParaProps> change, EditKind kind)
    {
        var d = Change(Document, Selection.Story, Document.PartsOf(Selection), part =>
        {
            var props = change(part.Paragraph.Props);
            return props == part.Paragraph.Props ? part.Paragraph : part.Paragraph.With(props: props);
        });
        Apply(kind, d, Selection);
    }

    /// <summary>Alignment; what the style already says is not written.</summary>
    public void SetAlign(ParaAlign align) => FormatParagraphs(p =>
    {
        var without = p with { Align = null };
        return Document.Styles.Resolve(without).Align == align ? without : p with { Align = align };
    });

    /// <summary>
    /// More or less indent: list items change their level, others move to the next (or previous) default tab stop.
    /// </summary>
    public void ChangeIndent(bool more)
    {
        var tab = Math.Max(1, Document.Settings.DefaultTab);
        if (Document.PartsOf(Selection).TrueForAll(p => Document.Styles.Resolve(p.Paragraph.Props).NumId > 0))
        {
            ChangeListLevel(more ? 1 : -1);
            return;
        }
        FormatParagraphs(p =>
        {
            var now = (int)Math.Round(Document.Styles.Resolve(p).IndentStart * 20);
            var next = more ? (now / tab + 1) * tab : Math.Max(0, (now - 1) / tab * tab);
            return next == now ? p : SetIndent(p, next);
        });
    }

    private ParaProps SetIndent(ParaProps p, int start)
    {
        var without = p with { IndentStart = null, IndentStartChars = null };
        return (int)Math.Round(Document.Styles.Resolve(without).IndentStart * 20) == start ? without : without with { IndentStart = start };
    }

    /// <summary>Lines around the selected paragraphs. <see cref="BorderSides.InsideH"/> = between them; null takes the lines away.</summary>
    public void SetParagraphBorders(BorderSides sides, WBorder? line) => FormatParagraphs(p =>
    {
        var b = p.Borders ?? new WBorders();
        var side = line is null ? null : line with { Space = Math.Max(line.Space, 4) }; // or the line touches the letters
        if (sides.HasFlag(BorderSides.Top)) b = b with { Top = line };
        if (sides.HasFlag(BorderSides.Bottom)) b = b with { Bottom = line };
        if (sides.HasFlag(BorderSides.Left)) b = b with { Left = side };
        if (sides.HasFlag(BorderSides.Right)) b = b with { Right = side };
        if (sides.HasFlag(BorderSides.InsideH)) b = b with { Between = line };
        return p with { Borders = b == new WBorders() ? null : b };
    });

    // ───────────── styles ─────────────

    /// <summary>
    /// Gives the selected paragraphs a paragraph style (their direct formatting goes, a list that is not the style's too), or the
    /// selected text a character style (applied again: taken away).
    /// </summary>
    public void ApplyStyle(string styleId)
    {
        if (Document.Styles.Get(styleId) is not { } style) throw new ArgumentException($"The document has no style {styleId}.");
        switch (style.Kind)
        {
            case StyleKind.Character:
                var plain = style.IsDefault;
                ChangeRuns((p, _) => p with { Style = plain ? null : styleId }, EditKind.Style);
                break;
            case StyleKind.Table: SetTableStyle(styleId); break;
            case StyleKind.Paragraph:
                var id = styleId == Document.Styles.DefaultParagraphStyle ? null : styleId;
                var d = Change(Document, Selection.Story, Document.PartsOf(Selection), part => Styled(part.Paragraph, id));
                Apply(EditKind.Style, d, Selection);
                break;
        }
    }

    /// <summary>
    /// Direct formatting of single words survives a new paragraph style; formatting that covers more than half of the text was meant
    /// for the paragraph and goes (Word's rule).
    /// </summary>
    private static Paragraph Styled(Paragraph p, string? styleId)
    {
        var props = new ParaProps { Style = styleId };
        var most = p.Runs.Select((r, i) => (r.Props, Length: r.End - (i == 0 ? 0 : p.Runs[i - 1].End))).GroupBy(r => r.Props).Select(g => (g.Key, Length: g.Sum(x =>
            x.Length))).OrderByDescending(g => g.Length).FirstOrDefault();
        var dominant = most.Key is not null && most.Length * 2 > p.Text.Length && most.Key.Style is null ? most.Key : null;
        var q = dominant is null ? p : ParaEdit.Format(p, 0, p.Text.Length, r => r == dominant ? new RunProps { Lang = r.Lang, NoProof = r.NoProof } : r);
        return q.With(props: props, markProps: RunProps.Empty);
    }

    /// <summary>The id of a built-in style by its English name ("heading 1", "Caption"), added to the document when it is not there yet.</summary>
    public string EnsureStyle(string builtInName)
    {
        var d = WithBuiltIn(Document, builtInName, out var id);
        Apply(EditKind.Style, d, Selection);
        return id;
    }

    internal static WordDocument WithBuiltIn(WordDocument d, string name, out string id)
    {
        var sheet = BuiltInStyles.Ensure(d.Styles, name, out id);
        return ReferenceEquals(sheet, d.Styles) ? d : d with { Styles = sheet };
    }

    /// <summary>Changes a style or adds a new one (by its id).</summary>
    public void SetStyle(Style style) => Apply(EditKind.Style, Document with { Styles = Document.Styles.With([style with { Raw = null }]) }, Selection);

    /// <summary>Removes a style; text that had it goes back to the default.</summary>
    public void RemoveStyle(string styleId)
    {
        if (Document.Styles.Get(styleId) is not { } style || style.IsDefault) return;
        var d = Document;
        foreach (var s in Document.AllStories())
        {
            var parts = BlockTree.Paragraphs(s.Blocks, BlockPath.Root).Where(x => Uses(x.Paragraph)).Select(x => new RangePart(x.Path, x.Paragraph, 0, x.Paragraph.Text.Length, true)).ToList();
            d = Change(d, s.Id, parts, part =>
            {
                var p = ParaEdit.Format(part.Paragraph, 0, part.To, r => r.Style == styleId ? r with { Style = null } : r);
                return p.With(props: p.Props.Style == styleId ? p.Props with { Style = null } : p.Props, markProps: p.MarkProps.Style == styleId ? p.MarkProps with { Style = null } : p.MarkProps);
            });
        }
        var others = Document.Styles.All.Where(s => s.Id != styleId && (s.BasedOn == styleId || s.Next == styleId || s.Link == styleId))
            .Select(s => s with { BasedOn = s.BasedOn == styleId ? style.BasedOn : s.BasedOn, Next = s.Next == styleId ? null : s.Next, Link = s.Link == styleId ? null : s.Link, Raw = null });
        Apply(EditKind.Style, d with { Styles = Document.Styles.Without([styleId]).With(others) }, Selection);

        bool Uses(Paragraph p) => p.Props.Style == styleId || p.MarkProps.Style == styleId || p.Runs.Any(r => r.Props.Style == styleId);
    }

    /// <summary>A new style looking like the text at the selection (not added yet: hand it to <see cref="SetStyle"/>).</summary>
    public Style StyleFromSelection(string name, StyleKind kind = StyleKind.Paragraph)
    {
        var part = Document.PartsOf(Selection)[0];
        var run = part.To > part.From ? part.Paragraph.PropsAt(part.From) : TypingFormat(new DocPosition(Selection.Story, part.Path, part.From));
        var id = new string([.. name.Where(char.IsAsciiLetterOrDigit)]);
        if (id.Length == 0) id = "Style";
        var free = id;
        for (var i = 1; Document.Styles.Get(free) is not null; i++) free = id + i.ToString(CultureInfo.InvariantCulture);
        var basis = Document.Styles.Resolve(part.Paragraph.Props).StyleId;
        return kind == StyleKind.Character
            ? new Style { Id = free, Kind = kind, Name = name, Run = run with { Style = null, Lang = null, NoProof = null }, BasedOn = run.Style, Custom = true, Quick = true, Priority = 1 }
            : new Style
            {
                Id = free, Kind = StyleKind.Paragraph, Name = name, BasedOn = basis, Para = part.Paragraph.Props with { Style = null, Frame = null, Extra = null }, Run = run with { Style = null,
                    Lang = null, NoProof = null },
                Custom = true, Quick = true, Priority = 1,
            };
    }
}
