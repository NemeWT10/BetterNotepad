using System.Collections.Immutable;

namespace BetterNotepad.Office.Equations;

/// <summary>Where the caret wants to go when it leaves the equation.</summary>
public enum MathExit { Left, Right, Up, Down }

/// <summary>What is selected: a part of one row, or whole lines of the equation.</summary>
public readonly record struct MathSelection(MathPlace Row, int From, int To, int LastLine)
{
    public bool IsEmpty => From == To && !WholeLines;
    public bool WholeLines => LastLine != Row.Line;
}

/// <summary>
/// Editing an equation without any UI: a caret that moves through the structure, typing that is built up the way Word does it
/// ("a/b " becomes a fraction), LaTeX commands, inserting and deleting structures, undo.
/// </summary>
public sealed partial class MathEditor
{
    private readonly record struct State(MathEquation Equation, MathPlace Caret, MathPlace Anchor);

    private readonly Stack<State> _undo = new();
    private readonly Stack<State> _redo = new();
    private bool _typing;
    private MathRunStyle? _nextStyle;

    public MathEditor(MathEquation equation) => Equation = equation;

    public MathEquation Equation { get; private set; }

    public MathPlace Caret { get; private set; } = MathPlace.Start;

    public MathPlace Anchor { get; private set; } = MathPlace.Start;

    /// <summary>The equation is another one now.</summary>
    public event Action? Changed;

    /// <summary>Caret or selection moved (raised after <see cref="Changed"/> too).</summary>
    public event Action? CaretMoved;

    public MathRow CurrentRow => Equation.RowAt(Caret)!;

    public bool HasSelection => !Selection.IsEmpty;

    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;

    /// <summary>The structure the caret is in, null at the top level.</summary>
    public MathStructure? CurrentStructure => Equation.StructureOf(Caret);

    /// <summary>
    /// The selection on the innermost row both ends have in common: when an end is inside a structure the other one is not in,
    /// the whole structure is selected.
    /// </summary>
    public MathSelection Selection
    {
        get
        {
            MathPlace a = Anchor, b = Caret;
            if (a.Line != b.Line)
            {
                int first = Math.Min(a.Line, b.Line), last = Math.Max(a.Line, b.Line);
                return new MathSelection(new MathPlace(first, [], 0), 0, Equation.Lines[first].Length, last);
            }
            var k = 0;
            while (k < a.Steps.Length && k < b.Steps.Length && a.Steps[k] == b.Steps[k]) k++;
            bool inA = k < a.Steps.Length, inB = k < b.Steps.Length;
            int x = inA ? a.Steps[k].Offset : a.Offset, y = inB ? b.Steps[k].Offset : b.Offset;
            var row = new MathPlace(a.Line, a.Steps[..k], 0);
            return new MathSelection(row, Math.Min(x, y), Math.Max(inA ? x + 1 : x, inB ? y + 1 : y), a.Line);
        }
    }

    // ───────────── state ─────────────

    /// <summary>Takes another equation; undo starts anew.</summary>
    public void Load(MathEquation equation)
    {
        Equation = equation;
        _undo.Clear();
        _redo.Clear();
        _typing = false;
        _nextStyle = null;
        Caret = Anchor = MathPlace.Start;
        Changed?.Invoke();
        CaretMoved?.Invoke();
    }

    public void SetCaret(MathPlace place, bool extend = false)
    {
        place = Valid(place);
        _typing = false;
        _nextStyle = null;
        if (place.Equals(Caret) && (extend || Anchor.Equals(Caret))) return;
        Caret = place;
        if (!extend) Anchor = place;
        CaretMoved?.Invoke();
    }

    public void Select(MathPlace anchor, MathPlace caret)
    {
        _typing = false;
        _nextStyle = null;
        Anchor = Valid(anchor);
        Caret = Valid(caret);
        CaretMoved?.Invoke();
    }

    public void SelectAll()
    {
        var last = Equation.Lines.Length - 1;
        Select(MathPlace.Start, new MathPlace(last, [], Equation.Lines[last].Length));
    }

    /// <summary>The nearest place that exists.</summary>
    private MathPlace Valid(MathPlace p)
    {
        var line = Math.Clamp(p.Line, 0, Equation.Lines.Length - 1);
        var good = new MathPlace(line, [], 0);
        var row = Equation.Lines[line];
        if (!p.Steps.IsDefault)
        {
            foreach (var step in p.Steps)
            {
                if (row.StructureAt(step.Offset) is not { } s || step.Slot < 0 || step.Slot >= s.Slots.Length) return good with { Offset = Math.Clamp(step.Offset, 0, row.Length) };
                good = good.Into(step.Offset, step.Slot);
                row = s.Slots[step.Slot];
            }
        }
        var o = Math.Clamp(p.Offset, 0, row.Length);
        if (o > 0 && char.IsLowSurrogate(row.CharAt(o)) && char.IsHighSurrogate(row.CharAt(o - 1))) o--;
        return good with { Offset = o };
    }

    private void Remember()
    {
        _undo.Push(new State(Equation, Caret, Anchor));
        _redo.Clear();
        _typing = false;
        if (_undo.Count <= 2000) return;
        var keep = _undo.Take(1000).Reverse().ToArray();
        _undo.Clear();
        foreach (var s in keep) _undo.Push(s);
    }

    private void Commit(MathEquation equation, MathPlace caret)
    {
        Equation = equation;
        Caret = Anchor = Valid(caret);
        Changed?.Invoke();
        CaretMoved?.Invoke();
    }

    public bool Undo() => Swap(_undo, _redo);

    public bool Redo() => Swap(_redo, _undo);

    private bool Swap(Stack<State> from, Stack<State> to)
    {
        if (from.Count == 0) return false;
        to.Push(new State(Equation, Caret, Anchor));
        var s = from.Pop();
        Equation = s.Equation;
        Caret = s.Caret;
        Anchor = s.Anchor;
        _typing = false;
        _nextStyle = null;
        Changed?.Invoke();
        CaretMoved?.Invoke();
        return true;
    }

    // ───────────── moving ─────────────

    /// <summary>Slots that are not shown and that the caret does not go into.</summary>
    public static bool IsHidden(MathStructure s, int slot) => s switch
    {
        MathNary n => slot == 0 && n.HideSub || slot == 1 && n.HideSup,
        MathRadical r => slot == 0 && r.HideDegree,
        _ => false,
    };

    private static int NextSlot(MathStructure s, int slot, int step)
    {
        for (slot += step; slot >= 0 && slot < s.Slots.Length; slot += step)
            if (!IsHidden(s, slot)) return slot;
        return -1;
    }

    /// <summary>One place to the left (−1) or right (1); false at the end of the equation.</summary>
    public bool Move(int step, bool extend = false, bool word = false)
    {
        if (!extend && HasSelection)
        {
            var sel = Selection;
            SetCaret(sel.WholeLines ? step < 0 ? sel.Row : new MathPlace(sel.LastLine, [], Equation.Lines[sel.LastLine].Length) : sel.Row with { Offset = step < 0 ? sel.From : sel.To });
            return true;
        }
        if (Next(Caret, step, extend, word) is not { } p) return false;
        SetCaret(p, extend);
        return true;
    }

    /// <param name="p">From here.</param>
    /// <param name="step">−1 or 1.</param>
    /// <param name="whole">Passes structures as one thing (selecting) instead of going into them.</param>
    /// <param name="word">Passes a run of characters of one kind.</param>
    private MathPlace? Next(MathPlace p, int step, bool whole, bool word)
    {
        var row = Equation.RowAt(p)!;
        var o = p.Offset;
        if (step > 0 ? o < row.Length : o > 0)
        {
            var (node, start) = row.NodeAt(step > 0 ? o : o - 1);
            switch (node)
            {
                case MathStructure s when !whole && NextSlot(s, step > 0 ? -1 : s.Slots.Length, step) is >= 0 and var slot:
                    return p.Into(start, slot, step > 0 ? 0 : s.Slots[slot].Length);
                case MathRun r:
                {
                    o += step;
                    while (o > start && o < start + r.Length && (char.IsLowSurrogate(r.Text[o - start]) || MathLetters.IsCombining(r.Text[o - start]))) o += step;
                    if (word)
                    {
                        var kind = MathSymbols.ClassOf(r.Text[(step > 0 ? o - 1 : o) - start]);
                        while (step > 0 ? o < start + r.Length && MathSymbols.ClassOf(r.Text[o - start]) == kind : o > start && MathSymbols.ClassOf(r.Text[o - 1 - start]) == kind) o += step;
                    }
                    return p with { Offset = o };
                }
                // bookmarks and the like are passed together with what follows
                case MathRaw { Shown: null } when Next(p with { Offset = o + step }, step, whole, word) is { } beyond && beyond.SameRow(p): return beyond;
                default: return p with { Offset = o + step };
            }
        }
        if (p.Steps.IsEmpty)
        {
            var line = p.Line + step;
            return line < 0 || line >= Equation.Lines.Length ? null : new MathPlace(line, [], step > 0 ? 0 : Equation.Lines[line].Length);
        }
        var outer = p.Out();
        if (!whole && NextSlot(Equation.StructureOf(p)!, p.Steps[^1].Slot, step) is >= 0 and var next)
        {
            var inner = outer.Into(outer.Offset, next);
            return step > 0 ? inner : inner with { Offset = Equation.RowAt(inner)!.Length };
        }
        return step > 0 ? outer with { Offset = outer.Offset + 1 } : outer;
    }

    /// <summary>To the beginning (−1) or end (1) of the slot; from there of the line.</summary>
    public void MoveToEdge(int step, bool extend = false, bool everything = false)
    {
        var p = Caret;
        if (everything) p = step < 0 ? MathPlace.Start : new MathPlace(Equation.Lines.Length - 1, [], Equation.Lines[^1].Length);
        else
        {
            var edge = step < 0 ? 0 : CurrentRow.Length;
            p = p.Offset != edge || p.Steps.IsEmpty ? p with { Offset = edge } : new MathPlace(p.Line, [], step < 0 ? 0 : Equation.Lines[p.Line].Length);
        }
        SetCaret(p, extend);
    }

    /// <summary>Tab: the next empty slot; without one, the next slot of the structure or the place after it. False when there is nowhere to go.</summary>
    public bool MoveToSlot(int step)
    {
        var slots = EmptySlots();
        foreach (var s in step > 0 ? slots : Enumerable.Reverse(slots))
        {
            if (step > 0 ? s.CompareTo(Caret) <= 0 : s.CompareTo(Caret) >= 0) continue;
            SetCaret(s);
            return true;
        }
        if (Caret.Steps.IsEmpty) return false;
        var outer = Caret.Out();
        var next = NextSlot(CurrentStructure!, Caret.Steps[^1].Slot, step);
        SetCaret(next >= 0 ? outer.Into(outer.Offset, next) : step > 0 ? outer with { Offset = outer.Offset + 1 } : outer);
        return true;
    }

    /// <summary>Every empty slot in reading order.</summary>
    public List<MathPlace> EmptySlots()
    {
        var list = new List<MathPlace>();
        void Walk(MathRow row, MathPlace place)
        {
            var at = 0;
            foreach (var n in row.Items)
            {
                if (n is MathStructure s)
                {
                    for (var i = 0; i < s.Slots.Length; i++)
                    {
                        if (IsHidden(s, i)) continue;
                        var inner = place.Into(at, i);
                        if (s.Slots[i].IsEmpty) list.Add(inner);
                        else Walk(s.Slots[i], inner);
                    }
                }
                at += n.Length;
            }
        }
        for (var l = 0; l < Equation.Lines.Length; l++) Walk(Equation.Lines[l], new MathPlace(l, [], 0));
        return list;
    }

    /// <summary>The word, number or structure at a place (double click).</summary>
    public void SelectWord(MathPlace p)
    {
        p = Valid(p);
        var row = Equation.RowAt(p)!;
        if (row.IsEmpty)
        {
            SetCaret(p);
            return;
        }
        var o = Math.Min(p.Offset, row.Length - 1);
        int from = o, to = o + 1;
        if (row.CharAt(o) is not '\0' and var c)
        {
            var kind = MathSymbols.ClassOf(c);
            while (from > 0 && row.CharAt(from - 1) is not '\0' and var a && MathSymbols.ClassOf(a) == kind) from--;
            while (to < row.Length && row.CharAt(to) is not '\0' and var b && MathSymbols.ClassOf(b) == kind) to++;
        }
        Select(p with { Offset = from }, p with { Offset = to });
    }

    // ───────────── deleting ─────────────

    private void RemoveSelection()
    {
        var sel = Selection;
        if (sel.IsEmpty) return;
        if (sel.WholeLines)
        {
            var lines = Equation.Lines.RemoveRange(sel.Row.Line, sel.LastLine - sel.Row.Line).SetItem(sel.Row.Line, MathRow.Empty);
            Commit(Equation with { Lines = lines }, sel.Row);
            return;
        }
        Commit(Equation.WithRow(sel.Row, Equation.RowAt(sel.Row)!.Replace(sel.From, sel.To)), sel.Row with { Offset = sel.From });
    }

    public bool DeleteSelection()
    {
        if (!HasSelection) return false;
        Remember();
        RemoveSelection();
        return true;
    }

    /// <summary>
    /// Backspace. A structure in front of the caret is selected first and removed by the next press, as in Word; at the start of
    /// a slot the structure around it is taken away and its content stays. False when there is nothing to delete.
    /// </summary>
    public bool Backspace(bool word = false)
    {
        if (DeleteSelection()) return true;
        if (Caret.Offset == 0) return BackspaceAtStart();
        var row = CurrentRow;
        if (row.NodeAt(Caret.Offset - 1).Node is MathStructure)
        {
            Select(Caret with { Offset = Caret.Offset - 1 }, Caret);
            return true;
        }
        if (Next(Caret, -1, true, word) is not { } p || !p.SameRow(Caret)) return false;
        Remember();
        Commit(Equation.WithRow(Caret, row.Replace(p.Offset, Caret.Offset)), p);
        return true;
    }

    public bool Delete(bool word = false)
    {
        if (DeleteSelection()) return true;
        var row = CurrentRow;
        if (Caret.Offset == row.Length)
        {
            if (Caret.Steps.IsEmpty)
            {
                if (Caret.Line == Equation.Lines.Length - 1) return false;
                Remember();
                JoinLines(Caret.Line);
                return true;
            }
            if (!CurrentStructure!.Slots.All(s => s.IsEmpty)) return false;
            Remember();
            Dissolve();
            return true;
        }
        if (row.NodeAt(Caret.Offset).Node is MathStructure)
        {
            Select(Caret, Caret with { Offset = Caret.Offset + 1 });
            return true;
        }
        if (Next(Caret, 1, true, word) is not { } p || !p.SameRow(Caret)) return false;
        Remember();
        Commit(Equation.WithRow(Caret, row.Replace(Caret.Offset, p.Offset)), Caret);
        return true;
    }

    private void JoinLines(int line)
    {
        var first = Equation.Lines[line];
        var joined = first.Insert(first.Length, Equation.Lines[line + 1].Items.AsSpan());
        Commit(Equation with { Lines = Equation.Lines.SetItem(line, joined).RemoveAt(line + 1) }, new MathPlace(line, [], first.Length));
    }

    private bool BackspaceAtStart()
    {
        if (Caret.Steps.IsEmpty)
        {
            if (Caret.Line == 0) return false;
            Remember();
            JoinLines(Caret.Line - 1);
            return true;
        }
        var s = CurrentStructure!;
        var slot = Caret.Steps[^1].Slot;
        var outer = Caret.Out();
        MathPlace Slot(int index, int at = 0) => outer.Into(outer.Offset, index, at);
        if (s.Slots.All(x => x.IsEmpty))
        {
            Remember();
            Dissolve();
            return true;
        }
        switch (s)
        {
            case MathArray a when slot > 0:
            {
                Remember();
                var above = a.Slots[slot - 1];
                Commit(Equation.WithStructure(Caret, a with { Slots = a.Slots.SetItem(slot - 1, above.Insert(above.Length, a.Slots[slot].Items.AsSpan())).RemoveAt(slot) }), Slot(slot - 1, above.Length));
                return true;
            }
            case MathMatrix m when slot > 0:
                return slot % m.Columns == 0 && m.Rows > 1 && Enumerable.Range(slot, m.Columns).All(i => m.Slots[i].IsEmpty) ? DeleteMatrixRow() : Move(-1);
            // a script, limit or degree with nothing in it goes away alone
            case MathScript { Kind: ScriptKind.SubSup } p when slot > 0 && p.Slots[slot].IsEmpty:
                Remember();
                Commit(Equation.WithStructure(Caret, (slot == 1 ? MathScript.Sup(p.Slots[0], p.Slots[2]) : MathScript.Sub(p.Slots[0], p.Slots[1])) with { Ctrl = p.Ctrl }), Slot(0, p.Slots[0].Length));
                return true;
            case MathNary n when slot < 2 && n.Slots[slot].IsEmpty:
                Remember();
                Commit(Equation.WithStructure(Caret, slot == 0 ? n with { HideSub = true } : n with { HideSup = true }), Slot(2));
                return true;
            case MathRadical r when slot == 0 && r.Degree.IsEmpty:
                Remember();
                Commit(Equation.WithStructure(Caret, r with { HideDegree = true }), Slot(1));
                return true;
            case MathDelimiter { Slots.Length: > 1 } d when slot > 0:
            {
                Remember();
                var left = d.Slots[slot - 1];
                Commit(Equation.WithStructure(Caret, d with { Slots = d.Slots.SetItem(slot - 1, left.Insert(left.Length, d.Slots[slot].Items.AsSpan())).RemoveAt(slot) }), Slot(slot - 1, left.Length));
                return true;
            }
            // a sign with its limits, a function's name: selected before they are lost
            case MathNary or MathFunction or MathMatrix or MathArray:
                Select(outer, outer with { Offset = outer.Offset + 1 });
                return true;
        }
        Remember();
        Dissolve();
        return true;
    }

    /// <summary>The structure around the caret is replaced by what is in its slots.</summary>
    private void Dissolve()
    {
        var s = CurrentStructure!;
        var outer = Caret.Out();
        var content = new List<MathNode>();
        var caret = 0;
        for (var i = 0; i < s.Slots.Length; i++)
        {
            if (i == Caret.Steps[^1].Slot) caret = content.Sum(n => n.Length) + Caret.Offset;
            if (!IsHidden(s, i)) content.AddRange(s.Slots[i].Items);
        }
        Commit(Equation.WithRow(outer, Equation.RowAt(outer)!.Replace(outer.Offset, outer.Offset + 1, content.ToArray())), outer with { Offset = outer.Offset + caret });
    }

    // ───────────── inserting ─────────────

    /// <summary>The text properties typed text takes: those of its neighbour, or what the equation has elsewhere.</summary>
    public MathTextProps CurrentProps
    {
        get
        {
            if (CurrentRow.RunNear(Caret.Offset) is { Style.Normal: false } near) return near.Props;
            foreach (var line in Equation.Lines)
                if (FirstRun(line) is { } r) return r.Props;
            return OmmlReader.CtrlProps(CurrentStructure?.Ctrl) is { Raw: not null, Size: not null } p ? MathTextProps.Default with { Raw = p.Raw!.Replace("<w:i/>", ""), Size = p.Size, Color = p.Color } : MathTextProps.Default;
        }
    }

    private static MathRun? FirstRun(MathRow row)
    {
        foreach (var n in row.Items)
        {
            if (n is MathRun { Style.Normal: false } r) return r;
            if (n is MathStructure s)
                foreach (var slot in s.Slots)
                    if (FirstRun(slot) is { } inner) return inner;
        }
        return null;
    }

    /// <summary>The slot a selection goes into when a structure is put around it.</summary>
    private static int MainSlot(MathStructure s) => s switch
    {
        MathScript { Kind: ScriptKind.Pre } => 2, MathRadical or MathFunction => 1, MathNary => 2, _ => 0,
    };

    /// <summary>
    /// Puts a structure or symbols at the caret (the gallery, paste). What is selected goes into the main slot when that is
    /// empty; then the first empty slot is to be filled.
    /// </summary>
    public void Insert(MathRow nodes)
    {
        if (nodes.IsEmpty) return;
        var sel = Selection;
        var selected = sel.IsEmpty || sel.WholeLines ? [] : Equation.RowAt(sel.Row)!.Slice(sel.From, sel.To);
        var row = Dress(nodes, CurrentProps);
        Remember();
        RemoveSelection();
        if (selected.Length > 0 && Fill(row, new MathRow(selected)) is { } filled) row = filled;
        var at = Caret;
        Commit(Equation.WithRow(at, CurrentRow.Insert(at.Offset, row.Items.AsSpan())), at with { Offset = at.Offset + row.Length });
        if (FirstEmpty(row, at) is { } empty) SetCaret(empty);
    }

    /// <summary>New nodes get the size and color of the text around.</summary>
    private static MathRow Dress(MathRow row, MathTextProps props)
    {
        var ctrl = OmmlWriter.CtrlFor(props);
        MathRow Walk(MathRow r) => r.IsEmpty ? r : r.With([.. r.Items.Select(n => n switch
        {
            MathRun run => run.Props == MathTextProps.Default || run.Props == MathTextProps.None ? run with { Props = props } : run,
            MathStructure s => s with { Ctrl = s.Ctrl is null || props != MathTextProps.Default ? ctrl : s.Ctrl, Slots = [.. s.Slots.Select(Walk)] },
            _ => n,
        })]).Joined();
        return Walk(row);
    }

    private static MathRow? Fill(MathRow row, MathRow content)
    {
        for (var i = 0; i < row.Items.Length; i++)
        {
            if (row.Items[i] is not MathStructure s) continue;
            var main = MainSlot(s);
            if (s.Slots[main].IsEmpty) return row.With(row.Items.SetItem(i, s.WithSlot(main, content)));
            if (Fill(s.Slots[main], content) is { } inner) return row.With(row.Items.SetItem(i, s.WithSlot(main, inner)));
        }
        return null;
    }

    private static MathPlace? FirstEmpty(MathRow row, MathPlace at)
    {
        var o = at.Offset;
        foreach (var n in row.Items)
        {
            if (n is MathStructure s)
            {
                for (var i = 0; i < s.Slots.Length; i++)
                {
                    if (IsHidden(s, i)) continue;
                    var inner = (at with { Offset = o }).Into(o, i);
                    if (s.Slots[i].IsEmpty) return inner;
                    if (FirstEmpty(s.Slots[i], inner) is { } deeper) return deeper;
                }
            }
            o += n.Length;
        }
        return null;
    }

    /// <summary>Pastes an equation: its lines go into the current place.</summary>
    public void Paste(MathEquation e)
    {
        if (e.Lines.Length > 1 && Caret.Steps.IsEmpty && Equation.Display)
        {
            Remember();
            RemoveSelection();
            var row = CurrentRow;
            ImmutableArray<MathRow> lines =
            [
                new MathRow([.. row.Slice(0, Caret.Offset), .. e.Lines[0].Items]).Joined(), .. e.Lines[1..^1], new MathRow([.. e.Lines[^1].Items, .. row.Slice(Caret.Offset, row.Length)]).Joined(),
            ];
            Commit(Equation with { Lines = Equation.Lines.RemoveAt(Caret.Line).InsertRange(Caret.Line, lines) }, new MathPlace(Caret.Line + lines.Length - 1, [], e.Lines[^1].Length));
            return;
        }
        Insert(new MathRow([.. e.Lines.SelectMany(l => l.Items)]).Joined());
    }

    /// <summary>Pastes text: OMML, LaTeX, the linear format or plain characters.</summary>
    public void PasteText(string text)
    {
        text = text.Trim().Replace("\r\n", "\n").Replace('\r', '\n');
        if (text.Length == 0) return;
        if (InText)
        {
            var like = CurrentRow.RunNear(Caret.Offset)!;
            Remember();
            RemoveSelection();
            InsertRaw(text.Replace('\n', ' '), like);
            return;
        }
        if (text.StartsWith('<') && text.Contains("oMath", StringComparison.Ordinal))
        {
            try
            {
                Paste(OmmlReader.Read(text));
                return;
            }
            catch (InvalidDataException)
            {
                // not XML after all
            }
        }
        if (LatexParser.LooksLikeLatex(text))
        {
            Insert(LatexParser.Parse(text));
            return;
        }
        Paste(new MathEquation([.. text.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(l => LinearParser.Parse(new MathRow([.. MathLetters.Normalize(l, MathRunStyle.Default, MathTextProps.Default)]), MathTextProps.Default, false, out _))]));
    }

    /// <summary>What is selected (everything without a selection) as an equation of its own.</summary>
    public MathEquation Copy()
    {
        var sel = Selection;
        if (sel.IsEmpty) return Equation;
        if (sel.WholeLines) return Equation with { Lines = Equation.Lines[sel.Row.Line..(sel.LastLine + 1)] };
        return new MathEquation(new MathRow(Equation.RowAt(sel.Row)!.Slice(sel.From, sel.To)));
    }

    /// <summary>Puts text in at the caret as it is, in the format of a run.</summary>
    private void InsertRaw(string text, MathRun like)
    {
        var run = like with { Text = text, Style = like.Style with { Break = false, BreakAlign = null, Align = false } };
        Commit(Equation.WithRow(Caret, CurrentRow.Insert(Caret.Offset, run)), Caret with { Offset = Caret.Offset + text.Length });
    }

    /// <summary>The caret is in ordinary text (m:nor): typed characters are only characters.</summary>
    public bool InText
    {
        get
        {
            if (_nextStyle is { } next) return next.Normal;
            var row = CurrentRow;
            if (Caret.Offset == 0) return false;
            // inside the text, or behind text that is all there is
            return row.NodeAt(Caret.Offset - 1).Node is MathRun { Style.Normal: true } r && (ReferenceEquals(row.NodeAt(Caret.Offset).Node, r) || row.Length == r.Length);
        }
    }

    // ───────────── lines, arrays, matrices ─────────────

    /// <summary>
    /// Shift+Enter, and Enter inside arrays and matrices: a new line. False when there can be none (an equation in a line of
    /// text): the caller ends editing then.
    /// </summary>
    public bool NewLine()
    {
        // selected text goes first: it may take the array with it
        var inside = Selection is { WholeLines: false } sel ? sel.Row : Caret;
        if (Enclosing(inside) is null && (!Equation.Display || !inside.Steps.IsEmpty)) return false;
        var removes = HasSelection;
        Remember();
        RemoveSelection();
        if (Enclosing(Caret) is not { } p)
        {
            var line = CurrentRow;
            var lines = Equation.Lines.SetItem(Caret.Line, line.With(line.Slice(0, Caret.Offset))).Insert(Caret.Line + 1, new MathRow(line.Slice(Caret.Offset, line.Length)));
            Commit(Equation with { Lines = lines }, new MathPlace(Caret.Line + 1, [], 0));
            return true;
        }
        var slot = p.Steps[^1].Slot;
        if (Equation.StructureOf(p) is MathMatrix m)
        {
            if (!removes) _undo.Pop(); // inserting the row remembers the same state
            SetCaret(p);
            return InsertMatrixRow(slot / m.Columns + 1);
        }
        var array = (MathArray)Equation.StructureOf(p)!;
        var row = Equation.RowAt(p)!;
        var cut = p.SameRow(Caret) ? Caret.Offset : p.Offset + 1;
        array = array with { Slots = array.Slots.SetItem(slot, row.With(row.Slice(0, cut))).Insert(slot + 1, new MathRow(row.Slice(cut, row.Length))) };
        Commit(Equation.WithStructure(p, array), p.Out().Into(p.Steps[^1].Offset, slot + 1));
        return true;
    }

    /// <summary>The place in the innermost array or matrix around a place, null when there is none.</summary>
    private MathPlace? Enclosing(MathPlace p)
    {
        for (; !p.Steps.IsEmpty; p = p.Out())
            if (Equation.StructureOf(p) is MathArray or MathMatrix) return p;
        return null;
    }

    /// <summary>
    /// Enter at the end of "E = mc² #(1)": the equation becomes one with a number at the margin, as in Word. False when there is
    /// no number.
    /// </summary>
    public bool NumberEquation()
    {
        if (!Equation.Display || !Caret.Steps.IsEmpty) return false;
        var row = CurrentRow;
        var at = row.PlainText().IndexOf('#');
        if (at <= 0 || at == row.Length - 1 || row.NodeAt(at).Node is MathRun { Style.Normal: true }) return false;
        Remember();
        var line = LinearParser.Parse(row, CurrentProps, false, out _);
        Commit(Equation.WithRow(Caret, new MathRow(new MathArray(line) { MaxDistribution = true, Ctrl = OmmlWriter.CtrlFor(CurrentProps) })), new MathPlace(Caret.Line, [], 1));
        return true;
    }

    private (MathMatrix Matrix, MathPlace Place, int Row, int Column)? MatrixAt()
    {
        for (var p = Caret; !p.Steps.IsEmpty; p = p.Out())
            if (Equation.StructureOf(p) is MathMatrix m) return (m, p, p.Steps[^1].Slot / m.Columns, p.Steps[^1].Slot % m.Columns);
        return null;
    }

    /// <summary>The caret is in a matrix: rows and columns can be added and removed.</summary>
    public bool InMatrix => MatrixAt() is not null;

    public bool InsertMatrixRow(bool below) => MatrixAt() is { } at && InsertMatrixRow(at.Row + (below ? 1 : 0));

    private bool InsertMatrixRow(int index)
    {
        if (MatrixAt() is not var (m, p, _, column)) return false;
        Remember();
        var outer = p.Out();
        Commit(Equation.WithStructure(p, m with { Slots = m.Slots.InsertRange(index * m.Columns, Enumerable.Repeat(MathRow.Empty, m.Columns)) }), outer.Into(outer.Offset, index * m.Columns + column));
        return true;
    }

    public bool InsertMatrixColumn(bool right)
    {
        if (MatrixAt() is not var (m, p, row, column)) return false;
        Remember();
        var at = column + (right ? 1 : 0);
        var cells = ImmutableArray.CreateBuilder<MathRow>();
        for (var r = 0; r < m.Rows; r++)
            for (var c = 0; c <= m.Columns; c++) cells.Add(c == at ? MathRow.Empty : m.Cell(r, c < at ? c : c - 1));
        var align = m.ColumnAlign.Length > at ? m.ColumnAlign.Insert(at, m.AlignOf(column)) : m.ColumnAlign;
        var outer = p.Out();
        Commit(Equation.WithStructure(p, m with { Columns = m.Columns + 1, Slots = cells.ToImmutable(), ColumnAlign = align }), outer.Into(outer.Offset, row * (m.Columns + 1) + at));
        return true;
    }

    public bool DeleteMatrixRow()
    {
        if (MatrixAt() is not var (m, p, row, column) || m.Rows < 2) return false;
        Remember();
        var outer = p.Out();
        Commit(Equation.WithStructure(p, m with { Slots = m.Slots.RemoveRange(row * m.Columns, m.Columns) }), outer.Into(outer.Offset, Math.Max(0, row - 1) * m.Columns + column));
        return true;
    }

    public bool DeleteMatrixColumn()
    {
        if (MatrixAt() is not var (m, p, row, column) || m.Columns < 2) return false;
        Remember();
        var cells = m.Slots.Where((_, i) => i % m.Columns != column).ToImmutableArray();
        var outer = p.Out();
        Commit(Equation.WithStructure(p, m with { Columns = m.Columns - 1, Slots = cells, ColumnAlign = column < m.ColumnAlign.Length ? m.ColumnAlign.RemoveAt(column) : m.ColumnAlign }),
            outer.Into(outer.Offset, row * (m.Columns - 1) + Math.Max(0, column - 1)));
        return true;
    }

    // ───────────── formats ─────────────

    /// <summary>Changes the style of the selected letters (bold, an alphabet, normal text); without a selection, of what is typed next.</summary>
    public void SetStyle(Func<MathRunStyle, MathRunStyle> change)
    {
        var sel = Selection;
        if (sel.IsEmpty)
        {
            _nextStyle = change(CurrentStyle);
            return;
        }
        MathRow Walk(MathRow r) => r.IsEmpty ? r : r.With([.. r.Items.Select(One)]).Joined();
        MathNode One(MathNode n) => n switch { MathRun run => run with { Style = change(run.Style) }, MathStructure s => s with { Slots = [.. s.Slots.Select(Walk)] }, _ => n };
        Remember();
        if (sel.WholeLines) Equation = Equation with { Lines = [.. Equation.Lines.Select((l, i) => i >= sel.Row.Line && i <= sel.LastLine ? Walk(l) : l)] };
        else
        {
            var row = Equation.RowAt(sel.Row)!;
            Equation = Equation.WithRow(sel.Row, row.Replace(sel.From, sel.To, [.. row.Slice(sel.From, sel.To).Select(One)]));
        }
        Changed?.Invoke();
        CaretMoved?.Invoke();
    }

    /// <summary>The style typed letters get here.</summary>
    public MathRunStyle CurrentStyle
    {
        get
        {
            if (_nextStyle is { } next) return next;
            if (InText) return MathRunStyle.Text;
            if (CurrentStructure is MathFunction && Caret.Steps[^1].Slot == 0) return MathRunStyle.Upright;
            // names of functions and quoted text end where they end; a bold or script letter is followed by more of them
            return Caret.Offset == 0 || CurrentRow.NodeAt(Caret.Offset - 1).Node is not MathRun { Style.Normal: false } near || near.Style is { Alphabet: MathAlphabet.Roman, Face: MathFace.Plain or MathFace.Italic }
                ? MathRunStyle.Default : new MathRunStyle { Alphabet = near.Style.Alphabet, Face = near.Style.Face };
        }
    }

    /// <summary>"Professional": builds up everything that is still in the linear format.</summary>
    public void BuildUp() => Convert(row => LinearParser.Parse(row, CurrentProps, false, out _));

    /// <summary>"Linear": the equation as one line of text.</summary>
    public void Linearize() => Convert(row => row.Items.All(i => i is MathRun) ? row : new MathRow([.. MathLetters.Normalize(LinearWriter.Write(row), MathRunStyle.Default, FirstRun(row)?.Props ?? MathTextProps.Default)]));

    private void Convert(Func<MathRow, MathRow> convert)
    {
        var lines = Equation.Lines.Select(convert).ToImmutableArray();
        if (lines.SequenceEqual(Equation.Lines)) return;
        Remember();
        Commit(Equation with { Lines = lines }, new MathPlace(Caret.Line, [], lines[Caret.Line].Length));
    }
}
