using BetterNotepad.Sheet.Editing;

namespace BetterNotepad.Sheet;

/// <summary>Named cell styles: made from a cell's look, changed, renamed, deleted. The cells keep their numbers, what those stand for changes.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>
    /// Names of the styles every Excel has, in English and Polish (files keep them in the language they were made in): a file lists only
    /// the used ones, but the others exist all the same.
    /// </summary>
    private static readonly HashSet<string> BuiltInStyles = new(
        [
            "Normal", "Comma", "Comma [0]", "Currency", "Currency [0]", "Percent", "Hyperlink", "Followed Hyperlink", "Note", "Warning Text", "Title", "Heading 1", "Heading 2", "Heading 3", "Heading 4", "Input", "Output",
            "Calculation", "Check Cell", "Linked Cell", "Total", "Good", "Bad", "Neutral", "Explanatory Text", .. Enumerable.Range(1, 6).SelectMany(i => new[] { $"Accent{i}", $"20% - Accent{i}", $"40% - Accent{i}", $"60% - Accent{i}" }),
            "Dane wejściowe", "Dane wyjściowe", "Dobry", "Dziesiętny", "Dziesiętny [0]", "Komórka połączona", "Komórka zaznaczona", "Nagłówek 1", "Nagłówek 2", "Nagłówek 3", "Nagłówek 4", "Neutralny", "Normalny", "Obliczenia", "Procentowy", "Suma", "Tekst objaśnienia", "Tekst ostrzeżenia", "Tytuł", "Uwaga", "Walutowy", "Walutowy [0]", "Zły",
            .. Enumerable.Range(1, 6).SelectMany(i => new[] { $"20% — akcent {i}", $"40% — akcent {i}", $"60% — akcent {i}", $"Akcent {i}" }),
        ], StringComparer.OrdinalIgnoreCase);

    /// <summary>Why a style cannot be called so; null when it can.</summary>
    public EditError? CheckStyleName(string name, int? named = null)
    {
        name = name.Trim();
        if (name.Length is 0 or > 255) return EditError.InvalidName;
        var at = _book.Styles.Named.IndexOf(n => string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase));
        return at >= 0 ? at == named ? null : EditError.NameTaken : BuiltInStyles.Contains(name) ? EditError.NameTaken : null;
    }

    /// <summary>
    /// A new named style that looks like <paramref name="look"/> (usually the active cell's format); gives its place in
    /// <see cref="StyleTable.Named"/>. No cell gets it by this: that is <see cref="ApplyNamedStyle"/>.
    /// </summary>
    public int CreateStyle(string name, CellStyle look, StyleParts applies = StyleParts.All)
    {
        if (CheckStyleName(name) is { } error) throw new SheetEditException(error);
        var at = _book.Styles.Named.Count;
        Edit("Edit.CreateStyle", null, () => Restyle(_book.Styles.Named.Add(new NamedStyle(name.Trim(), OwnLook(look, at)) { Applies = applies }), x => x));
        return at;
    }

    /// <summary>
    /// Gives a named style another look. Cells based on it follow in everything they have as the style had it; what somebody set
    /// differently for a cell stays.
    /// </summary>
    public void ChangeStyle(int named, CellStyle look, StyleParts applies = StyleParts.All) => Edit("Edit.ChangeStyle", null, () =>
    {
        var old = _book.Styles.Named[named];
        var now = old with { Style = OwnLook(look, named), Applies = applies, Custom = old.BuiltIn is not null };
        if (now == old) return;
        Restyle(_book.Styles.Named.SetAt(named, now), x => x.Named == named ? Follow(x, old.Style, now.Style, applies) : x);
    });

    public void RenameStyle(int named, string name)
    {
        if (_book.Styles.Named[named].BuiltIn is not null) throw new SheetEditException(EditError.InvalidName);
        if (CheckStyleName(name, named) is { } error) throw new SheetEditException(error);
        if (_book.Styles.Named[named].Name == name.Trim()) return;
        Edit("Edit.RenameStyle", null, () => Restyle(_book.Styles.Named.SetAt(named, _book.Styles.Named[named] with { Name = name.Trim() }), x => x));
    }

    /// <summary>Deletes a named style (not "Normal"): its cells look like "Normal" again except for what was set for themselves. Styles behind it move up by one.</summary>
    public void DeleteStyle(int named)
    {
        if (named == 0) throw new SheetEditException(EditError.InvalidName);
        Edit("Edit.DeleteStyle", null, () =>
        {
            var (old, normal) = (_book.Styles.Named[named], _book.Styles.Named[0].Style);
            var rest = ((IEnumerable<NamedStyle>)_book.Styles.Named.RemoveAt(named)).Select((n, i) => n.Style.Named == i ? n : n with { Style = n.Style with { Named = i } });
            Restyle(Seq<NamedStyle>.Of(rest), x => x.Named == named ? Follow(x, old.Style, normal, old.Applies) with { Named = 0 } : x.Named > named ? x with { Named = x.Named - 1 } : x);
        });
    }

    private static CellStyle OwnLook(CellStyle look, int named) => look with { Named = named, QuotePrefix = false, PivotButton = false };

    private static CellStyle Follow(CellStyle x, CellStyle from, CellStyle to, StyleParts parts)
    {
        if (parts.HasFlag(StyleParts.Font) && x.Font == from.Font) x = x with { Font = to.Font };
        if (parts.HasFlag(StyleParts.Fill) && x.Fill == from.Fill) x = x with { Fill = to.Fill };
        if (parts.HasFlag(StyleParts.Border) && x.Border == from.Border) x = x with { Border = to.Border };
        if (parts.HasFlag(StyleParts.Alignment) && x.Alignment == from.Alignment) x = x with { Alignment = to.Alignment };
        if (parts.HasFlag(StyleParts.Number) && x.NumberFormat == from.NumberFormat && x.BuiltInFormat == from.BuiltInFormat) x = x with { NumberFormat = to.NumberFormat, BuiltInFormat = to.BuiltInFormat };
        if (parts.HasFlag(StyleParts.Protection) && x.Locked == from.Locked && x.FormulaHidden == from.FormulaHidden) x = x with { Locked = to.Locked, FormulaHidden = to.FormulaHidden };
        return x;
    }

    private void Restyle(Seq<NamedStyle> named, Func<CellStyle, CellStyle> map)
    {
        var old = _book.Styles.Items;
        var items = Array.ConvertAll(old, x => map(x));
        var change = new StylesChange(_book.Styles, items, named);
        change.Swap(false);
        _open!.Changes.Add(change);
        foreach (var s in _book.Sheets) s.ResetLook();
        if (_book.Measurer is null) return;
        // another font or wrapping: rows nobody sized get the height that fits now
        var higher = new HashSet<int>();
        for (var i = 0; i < items.Length; i++)
            if (items[i].Font != old[i].Font || items[i].Alignment != old[i].Alignment) higher.Add(i);
        if (higher.Count == 0) return;
        foreach (var s in _book.Sheets.Where(x => x.State == LoadState.Ready))
        {
            var rows = new SortedSet<int>();
            foreach (var chunk in s.Store.Chunks)
                for (var i = 0; i < chunk.RowCount && rows.Count < 2000; i++)
                    foreach (var c in chunk.CellsOf(i))
                        if (higher.Contains(c.Style))
                        {
                            rows.Add(chunk.Start + i);
                            break;
                        }
            FitRows(s, rows);
        }
    }
}
