using System.Collections;

namespace BetterNotepad.Sheet;

/// <summary>Makes a <see cref="Seq{T}"/> of a collection expression. Without it "[a, b]" would compile to an empty list: Add gives a new list and changes nothing.</summary>
public static class Seq
{
    public static Seq<T> Create<T>(ReadOnlySpan<T> items) => items.IsEmpty ? default : Seq<T>.Wrap(items.ToArray());
}

/// <summary>
/// An immutable list compared by content, so records holding lists are equal when they say the same. The default value is an empty
/// list. Used for everything a sheet has besides cells: an edit replaces the list, undo keeps the old one.
/// </summary>
[System.Runtime.CompilerServices.CollectionBuilder(typeof(Seq), nameof(Seq.Create))]
public readonly struct Seq<T> : IReadOnlyList<T>, IEquatable<Seq<T>>
{
    private readonly T[]? _items;

    private Seq(T[] items) => _items = items;

    /// <summary>Takes the array as it is: do not change it afterwards.</summary>
    public static Seq<T> Wrap(T[] items) => new(items);

    public static Seq<T> Of(IEnumerable<T> items) => new(items.ToArray());

    public static implicit operator Seq<T>(T[] items) => new(items);

    public int Count => _items?.Length ?? 0;

    public T this[int index] => _items![index];

    public ReadOnlySpan<T> Span => _items;

    public Seq<T> Add(T item) => new([.. Span, item]);

    public Seq<T> RemoveAt(int index) => new([.. Span[..index], .. Span[(index + 1)..]]);

    public Seq<T> Insert(int index, T item) => new([.. Span[..index], item, .. Span[index..]]);

    public Seq<T> SetAt(int index, T item)
    {
        var a = Span.ToArray();
        a[index] = item;
        return new(a);
    }

    public Seq<T> Where(Func<T, bool> keep)
    {
        List<T>? kept = null;
        for (var i = 0; i < Count; i++)
        {
            if (keep(_items![i])) kept?.Add(_items[i]);
            else if (kept is null)
            {
                kept = new List<T>(Count);
                kept.AddRange(Span[..i]);
            }
        }
        return kept is null ? this : new([.. kept]);
    }

    /// <summary>Changes items; null drops one. Gives the same list when nothing changed.</summary>
    public Seq<T> Map(Func<T, T?> change)
    {
        List<T>? next = null;
        for (var i = 0; i < Count; i++)
        {
            var old = _items![i];
            var v = change(old);
            if (next is null && v is not null && EqualityComparer<T>.Default.Equals(v, old)) continue;
            if (next is null)
            {
                next = new List<T>(Count);
                next.AddRange(Span[..i]);
            }
            if (v is not null) next.Add(v);
        }
        return next is null ? this : new([.. next]);
    }

    public int IndexOf(Func<T, bool> match)
    {
        for (var i = 0; i < Count; i++)
            if (match(_items![i])) return i;
        return -1;
    }

    public bool Equals(Seq<T> o) => ReferenceEquals(_items, o._items) || Span.SequenceEqual(o.Span);
    public override bool Equals(object? obj) => obj is Seq<T> s && Equals(s);

    public override int GetHashCode()
    {
        var h = new HashCode();
        foreach (var i in Span) h.Add(i);
        return h.ToHashCode();
    }

    public static bool operator ==(Seq<T> a, Seq<T> b) => a.Equals(b);
    public static bool operator !=(Seq<T> a, Seq<T> b) => !a.Equals(b);

    public ReadOnlySpan<T>.Enumerator GetEnumerator() => Span.GetEnumerator();
    IEnumerator<T> IEnumerable<T>.GetEnumerator() => ((IEnumerable<T>)(_items ?? [])).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => (_items ?? []).GetEnumerator();
}
