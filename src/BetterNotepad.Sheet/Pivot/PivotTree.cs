namespace BetterNotepad.Sheet.Pivots;

/// <summary>The items of the fields of one axis inside each other. Node 0 is the whole; a node of level n belongs to the n-th field.</summary>
internal sealed class PivotTree(int fields)
{
    private readonly Dictionary<long, int> _places = [];
    private readonly List<int> _parent = [-1], _item = [-1], _level = [-1];
    private readonly List<List<int>?> _children = [null];

    /// <summary>How many fields the axis has.</summary>
    public int Fields { get; } = fields;
    public int Count => _parent.Count;

    public int Parent(int node) => _parent[node];
    /// <summary>The number of the item in the cache.</summary>
    public int Item(int node) => _item[node];
    /// <summary>The place of its field on the axis, -1 for the whole.</summary>
    public int Level(int node) => _level[node];
    public List<int> Children(int node) => _children[node] ?? [];

    private static long Key(int parent, int item) => (long)parent << 32 | (uint)item;

    public int Find(int parent, int item) => _places.TryGetValue(Key(parent, item), out var n) ? n : -1;

    public int Add(int parent, int item)
    {
        ref var place = ref System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrAddDefault(_places, Key(parent, item), out var known);
        if (known) return place;
        place = _parent.Count;
        _parent.Add(parent);
        _item.Add(item);
        _level.Add(_level[parent] + 1);
        _children.Add(null);
        (_children[parent] ??= []).Add(place);
        return place;
    }

    /// <summary>Takes nodes away from their parents; their numbers stay.</summary>
    public void Remove(Func<int, bool> gone)
    {
        foreach (var c in _children) c?.RemoveAll(n => gone(n));
    }

    public void Order(int node, Comparison<int> by) => _children[node]?.Sort(by);

    /// <summary>The node on the way to this one that belongs to a level; -1 when it ends before.</summary>
    public int At(int node, int level)
    {
        while (node > 0 && _level[node] > level) node = _parent[node];
        return _level[node] == level ? node : -1;
    }

    /// <summary>The same place under another item of an outer field; -1 when there is none.</summary>
    public int Swap(int node, int level, int item)
    {
        if (_level[node] < level) return -1;
        if (_level[node] == level) return Find(_parent[node], item);
        var above = Swap(_parent[node], level, item);
        return above < 0 ? -1 : Find(above, _item[node]);
    }
}
