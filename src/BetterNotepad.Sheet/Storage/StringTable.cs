namespace BetterNotepad.Sheet.Storage;

/// <summary>
/// Texts of a workbook. Texts of the file's shared strings part keep their numbers (0…); texts typed here or found inside a sheet
/// get negative ones, so a sheet can be read while the shared strings are still being read by another thread.
/// </summary>
internal sealed class StringTable
{
    private const int RecentSize = 1 << 10;

    private string[] _shared = [];
    private RichTextMap _sharedRich = new();
    private Task? _loading;
    private readonly List<string> _own = [];
    private readonly RichTextMap _ownRich = new();
    private readonly int[] _recent = new int[RecentSize];
    private readonly Lock _lock = new();

    internal sealed class RichTextMap : Dictionary<int, RichText>;

    /// <summary>Starts reading the shared strings; whoever needs one before that is finished waits.</summary>
    public void Load(Func<(string[] Texts, RichTextMap Rich)> read) => _loading = Task.Run(() =>
    {
        var (texts, rich) = read();
        _sharedRich = rich;
        Volatile.Write(ref _shared, texts);
    });

    public void Wait()
    {
        if (_loading is not { } t) return;
        t.GetAwaiter().GetResult();
        _loading = null;
    }

    public int SharedCount
    {
        get
        {
            Wait();
            return _shared.Length;
        }
    }

    public string this[int index]
    {
        get
        {
            if (index < 0)
                lock (_lock) return _own[~index];
            Wait();
            var s = _shared;
            return index < s.Length ? s[index] : ""; // a damaged file
        }
    }

    public RichText? Rich(int index)
    {
        if (index < 0)
            lock (_lock) return _ownRich.GetValueOrDefault(~index);
        Wait();
        return _sharedRich.GetValueOrDefault(index);
    }

    public int Add(string text)
    {
        var slot = string.GetHashCode(text) & (RecentSize - 1);
        lock (_lock)
        {
            var r = _recent[slot] - 1;
            if (r >= 0 && _own[r] == text && !_ownRich.ContainsKey(r)) return ~r;
            _own.Add(text);
            _recent[slot] = _own.Count;
            return ~(_own.Count - 1);
        }
    }

    public int Add(RichText text)
    {
        lock (_lock)
        {
            _own.Add(text.Text);
            _ownRich[_own.Count - 1] = text;
            return ~(_own.Count - 1);
        }
    }
}
