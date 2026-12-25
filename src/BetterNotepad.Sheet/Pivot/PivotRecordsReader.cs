using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>Reads pivotCacheRecords: often hundreds of thousands of tiny elements, so it goes over the bytes without making objects.</summary>
internal static class PivotRecordsReader
{
    public static PivotRecords? Read(byte[] xml, Seq<PivotCacheField> fields, bool date1904)
    {
        if (xml is [0xFF, 0xFE, ..]) xml = Encoding.Convert(Encoding.Unicode, Encoding.UTF8, xml, 2, xml.Length - 2);
        var columns = fields.Count == 0 ? 0 : ((IEnumerable<PivotCacheField>)fields).Max(f => f.Column) + 1;
        var makers = new Maker[columns];
        foreach (var f in fields)
            if (f.Column >= 0) makers[f.Column] = new Maker(f.Listed);
        ReadOnlySpan<byte> s = xml;
        int at = 0, count = 0, column = 0;
        while (true)
        {
            var lt = s[at..].IndexOf((byte)'<');
            if (lt < 0) break;
            at += lt + 1;
            if (at >= s.Length) break;
            if (s[at] == '/')
            {
                // the end of a row: missing values are blanks
                at++;
                if (NameIs(s[at..], (byte)'r'))
                    for (; column < columns; column++) makers[column].Add(default);
                continue;
            }
            if (s[at] is (byte)'?' or (byte)'!') continue;
            var end = at;
            while (end < s.Length && s[end] is not ((byte)' ' or (byte)'>' or (byte)'/' or (byte)'\t' or (byte)'\r' or (byte)'\n')) end++;
            var name = s[at..end];
            if (name.IndexOf((byte)':') is >= 0 and var colon) name = name[(colon + 1)..];
            at = end;
            if (name.Length != 1) continue;
            var kind = name[0];
            if (kind == 'r')
            {
                count++;
                column = 0;
                if (s[at..].IndexOf((byte)'>') is > 0 and var close && s[at + close - 1] == '/')
                    foreach (var m in makers) m.Add(default);
                continue;
            }
            if (column >= columns || count == 0) continue;
            var maker = makers[column++];
            var v = Attribute(s, ref at);
            switch (kind)
            {
                case (byte)'x': maker.Place(Utf8Numbers.Int(v, -1)); break;
                case (byte)'n': maker.Number(Utf8Numbers.TryParse(v, out var n) ? n : 0, false); break;
                case (byte)'d': maker.Number(Day(v, date1904), true); break;
                case (byte)'s': maker.Add(PivotValue.Of(Utf8Numbers.Text(v))); break;
                case (byte)'b': maker.Add(PivotValue.Of(Utf8Numbers.Bool(v))); break;
                case (byte)'e': maker.Add(PivotValue.Of(CellValue.ParseError(Utf8Numbers.Text(v)) ?? CellError.NA)); break;
                default: maker.Add(default); break;
            }
        }
        return new PivotRecords(count, Array.ConvertAll(makers, m => m.Finish(count)));
    }

    private static bool NameIs(ReadOnlySpan<byte> s, byte name)
    {
        var end = s.IndexOf((byte)'>');
        if (end <= 0) return false;
        var n = s[..end].TrimEnd((byte)' ');
        return n.Length > 0 && n[^1] == name && (n.Length == 1 || n[^2] == ':');
    }

    /// <summary>The value of the attribute v up to the end of the tag.</summary>
    private static ReadOnlySpan<byte> Attribute(ReadOnlySpan<byte> s, ref int at)
    {
        ReadOnlySpan<byte> value = default;
        while (at < s.Length && s[at] != '>')
        {
            if (s[at] is not ((byte)'"' or (byte)'\''))
            {
                at++;
                continue;
            }
            var quote = s[at];
            var length = s[(at + 1)..].IndexOf(quote);
            if (length < 0)
            {
                at = s.Length;
                break;
            }
            if (at >= 3 && s[at - 1] == '=' && s[at - 2] == 'v' && s[at - 3] is (byte)' ' or (byte)'\n' or (byte)'\t' or (byte)'\r') value = s.Slice(at + 1, length);
            at += length + 2;
        }
        return value;
    }

    /// <summary>"2024-01-31T00:00:00".</summary>
    private static double Day(ReadOnlySpan<byte> v, bool date1904)
    {
        if (v.Length == 19 && v[4] == '-' && v[10] == 'T')
        {
            int year = Utf8Numbers.Int(v[..4]), month = Utf8Numbers.Int(v[5..7]), day = Utf8Numbers.Int(v[8..10]), hour = Utf8Numbers.Int(v[11..13]), minute = Utf8Numbers.Int(v[14..16]), second = Utf8Numbers.Int(v[17..19]);
            if (year is >= 1 and <= 9999 && month is >= 1 and <= 12 && day >= 1 && day <= DateTime.DaysInMonth(year, month) && hour is >= 0 and < 24 && minute is >= 0 and < 60 && second is >= 0 and < 60) return SheetDates.ToSerial(new DateTime(year, month, day, hour, minute, second), date1904);
        }
        return DateTime.TryParse(Encoding.UTF8.GetString(v), CultureInfo.InvariantCulture, DateTimeStyles.None, out var t) ? SheetDates.ToSerial(t, date1904) : 0;
    }

    /// <summary>Collects one column; it starts as plain numbers or as places in the list, whatever comes first, and changes to a list when other values follow.</summary>
    internal sealed class Maker(Seq<PivotValue> listed, int expected = 256)
    {
        private double[] _numbers = new double[Math.Max(16, expected)];
        private int[]? _index;
        private int _count;
        private bool? _dates;
        private List<PivotValue>? _items;
        private Dictionary<PivotValue, int>? _places;
        private readonly HashSet<int> _met = [];

        private void Put(double v)
        {
            if (_count == _numbers.Length) Array.Resize(ref _numbers, _count * 2);
            _numbers[_count++] = v;
        }

        private void Put(int place)
        {
            if (_count == _index!.Length) Array.Resize(ref _index, _count * 2);
            _index[_count++] = place;
        }

        public void Number(double v, bool date)
        {
            if (_index is null && (_dates ??= date) == date) Put(v);
            else Add(date ? PivotValue.Date(v) : PivotValue.Of(v));
        }

        public void Place(int i)
        {
            if (_index is null) ToList();
            Put(i);
        }

        /// <summary>Gives the place in the list, -1 for a blank among plain numbers.</summary>
        public int Add(PivotValue v)
        {
            if (v.Kind == PivotValueKind.Blank && _index is null)
            {
                Put(double.NaN);
                return -1;
            }
            if (_index is null) ToList();
            var place = PlaceOf(v);
            Put(place);
            return place;
        }

        private void ToList()
        {
            var (numbers, n) = (_numbers, _count);
            _items = [.. (IEnumerable<PivotValue>)listed];
            _index = new int[Math.Max(16, numbers.Length)];
            for (var i = 0; i < n; i++) _index[i] = PlaceOf(double.IsNaN(numbers[i]) ? default : _dates == true ? PivotValue.Date(numbers[i]) : PivotValue.Of(numbers[i]));
            _numbers = [];
        }

        private int PlaceOf(PivotValue v)
        {
            if (_places is null)
            {
                _places = new(PivotValueComparer.IgnoreCase);
                for (var i = 0; i < _items!.Count; i++) _places.TryAdd(_items[i], i);
            }
            if (_places.TryGetValue(v, out var known))
            {
                // a name written differently since the last refresh ("NORTH") is still the same item, but reads as it does now
                if (known < listed.Count && v.Kind == PivotValueKind.Text && _met.Add(known) && _items![known].Text != v.Text) _items[known] = v;
                return known;
            }
            _items!.Add(v);
            return _places[v] = _items.Count - 1;
        }

        public PivotColumn Finish(int count)
        {
            while (_count < count) Add(default);
            if (_index is null && listed.Count > 0) ToList();
            if (_index is null)
            {
                Array.Resize(ref _numbers, count);
                return new PivotColumn { Numbers = _numbers, Dates = _dates == true };
            }
            Array.Resize(ref _index, count);
            // a place outside of the list is a blank
            if (Array.Exists(_index, i => (uint)i >= (uint)_items!.Count))
            {
                var blank = PlaceOf(default);
                for (var i = 0; i < count; i++)
                    if ((uint)_index[i] >= (uint)_items!.Count) _index[i] = blank;
            }
            return new PivotColumn { Index = _index, Items = _items! };
        }
    }
}
