using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>The numbers of a chart as a small table: names of the series above, categories at the left. Cells copied in Excel can be pasted into it.</summary>
internal sealed class ChartDataPanel : Border
{
    private const int MostRows = 200, MostColumns = 12;

    private readonly Grid _grid = new();
    private readonly ViewLabels _labels;
    private readonly List<List<TextBox>> _cells = [];

    public ChartDataPanel(string?[] series, string?[] categories, double?[,] values, ViewLabels labels, Action accept, Action close)
    {
        _labels = labels;
        Rows = Math.Max(1, categories.Length);
        Columns = Math.Max(1, series.Length);
        Fill((r, c) => r == 0 && c == 0 ? "" : r == 0 ? series.ElementAtOrDefault(c - 1) ?? "" : c == 0 ? categories.ElementAtOrDefault(r - 1) ?? "" : r - 1 < values.GetLength(0) && c - 1 < values.GetLength(1) ? values[r - 1, c - 1]?.ToString("0.######", labels.Culture) ?? "" : "");
        var head = new DockPanel { Margin = new Thickness(2, 0, 0, 8) };
        var x = Look.Tool("close", labels["close"], close, 26);
        DockPanel.SetDock(x, Dock.Right);
        head.Children.Add(x);
        head.Children.Add(Look.Text(labels["chart.title"], 13.5, semi: true));
        var tools = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 10, 0, 0), HorizontalAlignment = HorizontalAlignment.Right };
        tools.Children.Add(Look.Button(labels["chart.row"], () => Resize(Rows + 1, Columns)));
        tools.Children.Add(Look.Button(labels["chart.column"], () => Resize(Rows, Columns + 1)));
        tools.Children.Add(Look.Button(labels["ok"], accept, primary: true));
        foreach (FrameworkElement b in tools.Children) b.Margin = new Thickness(7, 0, 0, 0);
        var all = new StackPanel();
        all.Children.Add(head);
        all.Children.Add(new ScrollViewer { Content = _grid, MaxHeight = 300, MaxWidth = 560, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Auto });
        var note = Look.Text(labels["chart.note"], Txt.Small, "Brush.TextDim");
        note.Margin = new Thickness(2, 9, 0, 0);
        all.Children.Add(note);
        all.Children.Add(tools);
        Child = Look.Panel(all, 11);
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) close();
            else if (e.Key == Key.Enter) Step(1, 0, e.OriginalSource as TextBox);
            else return;
            e.Handled = true;
        };
        AddHandler(DataObject.PastingEvent, new DataObjectPastingEventHandler(OnPaste));
    }

    public int Rows { get; private set; }
    public int Columns { get; private set; }

    public string SeriesName(int column) => _cells[0][column + 1].Text.Trim();

    public string Category(int row) => _cells[row + 1][0].Text.Trim();

    public double? Value(int row, int column)
    {
        var s = _cells[row + 1][column + 1].Text.Trim();
        return double.TryParse(s, NumberStyles.Any, _labels.Culture, out var v) || double.TryParse(s.Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out v) ? v : null;
    }

    /// <summary>Is anything written in this row (or, with −1 for the row, column)?</summary>
    public bool HasRow(int row) => _cells[row + 1].Any(static c => c.Text.Trim().Length > 0);

    public bool HasColumn(int column) => _cells.Any(r => r[column + 1].Text.Trim().Length > 0);

    public void FocusFirst() => _cells[1][1].Focus();

    private void Resize(int rows, int columns)
    {
        var texts = _cells.ConvertAll(static r => r.ConvertAll(static c => c.Text));
        Rows = Math.Min(rows, MostRows);
        Columns = Math.Min(columns, MostColumns);
        Fill((r, c) => r < texts.Count && c < texts[r].Count ? texts[r][c] : "");
    }

    private void Fill(Func<int, int, string> text)
    {
        _grid.Children.Clear();
        _grid.RowDefinitions.Clear();
        _grid.ColumnDefinitions.Clear();
        _cells.Clear();
        for (var c = 0; c <= Columns; c++) _grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(c == 0 ? 118 : 92) });
        for (var r = 0; r <= Rows; r++)
        {
            _grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var row = new List<TextBox>();
            for (var c = 0; c <= Columns; c++)
            {
                var t = Look.Field(text(r, c), r == 0 && c > 0 ? _labels.Format("chart.series", c) : c == 0 && r > 0 ? _labels.Format("chart.category", r) : "");
                t.Margin = new Thickness(2); // whole points: halves come out as uneven rows
                t.MinHeight = 27;
                t.FontWeight = r == 0 || c == 0 ? FontWeights.SemiBold : FontWeights.Normal;
                t.TextAlignment = r > 0 && c > 0 ? TextAlignment.Right : TextAlignment.Left;
                if (r == 0 && c == 0) t.Visibility = Visibility.Hidden;
                Grid.SetRow(t, r);
                Grid.SetColumn(t, c);
                _grid.Children.Add(t);
                row.Add(t);
            }
            _cells.Add(row);
        }
    }

    private void Step(int down, int right, TextBox? from)
    {
        if (from is null) return;
        int r = Grid.GetRow(from) + down, c = Grid.GetColumn(from) + right;
        if (r < _cells.Count && c < _cells[0].Count) _cells[r][c].Focus();
    }

    private void OnPaste(object sender, DataObjectPastingEventArgs e)
    {
        if (e.OriginalSource is not TextBox at || e.DataObject.GetData(DataFormats.UnicodeText) is not string text || text.IndexOfAny(['\t', '\n']) < 0) return;
        e.CancelCommand();
        var rows = text.TrimEnd('\r', '\n').Split('\n').Select(static r => r.TrimEnd('\r').Split('\t')).ToList();
        int r0 = Grid.GetRow(at), c0 = Grid.GetColumn(at);
        // a whole range with its headings goes to the corner
        if (r0 == 1 && c0 == 1 && rows.Count > 1 && rows[0].Length > 1 && !double.TryParse(rows[0][1], NumberStyles.Any, _labels.Culture, out _)) (r0, c0) = (0, 0);
        Resize(Math.Max(Rows, r0 + rows.Count - 1), Math.Max(Columns, c0 + rows.Max(static r => r.Length) - 1));
        for (var r = 0; r < rows.Count && r0 + r < _cells.Count; r++)
            for (var c = 0; c < rows[r].Length && c0 + c < _cells[0].Count; c++) _cells[r0 + r][c0 + c].Text = rows[r][c];
    }
}
