using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Threading;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Editing;
using BetterNotepad.Sheet.Wpf.Selecting;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>What the view tells without being asked: sums of the selection, cards for notes and links, lists for cells with a choice, the context menu.</summary>
public sealed partial class WorkbookView
{
    // ───────────── sums ─────────────

    private CancellationTokenSource? _summaryCancel;
    private bool _summaryQueued;

    /// <summary>Count, sum, average… of the selected cells; null for a single cell.</summary>
    public SheetSummary? Summary { get; private set; }

    /// <summary>The computing under way (tests).</summary>
    internal Task SummaryTask { get; private set; } = Task.CompletedTask;

    private void QueueSummary()
    {
        _summaryCancel?.Cancel();
        if (_summaryQueued) return;
        _summaryQueued = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            _summaryQueued = false;
            StartSummary();
        });
    }

    private void StartSummary()
    {
        if (_disposed || _state is not { } s) return;
        var sheet = s.Content.Sheet;
        if (s.Selection.IsSingleCell || sheet.State != LoadState.Ready)
        {
            Publish(null);
            return;
        }
        var ranges = SelectionModel.Disjoint(s.Selection.Ranges);
        var active = s.Selection.Active;
        var used = UsedArea;
        long cells = 0;
        foreach (var r in ranges)
            if (used is { } u && r.Intersects(u)) cells += (long)(Math.Min(r.Bottom, u.Bottom) - Math.Max(r.Top, u.Top) + 1) * (Math.Min(r.Right, u.Right) - Math.Max(r.Left, u.Left) + 1);
        if (cells < 20_000)
        {
            Publish(Summarize(sheet, ranges, active, default));
            return;
        }
        // big ranges are counted beside the UI; a change of the sheet starts over, so a reading in between does no harm
        var cancel = _summaryCancel = new CancellationTokenSource();
        SummaryTask = Task.Run(() =>
        {
            try
            {
                return Summarize(sheet, ranges, active, cancel.Token);
            }
            catch (Exception)
            {
                return null; // cancelled, or the cells changed under it
            }
        }).ContinueWith(t =>
        {
            if (!cancel.IsCancellationRequested && !_disposed) Publish(t.Result);
        }, TaskScheduler.FromCurrentSynchronizationContext());
    }

    private void Publish(SheetSummary? s)
    {
        if (Summary == s) return;
        Summary = s;
        SummaryChanged?.Invoke();
    }

    private static SheetSummary? Summarize(Worksheet sheet, List<CellRange> ranges, CellRef active, CancellationToken cancel)
    {
        long count = 0, numbers = 0, seen = 0;
        double sum = 0, lost = 0, min = double.PositiveInfinity, max = double.NegativeInfinity;
        var error = false;
        foreach (var r in ranges)
            sheet.ForEachCell(r, (in SheetCell c) =>
            {
                if ((++seen & 0xFFF) == 0) cancel.ThrowIfCancellationRequested();
                if (c.Value.IsEmpty || (sheet.Filter is { IsActive: true } || sheet.Tables.Count > 0) && sheet.IsRowHidden(c.Row)) return;
                count++;
                if (c.Value.IsError) error = true;
                if (c.Value.Kind != ValueKind.Number) return;
                numbers++;
                // keeps the small digits long columns would lose
                double y = c.Value.Number - lost, t = sum + y;
                lost = t - sum - y;
                sum = t;
                min = Math.Min(min, c.Value.Number);
                max = Math.Max(max, c.Value.Number);
            });
        if (count == 0) return null;
        if (numbers == 0 || error) return new SheetSummary(count, numbers, sum, 0, 0, null, null, null, null);
        var book = sheet.Workbook;
        var id = sheet.StyleId(active.Row, active.Column);
        var format = book.Styles.FormatOf(id);
        if (format.IsText) format = NumberFormats.Get("General");
        string Show(double v) => format.Format(v, book.Culture, book.Date1904).Text.Trim();
        return new SheetSummary(count, numbers, sum, min, max, Show(sum / numbers), format.IsDate ? null : Show(sum), Show(min), Show(max));
    }

    // ───────────── cards ─────────────

    private DispatcherTimer? _hoverTimer;
    private CellRef? _hoverCell;
    private Popup? _card;
    private DispatcherTimer? _cardTimer;

    private void QueueHover(CellRef? cell)
    {
        if (_hoverCell == cell) return;
        _hoverCell = cell;
        if (_card is { IsHitTestVisible: true })
        {
            // it has something to click: time to get there
            if (_cardTimer is null)
            {
                _cardTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(420) };
                _cardTimer.Tick += (_, _) =>
                {
                    if (_card is { Child.IsMouseOver: true }) return;
                    _cardTimer!.Stop();
                    CloseCard();
                };
            }
            _cardTimer.Stop();
            _cardTimer.Start();
        }
        else CloseCard();
        _hoverTimer?.Stop();
        if (cell is not { } c || !HasCard(c)) return;
        if (_hoverTimer is null)
        {
            _hoverTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(280) };
            _hoverTimer.Tick += (_, _) =>
            {
                _hoverTimer!.Stop();
                if (_hoverCell is { } now && _surface.IsMouseOver && !IsEditing) ShowCard(now);
            };
        }
        _hoverTimer.Start();
    }

    private void CloseHover()
    {
        _hoverTimer?.Stop();
        _hoverCell = null;
        CloseCard();
    }

    private void CloseCard()
    {
        _cardTimer?.Stop();
        if (_card is null) return;
        _card.IsOpen = false;
        _card = null;
    }

    private bool HasCard(CellRef c)
    {
        var s = Sheet!;
        return s.Value(c.Row, c.Column).IsError || IsCutNumber(c) || s.HasFormula(c.Row, c.Column) && ErrorAt(c) is not null || s.NoteAt(c.Row, c.Column) is not null || LinkAt(c) is not null
            || ((IEnumerable<ThreadedComment>)s.Comments).Any(x => x.Cell == c) || s.ValidationAt(c.Row, c.Column) is { ShowPrompt: true, Prompt.Length: > 0 } && Selection!.Active == c;
    }

    /// <summary>Note, conversation or link of a cell beside it.</summary>
    internal FrameworkElement? CardOf(CellRef c)
    {
        var s = Sheet!;
        var stack = new StackPanel { MaxWidth = 300 };
        void Text(string t, string brush = "Text", bool bold = false, double top = 0)
        {
            var b = Kit.Label(t, brush);
            b.TextTrimming = TextTrimming.None;
            b.TextWrapping = TextWrapping.Wrap;
            if (bold) b.FontWeight = FontWeights.SemiBold;
            b.Margin = new Thickness(0, top, 0, 0);
            stack.Children.Add(b);
        }
        void Act(string label, Action run)
        {
            var b = Kit.Flat(Kit.Label(label, "AccentText"), null, () =>
            {
                CloseHover();
                run();
                Focus();
            });
            (b.HorizontalAlignment, b.Padding, b.Margin, b.Cursor) = (HorizontalAlignment.Left, new Thickness(6, 0, 6, 0), new Thickness(-6, 3, 0, -2), System.Windows.Input.Cursors.Hand);
            System.Windows.Automation.AutomationProperties.SetName(b, label);
            stack.Children.Add(b);
        }
        if (ErrorAt(c) is { } e)
        {
            Text(e.In(Locale.Polish));
            if ((e.Origin.Sheet, e.Origin.Row, e.Origin.Column) != (s.Index, c.Row, c.Column)) Act(_l["error.source"],
                () => GoTo(_book!.Sheets[e.Origin.Sheet], new CellRange(e.Origin.Row, e.Origin.Column, e.Origin.Row, e.Origin.Column)));
        }
        else if (IsCutNumber(c))
        {
            Text(s.Text(c.Row, c.Column).Text.Trim(), bold: true);
            if (!_readOnly) Act(_l["card.widen"], () => FitColumn(c.Column));
        }
        var thread = ((IEnumerable<ThreadedComment>)s.Comments).Where(x => x.Cell == c).ToArray();
        foreach (var t in thread)
        {
            Text(t.Author, "AccentText", bold: true, top: stack.Children.Count > 0 ? 8 : 0);
            if (t.Time is { } time) Text(Local(time), "TextFaint");
            Text(t.Text, t.Done ? "TextDim" : "Text");
        }
        if (thread.Length == 0 && s.NoteAt(c.Row, c.Column) is { } note)
        {
            var block = new TextBlock { TextWrapping = TextWrapping.Wrap, FontSize = 12.5 };
            block.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
            foreach (var run in note.Text.Runs)
            {
                var piece = new Run(run.Text);
                if (run.Font is { Bold: true }) piece.FontWeight = FontWeights.SemiBold;
                if (run.Font is { Italic: true }) piece.FontStyle = FontStyles.Italic;
                block.Inlines.Add(piece);
            }
            stack.Children.Add(block);
        }
        if (LinkAt(c) is { } link)
        {
            var where = link.Tooltip ?? link.Target ?? link.Location ?? "";
            if (stack.Children.Count > 0) stack.Children.Add(Kit.Separator());
            foreach (var line in _l.Format("tip.link", where).Split('\n')) Text(line, line == where ? "Text" : "TextFaint");
        }
        if (stack.Children.Count == 0 && s.ValidationAt(c.Row, c.Column) is { ShowPrompt: true, Prompt: { Length: > 0 } prompt } v)
        {
            if (v.PromptTitle is { Length: > 0 } title) Text(title, bold: true);
            Text(prompt);
        }
        return stack.Children.Count == 0 ? null : new Border { Padding = new Thickness(8, 6, 8, 6), Child = stack };
    }

    private void ShowCard(CellRef c)
    {
        if (CardOf(c) is not { } content) return;
        var place = _surface.ToDips(_surface.CellRect(_state!.Content.MergeAt(c.Row, c.Column) ?? new CellRange(c)));
        _card = Kit.Popup(content, _surface, staysOpen: true);
        _card.IsHitTestVisible = Descendants(content).OfType<Button>().Any();
        _card.Placement = PlacementMode.Right;
        _card.PlacementRectangle = place;
        _card.HorizontalOffset = -4;
        _card.IsOpen = true;
    }

    private static IEnumerable<DependencyObject> Descendants(DependencyObject d)
    {
        foreach (var c in LogicalTreeHelper.GetChildren(d).OfType<DependencyObject>())
        {
            yield return c;
            foreach (var x in Descendants(c)) yield return x;
        }
    }

    // ───────────── links ─────────────

    private Hyperlink? LinkAt(CellRef c) => Sheet!.Hyperlinks.Count == 0 ? null : Sheet.HyperlinkAt(c.Row, c.Column);

    private void FollowLink(Hyperlink link)
    {
        if (link.Target is { Length: > 0 } target) LinkRequested?.Invoke(link.Location is { Length: > 0 } part ? target + "#" + part : target);
        else if (link.Location is { Length: > 0 } location) GoTo(location.TrimStart('#'));
    }

    /// <summary>Opens the link of the active cell.</summary>
    public void OpenLink()
    {
        if (_state is not null && LinkAt(Selection!.Active) is { } link) FollowLink(link);
    }

    // ───────────── choices ─────────────

    private Button? _dropDown;
    private DataValidation? _listFor;

    /// <summary>The arrow beside a cell whose values come from a list; only the active cell has it, as in Excel.</summary>
    private void UpdateDropDown()
    {
        var a = Selection?.Active ?? default;
        var list = !_readOnly && !IsEditing && _state is not null && _surface.SelectedObject is null && Sheet!.State == LoadState.Ready
            && Sheet.ValidationAt(a.Row, a.Column) is { Kind: ValidationKind.List, DropDown: true };
        if (!list)
        {
            if (_dropDown is not null) _dropDown.Visibility = Visibility.Collapsed;
            if (_listFor is not null)
            {
                _listFor = null;
                _suggest.Close();
            }
            return;
        }
        if (_dropDown is null)
        {
            _dropDown = Kit.Flat(FormulaBar.Chevron(), null, () => OpenDropDown(), 20, 20);
            _dropDown.Template = Kit.Template("""
                <ControlTemplate TargetType="Button">
                    <Border x:Name="B" CornerRadius="4" BorderThickness="1" Background="{DynamicResource Brush.Surface}" BorderBrush="{DynamicResource Brush.BorderStrong}">
                    <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
                    <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True">
                    <Setter TargetName="B" Property="Background" Value="{DynamicResource Brush.SurfaceHover}"/></Trigger></ControlTemplate.Triggers>
                </ControlTemplate>
                """);
            _overlay.Children.Add(_dropDown);
            _surface.ViewChanged += PlaceDropDown;
        }
        _dropDown.Visibility = Visibility.Visible;
        PlaceDropDown();
    }

    private void PlaceDropDown()
    {
        if (_dropDown is not { Visibility: not Visibility.Collapsed } b || _state is null) return;
        var a = Selection!.Active;
        var pixels = _surface.CellRect(_state.Content.MergeAt(a.Row, a.Column) ?? new CellRange(a));
        var l = _surface.Layout;
        var seen = pixels.Bottom > l.RowTrackOf(a.Row).Start && pixels.Y < l.RowTrackOf(a.Row).End && pixels.Right >= l.ColumnTrackOf(a.Column).Start && pixels.Right < l.ColumnTrackOf(a.Column).End;
        b.Visibility = seen ? Visibility.Visible : Visibility.Hidden;
        var cell = _surface.ToDips(pixels);
        b.Height = Math.Clamp(cell.Height, 14, 22);
        Canvas.SetLeft(b, Mirrored ? cell.X - b.Width - 3 : cell.Right + 3);
        Canvas.SetTop(b, cell.Bottom - b.Height);
    }

    /// <summary>Alt + Down: the list of the cell, or the texts of its column.</summary>
    private bool OpenDropDown()
    {
        if (_state is null || _readOnly) return false;
        if (_suggest.IsOpen)
        {
            _suggest.Close();
            return true;
        }
        var a = Selection!.Active;
        var sheet = Sheet!;
        List<Suggestion> items;
        if (sheet.ValidationAt(a.Row, a.Column) is { Kind: ValidationKind.List } v)
        {
            items = [.. Editor.ListValues(sheet, v, a).Select(x => new Suggestion(x.Text, Tag: x.Value))];
            _listFor = v;
        }
        else
        {
            items = [.. TextsOfColumn(sheet, a).Order(StringComparer.CurrentCultureIgnoreCase).Select(t => new Suggestion(t, Tag: CellValue.Of(t)))];
            _listFor = new DataValidation(ValidationKind.Any, default);
        }
        if (items.Count == 0)
        {
            _listFor = null;
            return true;
        }
        Reveal(a);
        _surface.UpdateLayout();
        var cell = _surface.ToDips(_surface.CellRect(_state.Content.MergeAt(a.Row, a.Column) ?? new CellRange(a)));
        var at = _surface.TransformToAncestor(this).TransformBounds(cell);
        var now = sheet.Text(a.Row, a.Column).Text;
        _suggest.Show(items, at, Math.Max(80, at.Width - 10), items.FindIndex(i => i.Text == now));
        return true;
    }

    private void ChooseFromList(Suggestion s)
    {
        _listFor = null;
        _suggest.Close();
        var a = Selection!.Active;
        if (IsLocked(Sheet!, a))
        {
            Say("error.protected");
            return;
        }
        Try(() =>
        {
            if (s.Tag is CellValue { Kind: ValueKind.Number or ValueKind.Bool } v) Editor.SetValue(Sheet!, a.Row, a.Column, v);
            else Editor.SetInput(Sheet!, a.Row, a.Column, s.Text);
        });
        Focus();
    }

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        base.OnPreviewKeyDown(e);
        // keys for an open list of a cell that is not being edited
        if (IsEditing || _listFor is null || !_suggest.IsOpen) return;
        switch (e.Key)
        {
            case Key.Escape: _suggest.Close(); break;
            case Key.Enter or Key.Tab when _suggest.Selected is { } chosen: ChooseFromList(chosen); break;
            default:
                if (_suggest.Move(e.Key)) break;
                _suggest.Close();
                return;
        }
        e.Handled = true;
    }

    protected override void OnPreviewMouseDown(MouseButtonEventArgs e)
    {
        base.OnPreviewMouseDown(e);
        if (!IsEditing && _suggest.IsOpen && e.OriginalSource is not DependencyObject { } source | (_dropDown?.IsMouseOver ?? false) == false) _suggest.Close();
        CloseOffer();
    }

    private void ClosePopups()
    {
        _suggest.Close();
        _hint.IsOpen = false;
        CloseOffer();
        CloseCard();
        _filterPopup?.Close();
        _pivotFilter?.Close();
    }

    /// <summary>Whether a typed value may stay; a rule that forbids it is explained, softer ones ask.</summary>
    private bool Allowed(EditSession s, string text)
    {
        if (s.Sheet.ValidationAt(s.Cell.Row, s.Cell.Column) is not { ShowError: true } || FormulaAssist.IsFormula(text)) return true;
        var value = InputParser.Parse(text, _book!.Styles.FormatOf(s.Sheet.StyleId(s.Cell.Row, s.Cell.Column)), _book.Culture, _book.Date1904).Value;
        if (Editor.BrokenValidation(s.Sheet, s.Cell.Row, s.Cell.Column, value) is not { } broken) return true;
        var why = broken.Error is { Length: > 0 } own ? own : _l["error.validation"];
        if (broken.Alert == ValidationAlert.Stop)
        {
            Message?.Invoke(broken.ErrorTitle is { Length: > 0 } title ? title + ": " + why : why, true);
            ActiveBox.SelectAll();
            return false;
        }
        Message?.Invoke(why, true); // a warning or a hint: the value stays
        return true;
    }

    // ───────────── filters ─────────────

    private FilterPopup? _filterPopup;

    /// <summary>The filter arrow of a cell, when the point is on it.</summary>
    private (Worksheet Sheet, SheetTable? Table, int Column, Rect Place)? FilterButtonAt(CellRef cell, Point pixels)
    {
        var sheet = Sheet!;
        var table = sheet.Tables.Count > 0 ? sheet.TableAt(cell.Row, cell.Column) : null;
        var filter = table is { HasHeader: true, Filter: { } own } && cell.Row == table.Range.Top ? own : null;
        if (filter is null)
        {
            table = null;
            filter = sheet.Filter is { } f && cell.Row == f.Range.Top && cell.Column >= f.Range.Left && cell.Column <= f.Range.Right ? f : null;
        }
        if (filter is null || ((IEnumerable<FilterColumn>)filter.Columns).Any(c => c.HideButton && c.Column == cell.Column - filter.Range.Left)) return null;
        var r = _surface.CellRect(new CellRange(cell));
        var unit = BandPainter.LineUnit(_surface.Scale);
        var button = CellMarks.FilterButtonRect(new Rect(r.X, r.Y, Math.Max(0, r.Width - unit), Math.Max(0, r.Height - unit)), _surface.Scale);
        return pixels.X >= 0 && !button.Contains(pixels) ? null : (sheet, table, cell.Column - filter.Range.Left, _surface.ToDips(button));
    }

    private void OpenFilter(Worksheet sheet, SheetTable? table, int column, Rect place)
    {
        if (sheet.State != LoadState.Ready || IsEditing) return;
        var filter = (table is null ? sheet.Filter : table.Filter)!;
        _filterPopup?.Close();
        _filterPopup = new FilterPopup(_l, _book!, sheet, table, filter, column, _surface, place)
        {
            IsReadOnly = _readOnly,
            Apply = criteria => Try(() => Editor.SetFilterCriteria(sheet, table, column, criteria)),
            Sort = descending => SortCells(filter.Range, [new SortKey(filter.Range.Left + column, descending)], hasHeader: true),
        };
        _filterPopup.Window.Closed += (_, _) =>
        {
            // back to the sheet, unless the click that closed it went somewhere else
            if (!_disposed && (Keyboard.FocusedElement is null or Window || _filterPopup is { } p && p.Window.Child.IsKeyboardFocusWithin)) Focus();
        };
        _filterPopup.Open();
    }

    // ───────────── context menu ─────────────

    private void OnRightDown(object sender, MouseButtonEventArgs e)
    {
        if (_surface.Overlay is not null)
        {
            if (_state is not null) PressOverlay(e.GetPosition(_surface), MouseButton.Right);
            e.Handled = true;
            return;
        }
        if (_state is null) return;
        if (IsEditing && !CommitEdit()) return;
        Focus();
        var p = _surface.ToPixels(e.GetPosition(_surface));
        if (_text is not null)
        {
            if (PressInText(p, clicks: 0, extend: false)) return;
            LeaveText();
        }
        var hit = _surface.Layout.Hit(p.X, p.Y, 0);
        var s = Selection!;
        if (hit.Zone == Geometry.Zone.Cell && _surface.ObjectAt(p).Item is { } item)
        {
            SelectObject(item);
            return;
        }
        _surface.SelectedObject = null;
        // inside the selection it stays; elsewhere the click selects first
        switch (hit.Zone)
        {
            case Geometry.Zone.Cell when !s.Contains(hit.Row, hit.Column): s.Select(new CellRef(hit.Row, hit.Column)); break;
            case Geometry.Zone.ColumnHeading or Geometry.Zone.ColumnEdge when !s.Ranges.Any(r => SelectionModel.IsWholeColumns(r) && hit.Column >= r.Left && hit.Column <= r.Right):
                SelectLine(new CellRange(0, hit.Column, CellRef.MaxRows - 1, hit.Column), new CellRef(0, hit.Column), false, false, columns: true);
                break;
            case Geometry.Zone.RowHeading or Geometry.Zone.RowEdge when !s.Ranges.Any(r => SelectionModel.IsWholeRows(r) && hit.Row >= r.Top && hit.Row <= r.Bottom):
                SelectLine(new CellRange(hit.Row, 0, hit.Row, CellRef.MaxColumns - 1), new CellRef(hit.Row, 0), false, false, columns: false);
                break;
        }
    }

    private void OnContextMenu(object sender, ContextMenuEventArgs e)
    {
        if (_state is null || IsEditing || Overlay is not null)
        {
            e.Handled = true;
            return;
        }
        CloseHover();
        var menu = _surface.ContextMenu!;
        menu.Items.Clear();
        if (_picking is not null) return;
        foreach (var i in _text is not null ? TextMenu() : _surface.SelectedObject is { } d ? ObjectMenu(d) : PivotMenu() ?? CellMenu()) menu.Items.Add(i);
        e.Handled = menu.Items.Count == 0;
    }

    private string? Keys(string command, string usual) => _l.Keys?.Invoke(command) ?? usual;

    /// <summary>Right click on cells, whole rows or whole columns.</summary>
    internal List<object> CellMenu()
    {
        var can = !_readOnly;
        var rows = WholeRows;
        var a = Selection!.Active;
        var sheet = Sheet!;
        List<object> m = [Item("cut", Cut, Keys("cut", "Ctrl+X"), can), Item("copy", Copy, Keys("copy", "Ctrl+C")), Item("paste", () => Paste(), Keys("paste", "Ctrl+V"), CanPaste)];
        var special = new MenuItem { Header = _l["paste.special"], IsEnabled = CanPaste };
        foreach (var (id, kind) in new[] { ("paste.values", PasteKind.Values), ("paste.formulas", PasteKind.Formulas), ("paste.formats", PasteKind.Formats),
            ("paste.transpose", PasteKind.Transposed), ("paste.text", PasteKind.Text) })
            special.Items.Add(Item(id, () => Paste(kind), kind == PasteKind.Values ? Keys("pasteText", "Ctrl+Shift+V") : null));
        special.Items.Add(Item("paste.links", () => Paste(PasteKind.Links), null, HoldsOwnCells));
        special.Items.Add(new Separator());
        special.Items.Add(Item("paste.more", () => RequestDialog("paste.dialog")));
        m.Add(special);
        m.Add(new Separator());
        m.Add(Item(rows switch { true => "insert.rows", false => "insert.columns", _ => "insert" }, InsertSelected, Keys("insertCells", "Ctrl++"), can));
        m.Add(Item(rows switch { true => "delete.rows", false => "delete.columns", _ => "delete" }, DeleteSelected, Keys("deleteCells", "Ctrl+-"), can));
        m.Add(Item("clear", () => ClearSelected(ClearParts.Contents), "Del", can));
        m.Add(new Separator());
        if (rows is { } whole)
        {
            m.Add(Item(whole ? "rowHeight" : "columnWidth", () => RequestDialog(whole ? "rowHeight" : "columnWidth"), null, can));
            m.Add(Item("autofit", () =>
            {
                if (whole) SetRowHeight(null);
                else SetColumnWidth(null);
            }, null, can));
            m.Add(Item("hide", () => HideSelected(whole, true), null, can));
            m.Add(Item("unhide", () => HideSelected(whole, false), null, can));
            m.Add(Item("group", () => GroupSelected(1), null, can));
            m.Add(Item("ungroup", () => GroupSelected(-1), null, can && Lines(whole).Any(x => (whole ? sheet.RowOutline(x.First) : sheet.Column(x.First)?.Outline ?? 0) > 0)));
        }
        else
        {
            var sort = new MenuItem { Header = _l["sort"], IsEnabled = can };
            sort.Items.Add(Item("sort.asc", () => Sort(false)));
            sort.Items.Add(Item("sort.desc", () => Sort(true)));
            m.Add(sort);
            var filter = new MenuItem { Header = _l["filter"], IsEnabled = can };
            filter.Items.Add(Item("filter", ToggleFilter, Keys("filter", "Ctrl+Shift+L")));
            filter.Items.Add(Item("filter.byValue", () => FilterByCell(color: false)));
            filter.Items.Add(Item("filter.byColor", () => FilterByCell(color: true), null, FillOf(a) is not null));
            m.Add(filter);
            m.Add(new Separator());
            var talk = sheet.ThreadAt(a.Row, a.Column).Count > 0;
            var note = !talk && sheet.NoteAt(a.Row, a.Column) is not null;
            m.Add(Item(talk ? "comment.answer" : note ? "comment.edit" : "comment.new", () => RequestDialog("comment"), Keys("comment", "Shift+F2"), can));
            if (note || talk) m.Add(Item("comment.delete", () => ClearSelected(ClearParts.Notes), null, can));
            if (note)
            {
                var keep = Item("comment.keep", () => Try(() => Editor.SetNoteVisible(sheet, a, !sheet.NoteAt(a.Row, a.Column)!.Visible)), null, can);
                keep.IsChecked = sheet.NoteAt(a.Row, a.Column)!.Visible;
                m.Add(keep);
            }
            if (LinkAt(a) is not null)
            {
                m.Add(Item("link.open", OpenLink));
                m.Add(Item("link.remove", () => Try(() => Editor.RemoveHyperlinks(sheet, new CellRange(a))), null, can));
            }
            else m.Add(Item("link.new", () => RequestDialog("link"), Keys("link", "Ctrl+K"), can));
            m.Add(Item("dropdown", () => OpenDropDown(), "Alt+↓", can));
        }
        m.Add(new Separator());
        if (((IEnumerable<CellRange>)sheet.Merges).Any(x => x.Intersects(Selection.Current))) m.Add(Item("unmergeFill", UnmergeAndFill, null, can));
        else if (rows is null && Selection.Current is { Rows: 1, Columns: > 1 }) m.Add(Item("centerTitle", CenterTitle, null, can));
        if (sheet.Value(a.Row, a.Column).IsError) m.Add(Item("error.source", GoToErrorSource));
        m.Add(Item("format", () => RequestDialog("formatCells"), Keys("formatCells", "Ctrl+1"), can));
        return m;
    }

    private List<object> ObjectMenu(SheetDrawing d)
    {
        if (Pivoting.SlicerArt.Is(d)) return SlicerMenu(d);
        var can = !_readOnly;
        List<object> m = [];
        if (HoldsText(d))
        {
            m.Add(Item("object.text", () => BeginText(d), "F2", can));
            var fits = Item("object.fit", ToggleTextFit, null, can && FitsText is not null);
            fits.IsChecked = FitsText == true;
            m.Add(fits);
        }
        if (d.Kind == DrawingKind.Chart) m.Add(Item("chart.data", () => RequestDialog("chartData"), null, can));
        if (d.Kind == DrawingKind.Picture)
        {
            m.Add(Item("picture.replace", () => RequestDialog("replacePicture"), null, can));
            m.Add(Item("picture.crop", CropObject, null, can));
            m.Add(Item("picture.reset", ResetPicture, null, can));
        }
        if (_surface.CanTurn(d))
        {
            if (m.Count > 0) m.Add(new Separator());
            m.Add(Item("object.right", () => RotateObject(90), null, can));
            m.Add(Item("object.left", () => RotateObject(-90), null, can));
            m.Add(Item("object.flipH", () => FlipObject(vertical: false), null, can));
            m.Add(Item("object.flipV", () => FlipObject(vertical: true), null, can));
        }
        if (m.Count > 0) m.Add(new Separator());
        m.Add(Item("object.front", () => OrderObject(true), null, can));
        m.Add(Item("object.back", () => OrderObject(false), null, can));
        var locked = Item("object.lock", ToggleObjectLock, null, can);
        locked.IsChecked = SheetSurface.StateOf(d).Locked;
        m.Add(locked);
        m.Add(Item("object.alt", () => RequestDialog("altText"), null, can));
        m.Add(new Separator());
        m.Add(Item("object.delete", () => DeleteObject(d), "Del", can));
        return m;
    }

    private SheetColor? FillOf(CellRef c) => Sheet!.Style(c.Row, c.Column).Fill is { Pattern: not FillPattern.None, Gradient: null } f ? f.Foreground : null;

    /// <summary>Shows only the rows that have the active cell's value (or color) in its column.</summary>
    private void FilterByCell(bool color)
    {
        var a = Selection!.Active;
        var sheet = Sheet!;
        var text = sheet.Text(a.Row, a.Column).Text.Trim();
        Try(() =>
        {
            using var _ = Editor.Group("Edit.Filter");
            var table = sheet.TableAt(a.Row, a.Column);
            if ((table is null ? sheet.Filter : table.Filter) is null || table is null && !sheet.Filter!.Range.Contains(a.Row, a.Column))
            {
                if (table is null && sheet.Filter is not null) Editor.ToggleFilter(sheet, sheet.Filter.Range);
                Editor.ToggleFilter(sheet, new CellRange(a));
                table = sheet.TableAt(a.Row, a.Column);
            }
            if ((table is null ? sheet.Filter : table.Filter) is not { } filter) return;
            Editor.SetFilterCriteria(sheet, table, a.Column - filter.Range.Left, color && FillOf(a) is { } c ? new ColorFilter(c, Font: false) : text.Length == 0
                ? new ValueFilter(default, Blanks: true) : DayOf(a) is { } d ? new ValueFilter(default, Blanks: false, new[] { new DateGroup("day", d.Year, d.Month, d.Day) })
                    : new ValueFilter(new[] { text }, Blanks: false));
        });
    }

    /// <summary>The day in a cell that is shown as a date.</summary>
    private DateTime? DayOf(CellRef c) => Sheet!.Value(c.Row, c.Column) is { Kind: ValueKind.Number } n
        && _book!.Styles.FormatOf(Sheet.StyleId(c.Row, c.Column)) is { IsDate: true, Category: FormatCategory.Date } ? SheetDates.FromSerial(n.Number, _book.Date1904) : null;
}
