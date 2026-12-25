using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>
/// Selecting a range for a form: the form makes room for a small bar over the sheet, which shows what is selected. Mouse, arrows, sheet
/// tabs work as always; Enter takes the selection, Esc gives up, and then the form comes back.
/// </summary>
public sealed partial class WorkbookView
{
    private sealed record Picking(Border Bar, TextBlock Address, Worksheet Home, CellRange[] Selection, CellRef Active, Action<string?> Done);

    private Picking? _picking;

    /// <summary>A range is being selected for a form.</summary>
    internal bool IsPicking => _picking is not null;

    internal string? PickedText => _picking?.Address.Text;

    private void PickRange(string title, string start, Action<string?> done)
    {
        if (_state is not { } s) return;
        EndPick(false);
        var home = s.Content.Sheet;
        CellRange[] before = [.. s.Selection.Ranges];
        var active = s.Selection.Active;
        var address = Kit.Label("", "AccentText");
        address.FontWeight = FontWeights.SemiBold;
        AutomationProperties.SetLiveSetting(address, AutomationLiveSetting.Polite);
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        row.Children.Add(Kit.Label(title.TrimEnd(':') + ":", "TextDim"));
        address.Margin = new Thickness(8, 0, 14, 0);
        row.Children.Add(address);
        var ok = Kit.Primary(_l["ok"], () => EndPick(true));
        var no = Kit.Secondary(_l["cancelButton"], () => EndPick(false));
        (ok.Margin, ok.Focusable, no.Focusable) = (new Thickness(0, 0, 6, 0), false, false);
        row.Children.Add(ok);
        row.Children.Add(no);
        var bar = Kit.Panel(row, 8);
        (bar.HorizontalAlignment, bar.VerticalAlignment, bar.Margin) = (HorizontalAlignment.Center, VerticalAlignment.Top, new Thickness(0, 14, 0, 0));
        AutomationProperties.SetName(bar, title);
        _picking = new Picking(bar, address, home, before, active, done);
        _area.Children.Add(bar);
        OfficeMotion.Appear(bar, -8);
        if (Typed(start) is { } now)
        {
            ShowSheet(now.Sheet);
            Selection!.Select(now.Range);
            Reveal(now.Range.TopLeft);
        }
        TellPick();
        Focus();
    }

    /// <summary>The selection moved.</summary>
    private void TellPick()
    {
        if (_picking is { } p && _state is { } s) p.Address.Text = s.Content.IsChart ? "" : WorkbookEditor.SheetRef(s.Content.Sheet, s.Selection.Current);
    }

    internal void EndPick(bool take)
    {
        if (_picking is not { } p) return;
        var chosen = take && p.Address.Text.Length > 0 ? p.Address.Text : null;
        _picking = null;
        _area.Children.Remove(p.Bar);
        if (_disposed || _book is null) return;
        if (p.Home.Index >= 0)
        {
            ShowSheet(p.Home);
            Selection!.Select(p.Selection, p.Active);
        }
        p.Done(chosen);
    }

    /// <summary>Keys that belong to the bar.</summary>
    private bool PickKey(Key key)
    {
        if (_picking is null || key is not (Key.Enter or Key.Escape)) return false;
        EndPick(key == Key.Enter);
        return true;
    }
}
