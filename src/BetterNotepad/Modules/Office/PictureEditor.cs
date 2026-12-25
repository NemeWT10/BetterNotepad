using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Imaging;
using BetterNotepad.Modules.Imaging;
using BetterNotepad.UI;
using BetterNotepad.UI.Controls;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// The image tab's editor over the whole window for one picture of a document: crop, rotate, arrows, text, blur… "Done" gives
/// the edited picture back, Esc or "Cancel" nothing. The picture is a file in the cache folder while it is open.
/// </summary>
internal sealed class PictureEditor : Grid
{
    private readonly MainWindow _window;
    private readonly ImageViewer _viewer;
    private readonly string _file;
    private readonly TaskCompletionSource<byte[]?> _done = new();
    private bool _closing;

    private PictureEditor(MainWindow window, string file)
    {
        _window = window;
        _file = file;
        Focusable = true;
        FocusVisualStyle = null;
        SetResourceReference(BackgroundProperty, "Brush.Editor.Bg");
        RowDefinitions.Add(new RowDefinition { Height = new GridLength(52) });
        RowDefinitions.Add(new RowDefinition());

        var bar = new DockPanel { LastChildFill = false, Margin = new Thickness(20, 0, 14, 0) };
        var title = SettingsUi.Label(Loc.T("office.picture.title"), 15, "Brush.Text", FontWeights.SemiBold);
        title.SetResourceReference(TextBlock.FontFamilyProperty, "Font.Display");
        bar.Children.Add(title);
        var done = SettingsUi.Button(Loc.T("office.picture.done"), (_, _) => _ = FinishAsync(), "PrimaryButton", Glyphs.Checkmark, "picture.done");
        var cancel = SettingsUi.Button(Loc.T("common.cancel"), (_, _) => Close(null), "GhostButton", id: "picture.cancel");
        foreach (var b in new[] { done, cancel })
        {
            b.VerticalAlignment = VerticalAlignment.Center;
            b.Margin = new Thickness(8, 0, 0, 0);
            DockPanel.SetDock(b, Dock.Right);
            bar.Children.Add(b);
        }
        var back = new Border { Child = bar, BorderThickness = new Thickness(0, 0, 0, 1) };
        back.SetResourceReference(Border.BackgroundProperty, "Brush.Chrome");
        back.SetResourceReference(Border.BorderBrushProperty, "Brush.Border");
        Children.Add(back);

        _viewer = new ImageViewer(new ImagingOptions { Labels = ImagingStrings.Labels(), AnimationsEnabled = () => Motion.I.Enabled, WheelZooms = false, ShowInfo = false, ShowInfoButton = false });
        SetRow(_viewer, 1);
        Children.Add(_viewer);
        _viewer.LoadFailed += ex =>
        {
            _window.Toasts.Show(Loc.T("office.picture.failed", ex.Message), ToastKind.Error);
            Close(null);
        };
        // leaving the edit mode of the viewer (its own Esc or "Done") means being done here
        _viewer.EditingChanged += () =>
        {
            if (!_viewer.IsEditing && !_closing) _ = FinishAsync();
        };
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Escape || _viewer.Tool != EditTool.None) return;
            e.Handled = true;
            Close(null);
        };
    }

    internal ImageViewer Viewer => _viewer;

    /// <summary>The editor open in a window (tests and snapshots).</summary>
    internal static PictureEditor? In(MainWindow w) => w.OverlayLayer.Children.OfType<PictureEditor>().FirstOrDefault();

    public static async Task<byte[]?> EditAsync(MainWindow window, byte[] picture)
    {
        if (In(window) is not null) return null;
        var file = Path.Combine(OfficeBackup.CopyDir, "picture-" + Guid.NewGuid().ToString("N") + ".img");
        PictureEditor? editor = null;
        try
        {
            Directory.CreateDirectory(OfficeBackup.CopyDir);
            await File.WriteAllBytesAsync(file, picture);
            editor = new PictureEditor(window, file);
            window.OverlayLayer.Children.Add(editor);
            Motion.Appear(editor, rise: 14, fromScale: 0.98, ms: 240);
            editor.UpdateLayout();
            await editor._viewer.OpenAsync(file);
            if (!editor._closing)
            {
                editor._viewer.BeginEdit();
                Keyboard.Focus(editor._viewer);
            }
            return await editor._done.Task;
        }
        finally
        {
            if (editor is not null)
            {
                window.OverlayLayer.Children.Remove(editor);
                editor._viewer.Dispose();
            }
            OfficeBackup.TryDelete(file);
            window.ActiveView?.FocusContent();
        }
    }

    internal async Task FinishAsync()
    {
        if (_closing) return;
        if (!_viewer.IsModified)
        {
            Close(null);
            return;
        }
        _closing = true;
        IsEnabled = false;
        var target = _file + ".out";
        try
        {
            // photos stay JPEG (a PNG of one is many times larger), everything else keeps its transparency
            var jpeg = _viewer.Info?.Format == "JPEG";
            await ImageExport.SaveAsync(_file, _viewer.Edits, target, jpeg ? ImageFileFormat.Jpeg : ImageFileFormat.Png, 92);
            _done.TrySetResult(await File.ReadAllBytesAsync(target));
        }
        catch (Exception ex)
        {
            Log.Warn($"office: picture editor: {ex.Message}");
            _window.Toasts.Show(Loc.T("office.picture.failed", ex.Message), ToastKind.Error);
            _done.TrySetResult(null);
        }
        finally
        {
            OfficeBackup.TryDelete(target);
        }
    }

    internal void Close(byte[]? result)
    {
        if (_closing) return;
        _closing = true;
        _done.TrySetResult(result);
    }
}
