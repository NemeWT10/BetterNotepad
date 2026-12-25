using System.Windows;

namespace BetterNotepad.Imaging;

/// <summary>Hooks for the render harness (BetterNotepad.Ui.Sample); not part of the app surface.</summary>
public sealed partial class ImageViewer
{
    internal void PushEdit(EditOp op) => _doc.Push(op);

    internal double RasterScale => _rasterScale;

    internal int ProxySideForTest => ProxySide();

    internal bool HasDetail => _detail is not null;

    internal Point ImageToStage(Point image) => ToScreen(image);

    internal void OpenStylePanel() => TogglePanel(_stylePanel, _styleButton);

    internal void OpenResizePanel() => TogglePanel(_resizePanel, _resizeButton);

    internal void SetSize(int index) => _sizeChips[index].IsChecked = true;

    internal void SetColor(int index) => _swatches[index].IsChecked = true;

    internal void TypeText(string text, bool commit = true)
    {
        _textInput.Text = text;
        if (commit) CommitText();
    }

    internal void ApplyCropForTest() => ApplyCrop();

    internal FrameworkElement ToolbarElement => _toolbar;

    internal Task WaitDetailAsync() => _detailTask ?? Task.CompletedTask;

    internal bool CropShown => _crop is not null && _tool == EditTool.Crop;

    internal bool StylePanelOpen => _stylePanel.Visibility == Visibility.Visible;

    internal FrameworkElement ToolbarHost => _toolbarBox;

    /// <summary>Compact: the toolbar as while the pointer is over the picture.</summary>
    internal void RevealToolbarForTest(bool over) => RevealCompactToolbar(over);
}
