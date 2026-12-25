using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>
/// Puts the window of an input method (Japanese, Chinese, the emoji panel…) at the caret. WPF only does that for its own text boxes;
/// the finished text arrives as ordinary text input.
/// </summary>
internal sealed class InputWindow : IDisposable
{
    private const int WmImeStartComposition = 0x010D, WmImeComposition = 0x010F, WmInputLangChange = 0x0051, CfsPoint = 0x0002, CfsExclude = 0x0080;

    [StructLayout(LayoutKind.Sequential)]
    private struct Form
    {
        public int Index, Style, X, Y, Left, Top, Right, Bottom;
    }

    [DllImport("imm32.dll")]
    private static extern nint ImmGetDefaultIMEWnd(nint window);

    [DllImport("imm32.dll")]
    private static extern nint ImmGetContext(nint window);

    [DllImport("imm32.dll")]
    private static extern nint ImmAssociateContext(nint window, nint context);

    [DllImport("imm32.dll")]
    private static extern bool ImmReleaseContext(nint window, nint context);

    [DllImport("imm32.dll")]
    private static extern bool ImmSetCompositionWindow(nint context, ref Form form);

    [DllImport("imm32.dll")]
    private static extern bool ImmSetCandidateWindow(nint context, ref Form form);

    private readonly Visual _owner;
    private HwndSource? _source;
    private nint _window, _context, _before;
    private Rect _caret;

    public InputWindow(Visual owner) => _owner = owner;

    public void Focused()
    {
        Unfocused();
        if (PresentationSource.FromVisual(_owner) is not HwndSource s) return;
        _source = s;
        _window = ImmGetDefaultIMEWnd(0);
        if (_window == 0) return;
        _context = ImmGetContext(_window);
        if (_context == 0) return;
        _before = ImmAssociateContext(s.Handle, _context);
        s.AddHook(Hook);
        Place(_caret);
    }

    public void Unfocused()
    {
        if (_context != 0 && _source is { } s)
        {
            if (!s.IsDisposed)
            {
                s.RemoveHook(Hook);
                ImmAssociateContext(s.Handle, _before);
            }
            ImmReleaseContext(_window, _context);
        }
        _context = _window = _before = 0;
        _source = null;
    }

    /// <param name="caret">The caret in units of the owner.</param>
    public void Place(Rect caret)
    {
        _caret = caret;
        // while a window closes its content is gone before the keyboard focus is
        if (_context == 0 || caret.IsEmpty || _source is not { IsDisposed: false, CompositionTarget: { } target, RootVisual: { } root } || !root.IsAncestorOf(_owner)) return;
        var r = Rect.Transform(_owner.TransformToAncestor(root).TransformBounds(caret), target.TransformToDevice);
        var at = new Form { Style = CfsPoint, X = (int)r.X, Y = (int)r.Y };
        ImmSetCompositionWindow(_context, ref at);
        var list = new Form { Style = CfsExclude, X = (int)r.X, Y = (int)r.Bottom, Left = (int)r.Left, Top = (int)r.Top, Right = (int)r.Right + 1, Bottom = (int)r.Bottom };
        ImmSetCandidateWindow(_context, ref list);
    }

    private nint Hook(nint window, int message, nint w, nint l, ref bool handled)
    {
        if (message is WmImeStartComposition or WmImeComposition) Place(_caret);
        else if (message == WmInputLangChange) _owner.Dispatcher.BeginInvoke(() =>
        {
            if (_context != 0) Focused();
        });
        return 0;
    }

    public void Dispose() => Unfocused();
}
