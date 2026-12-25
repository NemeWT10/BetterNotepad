using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Media;

namespace BetterNotepad.UI.Controls;

/// <summary>
/// A screen reader or any other program that uses UI Automation may keep what it was given of a window for as long as it likes. For most elements WPF
/// gives out something that does not hold them, but items of lists (the margins of the editor are such a list, the sheets of a workbook too) are held, and
/// with one of them a whole closed tab and its file. So Windows is told to let go of these when a tab closes. Costs nothing while nobody asks.
/// </summary>
internal static class AutomationRelease
{
    public static void LetGo(FrameworkElement view)
    {
        try
        {
            Access? access = null;
            Elements(view, ref access);
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException or DllNotFoundException or EntryPointNotFoundException or System.Windows.Automation.ElementNotAvailableException)
        {
            Core.Log.Warn("automation: a closed tab could not be disconnected: " + ex.Message);
        }
    }

    private static void Elements(DependencyObject at, ref Access? access)
    {
        if (at is UIElement e && UIElementAutomationPeer.FromElement(e) is { } peer)
        {
            access ??= new Access();
            Items(peer, access, 0);
        }
        for (var i = VisualTreeHelper.GetChildrenCount(at) - 1; i >= 0; i--) Elements(VisualTreeHelper.GetChild(at, i), ref access);
    }

    private static void Items(AutomationPeer peer, Access access, int depth)
    {
        if (depth > 40 || peer.GetChildren() is not { } children) return;
        foreach (var child in children)
        {
            // (elements have their turn by themselves)
            if (child is UIElementAutomationPeer or ContentElementAutomationPeer or UIElement3DAutomationPeer) continue;
            if (access.ProviderOf(child) is { } provider) _ = UiaDisconnectProvider(provider);
            Items(child, access, depth + 1);
        }
    }

    /// <summary>The way to what Windows was given is open to peers only.</summary>
    private sealed class Access() : FrameworkElementAutomationPeer(new FrameworkElement())
    {
        public IRawElementProviderSimple? ProviderOf(AutomationPeer peer) => ProviderFromPeer(peer);
    }

#pragma warning disable SYSLIB1054 // an interface of WPF's own interop
    [DllImport("UIAutomationCore.dll")]
    private static extern int UiaDisconnectProvider([MarshalAs(UnmanagedType.Interface)] IRawElementProviderSimple provider);
#pragma warning restore SYSLIB1054
}
