using System.Runtime.ExceptionServices;
using System.Windows.Threading;

namespace BetterNotepad.Office.Tests.Ribbon;

/// <summary>Runs a test on a thread of its own that WPF elements can live on; no window is ever made.</summary>
internal static class Sta
{
    public static void Run(Action test)
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            try
            {
                test();
            }
            catch (Exception ex)
            {
                error = ex;
            }
            finally
            {
                Dispatcher.CurrentDispatcher.InvokeShutdown();
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        if (error is not null) ExceptionDispatchInfo.Capture(error).Throw();
    }
}

/// <summary>The ribbon's measured widths and icons are kept in plain dictionaries of the UI thread: its tests run one after the other.</summary>
[CollectionDefinition(Name, DisableParallelization = true)]
public sealed class RibbonUi
{
    public const string Name = "ribbon";
}
