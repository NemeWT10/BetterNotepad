using System.Windows.Threading;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>Work with WPF drawing and printing objects on a background thread of its own, which ends with the work.</summary>
internal static class StaTask
{
    public static Task Run(string name, Action work, CancellationToken ct)
    {
        var done = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try
            {
                work();
                done.TrySetResult();
            }
            catch (Exception ex)
            {
                // a cancelled print job may surface as whatever the spooler made of the exception
                if (ct.IsCancellationRequested) done.TrySetCanceled(ct);
                else done.TrySetException(ex);
            }
            finally
            {
                Dispatcher.FromThread(Thread.CurrentThread)?.InvokeShutdown();
            }
        }) { IsBackground = true, Name = name };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return done.Task;
    }
}
