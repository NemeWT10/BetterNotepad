using System.IO;
using BetterNotepad.Core;

namespace BetterNotepad;

public static class Program
{
    public static SingleInstance? Instance { get; private set; }

    public static string[] Args { get; private set; } = [];

    [STAThread]
    public static int Main(string[] args)
    {
        // elevated helper for "save as administrator": copy one file and exit, no UI, no single-instance
        if (args.Contains(ElevatedSave.Flag, StringComparer.Ordinal)) return ElevatedSave.Helper(args);

        // worker that converts one old .doc / .xls file and exits: no UI, no single-instance, no modules
        if (args.Contains(Modules.Office.OfficeWorker.Flag, StringComparer.Ordinal)) return Modules.Office.OfficeWorker.Run(args);

        var testMode = args.Contains("--test-mode", StringComparer.OrdinalIgnoreCase);
        string? home = null;
        var files = new List<string>();
        for (var i = 0; i < args.Length; i++)
        {
            var a = args[i];
            if (a.Equals("--data-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) home = args[++i];
            else if (a.Equals("--restarted-from", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) i++; // value is a pid, not a file
            else if (a.StartsWith("--", StringComparison.Ordinal)) continue;
            else files.Add(a);
        }

        AppEnv.Init(testMode, home);
        Args = files.Select(f => Path.IsPathRooted(f) ? f : Path.GetFullPath(f)).ToArray();

        // the daily update check of the light tray mode: ask, answer with the exit code, no UI, no single-instance
        if (args.Contains(Modules.Sys.UpdateService.CheckFlag, StringComparer.OrdinalIgnoreCase)) return Modules.Sys.UpdateService.CheckInOwnProcess();

        // system module: --restarted-from <pid> (wait for the old process), --uninstall, --quit
        if (Modules.Sys.SystemModule.HandleStartupFlags(args, out var exitCode)) return exitCode;

        Instance = new SingleInstance(AppEnv.InstanceKey);
        if (!Instance.IsPrimary)
        {
            // an older version is running (e.g. still in the tray after the exe was replaced by hand): it must not keep
            // answering for the new one — it is asked to quit, which keeps its session, and this copy takes its place
            if (InstanceInfo.RunningIsOlder() && TakeOver())
            {
                Log.Info($"took over from an older running version (this is {InstanceInfo.Mine})");
            }
            // second launch: hand the files to the running app and exit before loading any UI
            else if (Instance.SendToPrimary(Args)) return 0;
        }
        if (Instance.IsPrimary) InstanceInfo.Write();

        UnpackedFiles.LookAfter();

        // autostart with Windows: wait in the tray without loading the program; it starts here when it is first needed
        if (Modules.Sys.TrayStub.ShouldRun(args) && !Modules.Sys.TrayStub.Run())
        {
            InstanceInfo.Clear();
            Instance.Dispose();
            return 0;
        }
        return RunApp();
    }

    /// <summary>
    /// Asks the running copy to quit and waits until this process can be the one instance. False: it did not go away in
    /// time (<see cref="Instance"/> is then a second instance again and hands over as usual).
    /// </summary>
    private static bool TakeOver()
    {
        if (!Instance!.SendToPrimary(["--quit"])) return false;
        var deadline = DateTime.UtcNow.AddSeconds(15);
        while (true)
        {
            Instance.Dispose(); // an open handle would keep the other copy's lock alive
            Thread.Sleep(200);
            Instance = new SingleInstance(AppEnv.InstanceKey);
            if (Instance.IsPrimary) return true;
            if (DateTime.UtcNow > deadline) return false;
        }
    }

    private static int RunApp()
    {
        var app = new App();
        app.InitializeComponent();
        return app.Run();
    }
}
