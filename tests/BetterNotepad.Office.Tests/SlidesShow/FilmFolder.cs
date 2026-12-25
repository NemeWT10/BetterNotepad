using System.Diagnostics;
using System.Runtime.InteropServices;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>The folder a test lets films be written into: one of its own for every test, and what is said about it when something stays.</summary>
internal static class FilmFolder
{
    public static string New(string area) => Path.Combine(AppContext.BaseDirectory, area, Guid.NewGuid().ToString("N"));

    /// <summary>The check: the program has left no file. Only of use when it is done with them (<c>Gone</c>), before that there may be none yet.</summary>
    public static void IsEmpty(string folder)
    {
        var left = Files(folder);
        Assert.True(left.Length == 0, "The program has left films: " + string.Join("; ", left.Select(State)));
    }

    /// <summary>The clean-up after a test, no check: tried for a while, for a scanner of viruses may look at a file that has just been there.</summary>
    public static void Remove(string folder)
    {
        var since = Stopwatch.StartNew();
        while (true)
            try
            {
                if (Directory.Exists(folder)) Directory.Delete(folder, true);
                return;
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                if (since.Elapsed > TimeSpan.FromSeconds(60))
                    throw new IOException($"Only the clean-up of the test failed, not what it checks. After 60 s: {e.Message} In the folder: {(Files(folder) is { Length: > 0 } f ? string.Join("; ", f.Select(State)) : "no files")}", e);
                Thread.Sleep(50);
            }
    }

    private static string[] Files(string folder)
    {
        try
        {
            return Directory.GetFiles(folder);
        }
        catch (DirectoryNotFoundException)
        {
            return [];
        }
    }

    private static string State(string file) => $"{Path.GetFileName(file)}, {(new FileInfo(file) is { Exists: true } i ? i.Length + " bytes" : "gone by now")}, held by {Holders(file)}";

    /// <summary>Who has this file open, as Windows tells an installer: this process or the id of another one.</summary>
    private static string Holders(string file)
    {
        if (RmStartSession(out var session, 0, Guid.NewGuid().ToString("N")) != 0) return "nobody knows";
        try
        {
            uint count = 0;
            if (RmRegisterResources(session, 1, [file], 0, 0, 0, 0) != 0) return "nobody knows";
            var code = RmGetList(session, out var needed, ref count, null, out _);
            if (code == 0 && needed == 0) return "nobody";
            var all = new Info[needed + 4];
            count = (uint)all.Length;
            return RmGetList(session, out _, ref count, all, out _) != 0 ? "nobody knows" : string.Join(", ", all.Take((int)count).Select(static x => x.Id == Environment.ProcessId ? "this process" : "process " + x.Id));
        }
        finally
        {
            RmEndSession(session);
        }
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct Info
    {
        public int Id;
        public System.Runtime.InteropServices.ComTypes.FILETIME Started;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)] public string App;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)] public string Service;
        public int Kind;
        public uint Status, Session;
        [MarshalAs(UnmanagedType.Bool)] public bool Restartable;
    }

    [DllImport("rstrtmgr.dll", CharSet = CharSet.Unicode)]
    private static extern int RmStartSession(out uint session, int flags, string key);

    [DllImport("rstrtmgr.dll", CharSet = CharSet.Unicode)]
    private static extern int RmRegisterResources(uint session, uint files, string[] names, uint applications, nint apps, uint services, nint names2);

    [DllImport("rstrtmgr.dll")]
    private static extern int RmGetList(uint session, out uint needed, ref uint count, [In, Out] Info[]? all, out uint reasons);

    [DllImport("rstrtmgr.dll")]
    private static extern int RmEndSession(uint session);
}
