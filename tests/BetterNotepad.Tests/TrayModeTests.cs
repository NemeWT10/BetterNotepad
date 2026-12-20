using BetterNotepad.Core;
using BetterNotepad.Modules.Sys;

namespace BetterNotepad.Tests;

/// <summary>The facts of the light tray mode (tray.state), the update schedule and the unpack folder of the single-file exe.</summary>
public class TrayModeTests
{
    // ───────────── tray.state ─────────────

    [Fact]
    public void State_round_trips()
    {
        var s = new TrayState
        {
            TrayEnabled = true,
            Windows = 1,
            SummonModifiers = 12,
            SummonKey = 78,
            GhostModifiers = 12,
            GhostKey = 71,
            SummonText = "Win+Shift+N",
            UpdateMode = "auto",
            LastCheckUtc = new DateTime(2026, 12, 20, 18, 30, 0, DateTimeKind.Utc),
        };
        var back = TrayState.Parse(s.Format());
        Assert.NotNull(back);
        Assert.True(back!.TrayEnabled);
        Assert.Equal(1, back.Windows);
        Assert.Equal((12u, 78u, 12u, 71u), (back.SummonModifiers, back.SummonKey, back.GhostModifiers, back.GhostKey));
        Assert.Equal("Win+Shift+N", back.SummonText);
        Assert.Equal("auto", back.UpdateMode);
        Assert.Equal(s.LastCheckUtc, back.LastCheckUtc);
        Assert.Equal(DateTimeKind.Utc, back.LastCheckUtc!.Value.Kind);
        Assert.Equal(s.Format(), back.Format());
    }

    [Fact]
    public void State_without_hotkeys_or_check()
    {
        var back = TrayState.Parse(new TrayState { TrayEnabled = false, Windows = 3, UpdateMode = "off" }.Format());
        Assert.NotNull(back);
        Assert.False(back!.TrayEnabled);
        Assert.Equal(3, back.Windows);
        Assert.Equal(0u, back.SummonKey);
        Assert.Equal("", back.SummonText);
        Assert.Null(back.LastCheckUtc);
    }

    [Fact]
    public void State_format_does_not_depend_on_the_culture()
    {
        var s = new TrayState { TrayEnabled = true, Windows = 12, LastCheckUtc = new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc) };
        var invariant = s.Format();
        using (new CultureScope("ar-SA")) Assert.Equal(invariant, s.Format());
        using (new CultureScope("pl-PL")) Assert.Equal(s.LastCheckUtc, TrayState.Parse(invariant)!.LastCheckUtc);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("tray=1\nwindows=1\nupdate=ask\n")] // no header
    [InlineData("BetterNotepad tray state 2\ntray=1\nwindows=1\nupdate=ask\n")] // another format
    [InlineData("BetterNotepad tray state 1\ntray=1\nupdate=ask\n")] // windows missing
    [InlineData("BetterNotepad tray state 1\ntray=1\nwindows=1\n")] // update mode missing
    [InlineData("BetterNotepad tray state 1\nwindows=1\nupdate=ask\n")] // tray missing
    [InlineData("BetterNotepad tray state 1\ntray=1\nwindows=x\nupdate=ask\n")]
    [InlineData("BetterNotepad tray state 1\ntray=1\nwindows=1\nupdate=ask\nsummon=12\n")]
    [InlineData("BetterNotepad tray state 1\ntray=1\nwindows=1\nupdate=ask\nlastCheck=-5\n")]
    [InlineData("BetterNotepad tray state 1\ntray=1\nwindows=1\nupdate=ask\nlastCheck=99999999999999999999\n")]
    public void State_that_is_not_complete_is_refused(string? text) => Assert.Null(TrayState.Parse(text));

    [Fact]
    public void State_reads_windows_line_ends_and_skips_what_it_does_not_know()
    {
        var s = TrayState.Parse("BetterNotepad tray state 1\r\ntray=1\r\nwindows=2\r\nfuture=thing\r\nnot a pair\r\nupdate=ask\r\nsummonText=Win+Shift+N\r\n");
        Assert.NotNull(s);
        Assert.Equal(2, s!.Windows);
        Assert.Equal("Win+Shift+N", s.SummonText);
        Assert.Equal("ask", s.UpdateMode);
    }

    // ───────────── the note of the running copy ─────────────

    [Fact]
    public void Instance_note_round_trips()
    {
        var text = InstanceInfo.Format(new Version(0, 7, 4, 0), 4242, 133800000000000000);
        var note = InstanceInfo.Parse(text);
        Assert.NotNull(note);
        Assert.Equal(new Version(0, 7, 4), note!.Value.Version);
        Assert.Equal(4242, note.Value.ProcessId);
        Assert.Equal(133800000000000000, note.Value.StartedFileTime);
        using (new CultureScope("ar-SA")) Assert.Equal(text, InstanceInfo.Format(new Version(0, 7, 4), 4242, 133800000000000000));
        Assert.Equal(new Version(1, 2, 0), InstanceInfo.Parse(InstanceInfo.Format(new Version(1, 2), 7, 9))!.Value.Version); // always three parts
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("version=0.7.4\npid=1\nstarted=1\n")] // no header
    [InlineData("BetterNotepad instance 2\nversion=0.7.4\npid=1\nstarted=1\n")] // another format
    [InlineData("BetterNotepad instance 1\npid=1\nstarted=1\n")]
    [InlineData("BetterNotepad instance 1\nversion=0.7.4\nstarted=1\n")]
    [InlineData("BetterNotepad instance 1\nversion=0.7.4\npid=1\n")]
    [InlineData("BetterNotepad instance 1\nversion=new\npid=1\nstarted=1\n")]
    [InlineData("BetterNotepad instance 1\nversion=0.7.4\npid=-3\nstarted=1\n")]
    public void Instance_note_that_is_not_complete_is_refused(string? text) => Assert.Null(InstanceInfo.Parse(text));

    [Fact]
    public void Running_copy_is_older()
    {
        var mine = new Version(0, 7, 4);
        Assert.True(InstanceInfo.IsOlder(null, mine)); // no note: a version from before notes existed
        Assert.True(InstanceInfo.IsOlder(new Version(0, 7, 3), mine));
        Assert.True(InstanceInfo.IsOlder(new Version(0, 6, 9), mine));
        Assert.False(InstanceInfo.IsOlder(new Version(0, 7, 4), mine)); // the same version hands over as always
        Assert.False(InstanceInfo.IsOlder(new Version(0, 8, 0), mine));
        Assert.False(InstanceInfo.IsOlder(new Version(1, 0, 0), mine));
    }

    // ───────────── update schedule ─────────────

    [Fact]
    public void Schedule()
    {
        var now = new DateTime(2026, 12, 20, 12, 0, 0, DateTimeKind.Utc);
        Assert.Equal(TimeSpan.FromSeconds(20), UpdateSchedule.NextDelay(null, now, default)); // never checked: soon after the start
        Assert.Equal(TimeSpan.FromSeconds(20), UpdateSchedule.NextDelay(now.AddDays(-3), now, default)); // overdue
        Assert.Equal(TimeSpan.FromHours(23), UpdateSchedule.NextDelay(now.AddHours(-1), now, default)); // the rest of the day
        Assert.Equal(UpdateSchedule.CheckInterval, UpdateSchedule.NextDelay(now.AddDays(5), now, default)); // clock jumped back: never longer than a day
        Assert.Equal(TimeSpan.FromHours(1), UpdateSchedule.NextDelay(now.AddDays(-3), now, now.AddHours(1))); // after a failure: an hour
    }

    // ───────────── unpack folder ─────────────

    [Theory]
    [InlineData(@"C:\Apps\BetterNotepad.exe", @"C:\Users\u\AppData\Local\Temp\.net\BetterNotepad\68WgMqoUo_RJ\", null, @"C:\Users\u\AppData\Local\Temp\.net\BetterNotepad\68WgMqoUo_RJ")]
    [InlineData(@"C:\Apps\BetterNotepad.exe", @"D:\x\extract\BetterNotepad\abc", @"D:\x\extract", @"D:\x\extract\BetterNotepad\abc")]
    [InlineData(@"C:\Apps\BetterNotepad.exe", @"D:\x\extract\BetterNotepad\abc", @"D:\x\extract\", @"D:\x\extract\BetterNotepad\abc")]
    [InlineData(@"C:\Apps\Renamed.exe", @"C:\T\.net\Renamed\abc\", null, @"C:\T\.net\Renamed\abc")]
    public void Unpack_folder_is_recognized(string exe, string appBase, string? extractBase, string expected)
        => Assert.Equal(expected, UnpackedFiles.Find(exe, appBase, extractBase));

    [Theory]
    [InlineData(@"C:\repo\bin\Release\BetterNotepad.exe", @"C:\repo\bin\Release\", null)] // dev build: the exe sits next to its libraries
    [InlineData(@"C:\Program Files\dotnet\dotnet.exe", @"C:\repo\bin\Release\net10.0-windows\win-x64\", null)] // run through dotnet
    [InlineData(@"C:\Apps\BetterNotepad.exe", @"C:\T\.net\Other\abc\", null)] // another program's folder
    [InlineData(@"C:\Apps\BetterNotepad.exe", @"C:\T\cache\BetterNotepad\abc\", null)] // not the host's base
    [InlineData(@"C:\Apps\BetterNotepad.exe", @"C:\T\cache\BetterNotepad\abc\", @"C:\elsewhere")]
    [InlineData(@"C:\Apps\BetterNotepad.exe", @"C:\BetterNotepad\", null)] // too shallow
    [InlineData(null, @"C:\T\.net\BetterNotepad\abc\", null)]
    [InlineData(@"C:\Apps\BetterNotepad.exe", null, null)]
    public void Other_layouts_are_left_alone(string? exe, string? appBase, string? extractBase)
        => Assert.Null(UnpackedFiles.Find(exe, appBase, extractBase));

    private static string Build(string root, string id, DateTime stampUtc, bool runtime = true)
    {
        var dir = Path.Combine(root, id);
        Directory.CreateDirectory(Path.Combine(dir, "sub"));
        if (runtime) File.WriteAllText(Path.Combine(dir, "coreclr.dll"), "x");
        File.WriteAllText(Path.Combine(dir, "sub", "lib.dll"), "y");
        Directory.SetLastWriteTimeUtc(dir, stampUtc);
        return dir;
    }

    [Fact]
    public void Sweep_removes_only_unused_builds()
    {
        using var temp = new TempDir();
        var now = DateTime.UtcNow;
        var own = Build(temp.Path, "own", now.AddDays(-30));
        var stale = Build(temp.Path, "stale", now.AddDays(-8));
        var recent = Build(temp.Path, "recent", now.AddDays(-6));
        var foreign = Build(temp.Path, "foreign", now.AddDays(-90), runtime: false); // not an unpacked build: not ours to touch
        var leftover = Build(temp.Path, "gone.remove", now); // a removal that did not finish last time
        var file = temp.File("a file.txt");
        File.WriteAllText(file, "z");

        var removed = UnpackedFiles.Sweep(temp.Path, own, now);

        Assert.Equal(new[] { leftover, stale }.OrderBy(x => x), removed.OrderBy(x => x));
        Assert.True(Directory.Exists(own));
        Assert.False(Directory.Exists(stale));
        Assert.False(Directory.Exists(leftover));
        Assert.True(Directory.Exists(recent));
        Assert.True(Directory.Exists(foreign));
        Assert.True(File.Exists(file));
        Assert.True(now - Directory.GetLastWriteTimeUtc(own) < TimeSpan.FromMinutes(1)); // stamped as used now
    }

    [Fact]
    public void Sweep_leaves_a_build_somebody_runs_from()
    {
        using var temp = new TempDir();
        var now = DateTime.UtcNow;
        var own = Build(temp.Path, "own", now);
        var running = Build(temp.Path, "running", now.AddDays(-60));
        // a running copy keeps its files open, as Hold does
        using (File.OpenHandle(Path.Combine(running, "sub", "lib.dll"), FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            Assert.Empty(UnpackedFiles.Sweep(temp.Path, own, now));
            Assert.True(File.Exists(Path.Combine(running, "coreclr.dll")));
            Assert.True(File.Exists(Path.Combine(running, "sub", "lib.dll")));
            Assert.False(Directory.Exists(running + ".remove"));
        }
        Assert.Single(UnpackedFiles.Sweep(temp.Path, own, now)); // closed: gone at the next start
        Assert.False(Directory.Exists(running));
    }

    [Fact]
    public void Held_files_cannot_be_deleted_but_can_be_read()
    {
        using var temp = new TempDir();
        var dir = Build(temp.Path, "build", DateTime.UtcNow);
        var lib = Path.Combine(dir, "sub", "lib.dll");
        try
        {
            Assert.Equal(2, UnpackedFiles.Hold(dir));
            Assert.Equal("y", File.ReadAllText(lib));
            Assert.ThrowsAny<IOException>(() => File.Delete(lib));
            Assert.ThrowsAny<IOException>(() => Directory.Move(dir, dir + "x"));
        }
        finally
        {
            UnpackedFiles.Release();
        }
        File.Delete(lib);
        Assert.False(File.Exists(lib));
    }
}
