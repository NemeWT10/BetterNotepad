using BetterNotepad.Modules.Office;

namespace BetterNotepad.Tests;

/// <summary>The program is torn away between the steps of a working copy; the next start (another object, the same files) looks at what is there.</summary>
public sealed class BackupPairTests : IDisposable
{
    private readonly string _dir = Directory.CreateTempSubdirectory("backup-pair-").FullName;

    public void Dispose() => Directory.Delete(_dir, recursive: true);

    private BackupPair Pair() => new(Path.Combine(_dir, "a.office.data"), Path.Combine(_dir, "a.office.json"));

    /// <summary>The steps of one writing, as far as they come.</summary>
    private void Write(string data, string note, int steps)
    {
        var p = Pair();
        p.Settle();
        File.WriteAllText(p.NewData, steps == 0 ? data[..(data.Length / 2)] : data);
        if (steps > 1) p.Announce(note);
        if (steps > 2) p.PlaceData();
        if (steps > 3) p.PlaceNote();
    }

    private (string Data, string Note)? AfterRestart()
    {
        var p = Pair();
        p.Settle();
        return p.Exists ? (File.ReadAllText(p.Data), File.ReadAllText(p.Note)) : null;
    }

    [Theory]
    [InlineData(0, false)] // in the middle of the data
    [InlineData(1, false)] // the data is whole, nobody knows yet
    [InlineData(2, true)] // the note is there, the data not yet in its place
    [InlineData(3, true)] // the data is in its place, the note not yet
    [InlineData(4, true)]
    public void The_first_copy_is_whole_or_not_there(int steps, bool there)
    {
        Write("content", "note", steps);
        Assert.Equal(there ? ("content", "note") : null, AfterRestart());
        Assert.Equal(there ? ("content", "note") : null, AfterRestart());
    }

    [Theory]
    [InlineData(0, "old")]
    [InlineData(1, "old")]
    [InlineData(2, "new")]
    [InlineData(3, "new")]
    [InlineData(4, "new")]
    public void A_later_copy_never_mixes_with_the_one_before(int steps, string expected)
    {
        Write("old content", "old note", 4);
        Write("new content", "new note", steps);
        Assert.Equal((expected + " content", expected + " note"), AfterRestart());
    }

    [Theory]
    [InlineData(2)]
    [InlineData(3)]
    public void A_copy_begun_after_a_stop_does_not_spoil_the_one_that_waits(int steps)
    {
        Write("first", "first note", steps);
        Write("second", "second note", 0);
        Assert.Equal(("first", "first note"), AfterRestart());
    }

    [Theory]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    public void Another_note_goes_to_the_newest_data(int steps)
    {
        Write("content", "note", steps);
        Pair().WriteNote("moved");
        Assert.Equal(("content", "moved"), AfterRestart());
    }

    /// <summary>Another program (a virus scanner) holds the file that is to be replaced: nothing is lost, the next look finishes it.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_file_that_is_held_is_replaced_later(bool isNote)
    {
        Write("old content", "old note", 4);
        Write("new content", "new note", isNote ? 3 : 2);
        var p = Pair();
        using (File.Open(isNote ? p.Note : p.Data, FileMode.Open, FileAccess.Read, FileShare.Read)) Assert.ThrowsAny<Exception>(p.Settle);
        Assert.Equal(("new content", "new note"), AfterRestart());
    }

    [Fact]
    public void No_note_without_data()
    {
        Pair().WriteNote("alone");
        Assert.Null(AfterRestart());
        Assert.Empty(Directory.GetFiles(_dir));
    }

    [Theory]
    [CombinedSteps]
    public void Deleting_interrupted_anywhere_never_mixes(int steps, int deleted)
    {
        Write("old content", "old note", 4);
        Write("new content", "new note", steps);
        foreach (var f in Pair().Leaving.Take(deleted)) File.Delete(f);
        var left = AfterRestart();
        if (left is { } pair) Assert.Equal(pair.Data[..3], pair.Note[..3]);
        if (deleted > 1) Assert.Null(left);
        if (deleted == 4) Assert.Empty(Directory.GetFiles(_dir));
    }

    private sealed class CombinedStepsAttribute : Xunit.Sdk.DataAttribute
    {
        public override IEnumerable<object[]> GetData(System.Reflection.MethodInfo testMethod) => from steps in Enumerable.Range(1, 4) from deleted in Enumerable.Range(1, 4) select new object[] { steps, deleted };
    }
}
