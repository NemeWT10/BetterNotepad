using System.Windows.Input;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Protected sheets: what can still be done on them, the password, the form.</summary>
public sealed class ProtectionTests
{
    /// <summary>The short values old files hold, as every version of Excel computes them.</summary>
    [Theory]
    [InlineData("test", "CBEB")]
    [InlineData("password", "83AF")]
    public void Passwords_of_old_files(string password, string hash)
    {
        var p = new SheetProtection { Enabled = true, Key = new SheetKey(null, hash) };
        Assert.True(p.Opens(password));
        Assert.False(p.Opens(password + "1"));
    }

    [Fact]
    public void The_password_is_kept_in_the_file_and_asked_for()
    {
        using var w = Workbook.New(SheetCulture.English);
        w.Editor.SetProtection(w.Active, new SheetProtection { Enabled = true, Sort = true }.WithPassword("Zażółć 1"));
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), SheetCulture.English);
        again.LoadAllAsync().GetAwaiter().GetResult();
        var p = again.Active.Protection!;
        Assert.Equal((true, true, true, false), (p.Enabled, p.HasPassword, p.Sort, p.FormatCells));
        Assert.True(p.Opens("Zażółć 1"));
        Assert.False(p.Opens("zażółć 1"));
        Assert.False(p.Opens(""));
    }

    /// <summary>A file for a check with the installed Excel: does it take the password?</summary>
    [Fact]
    public void Write_a_file_with_a_password()
    {
        using var w = Workbook.New(SheetCulture.English);
        w.Editor.SetInput(w.Active, 0, 0, "5");
        w.Editor.SetProtection(w.Active, new SheetProtection { Enabled = true }.WithPassword("Sekret 1"));
        var bytes = w.ToBytes();
        File.WriteAllBytes(Path.Combine(GridHarness.Output, "protected-password.xlsx"), bytes);
        // the password itself is nowhere in it
        using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(bytes));
        foreach (var part in zip.Entries)
        {
            using var reader = new StreamReader(part.Open());
            Assert.DoesNotContain("Sekret", reader.ReadToEnd());
        }
    }

    [Fact]
    public void Only_cells_that_are_not_locked_change() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        h.Fill("A1", ["a", 1], ["b", 2], ["c", 3]).Select("B1:B2").View.SetFormat(static s => s with { Locked = false });
        Assert.Null(h.Form("protect", ("password", "x"), ("again", "x")));
        Assert.True(h.View.IsProtected);
        h.Type("B1", "10");
        Assert.Equal("10", h.Text("B1"));
        Refused(() => h.Select("A1").Key(Key.F2));
        h.Key(Key.Escape);
        Refused(() => h.Select("A2:B2").Key(Key.Delete));
        Assert.Equal(("b", "2"), (h.Text("A2"), h.Text("B2"))); // nothing of it was done
        Refused(() => h.Select("B1").View.SetFormat(static s => s with { Font = s.Font with { Bold = true } }));
        Refused(() => h.Select("A2").View.InsertLines(true));
        Refused(() => h.Select("A2").View.DeleteLines(true));
        Refused(() => h.Select("A2").View.ShiftCells(insert: true, vertical: true));
        h.Select("B1").Key(Key.Delete);
        Assert.Equal("", h.Text("B1"));
        h.Type("B1", "7"); // it did not become locked by being emptied

        Assert.Equal(h.View.Labels["protect.wrong"], h.Form("protect", ("password", "y")));
        Assert.True(h.View.IsProtected);
        Assert.Null(h.Form("protect", ("password", "x")));
        Assert.False(h.View.IsProtected);
        h.Type("A1", "z");
        Assert.Equal("z", h.Text("A1"));

        void Refused(Action a)
        {
            h.Messages.Clear();
            a();
            Assert.StartsWith("Ten arkusz jest chroniony", Assert.Single(h.Messages));
            h.Messages.Clear();
        }
    });

    [Fact]
    public void What_is_allowed_by_name_works() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        h.Fill("A1", ["a", 1], ["b", 2], ["c", 3]);
        Assert.Equal(h.View.Labels["protect.differ"], h.Form("protect", ("password", "x"), ("again", "y")));
        Assert.Null(h.Form("protect", ("allow", (IReadOnlyList<int>)[0, 4]))); // formats, rows put in
        h.Select("A1").View.SetFormat(static s => s with { Font = s.Font with { Bold = true } });
        h.Select("A2").View.InsertLines(true);
        Assert.Equal("b", h.Text("A3"));
        Assert.Empty(h.Messages);
        h.Select("A2").View.InsertLines(false);
        Assert.Single(h.Messages);
        h.View.RequestDialog("protect"); // without a password it ends at once
        Assert.False(h.View.IsProtected);
    });

    private static Workbook Saved(Workbook w)
    {
        var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        again.LoadAllAsync().GetAwaiter().GetResult();
        return again;
    }

    [Fact]
    public void Sheets_of_a_locked_workbook_stay_as_they_are() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        h.Fill("A1", ["Miasto", "Ile"], ["Lublin", 1], ["Lublin", 2]);
        h.View.AddSheet();
        h.View.AddSheet();
        h.Book.Editor.SetVisibility(h.Book.Sheets[2], SheetVisibility.Hidden);
        h.View.ShowSheet(h.Book.Sheets[0]);
        Assert.Equal(h.View.Labels["protect.differ"], h.Form("protectBook", ("password", "x"), ("again", "y")));
        Assert.Null(h.Form("protectBook", ("password", "x"), ("again", "x")));
        Assert.True(h.View.IsWorkbookProtected);
        var before = Sheets();

        Refused(h.View.AddSheet);
        Refused(h.View.DeleteSheet);
        Refused(h.View.HideSheet);
        Refused(h.View.BeginRenameSheet);
        Refused(() => h.View.RenameSheet(h.Sheet, "Nowy"));
        Refused(() => h.View.SetTabColor(SheetColor.Rgb(0xFFFF0000)));
        var form = h.View.LastForm;
        Refused(() => h.View.RequestDialog("moveSheet"));
        Refused(() => h.View.RequestDialog("unhideSheet"));
        Assert.Same(form, h.View.LastForm); // nothing was opened that could not be done
        var e = h.Book.Editor;
        foreach (var edit in new Action[] { () => e.CopySheet(h.Sheet, 1), () => e.MoveSheet(h.Sheet, 1), () => e.SetVisibility(h.Book.Sheets[2], SheetVisibility.Visible) }) Assert.Equal(EditError.Structure, Assert.Throws<SheetEditException>(edit).Error);
        // also when another command would make the sheet
        Assert.Equal(EditError.Structure, Assert.Throws<SheetEditException>(() => e.CreatePivotOnNewSheet(new PivotRangeSource(h.Sheet.Name, ViewHarness.R("A1:B3")), h.Sheet)).Error);
        Assert.Equal(before, Sheets());

        // cells are not affected
        h.Type("A1", "ok");
        Assert.Equal("ok", h.Text("A1"));

        Assert.Equal(h.View.Labels["protect.wrong"], h.Form("protectBook", ("password", "y")));
        Assert.Null(h.Form("protectBook", ("password", "x")));
        h.View.AddSheet();
        Assert.Equal(4, h.Book.Sheets.Count);

        string Sheets() => string.Join("|", h.Book.Sheets.Select(static s => s.Name + s.Visibility));

        void Refused(Action a)
        {
            h.Messages.Clear();
            h.Questions.Clear();
            a();
            Assert.Equal(h.View.Labels["error.Structure"], Assert.Single(h.Messages));
            Assert.Empty(h.Questions); // no question about something that is refused anyway
            h.Messages.Clear();
        }
    });

    [Fact]
    public void The_lock_of_a_workbook_is_read_kept_and_written()
    {
        using var w = Workbook.New(SheetCulture.English);
        w.Editor.SetWorkbookProtection(new WorkbookProtection { Structure = true }.WithPassword("Sekret 2"));
        var bytes = w.ToBytes();
        File.WriteAllBytes(Path.Combine(GridHarness.Output, "protected-workbook.xlsx"), bytes);
        Assert.DoesNotContain("Sekret", OfficePackage.Open(bytes).ReadText("xl/workbook.xml"));
        using var a = Saved(w);
        Assert.True(a.Protection is { Structure: true, HasPassword: true });
        Assert.True(a.Protection!.Opens("Sekret 2"));
        Assert.False(a.Protection.Opens("sekret 2"));
        // another change of the workbook keeps it
        a.Editor.SetName(new DefinedName("Total", "Sheet1!$A$1"));
        using var b = Saved(a);
        Assert.True(b.Protection!.Opens("Sekret 2"));
        // opened, it is gone from the file, and undo locks it again
        b.Editor.SetWorkbookProtection((b.Protection with { Structure = false }).WithPassword(null));
        using var c = Saved(b);
        Assert.Null(c.Protection);
        Assert.DoesNotContain("workbookProtection", c.Package.ReadText("xl/workbook.xml"));
        b.Editor.Undo();
        Assert.Throws<SheetEditException>(() => b.Editor.AddSheet(1));
    }

    /// <summary>What other programs wrote beside the lock stays; the short password of old files is understood.</summary>
    [Fact]
    public void Locks_of_old_files()
    {
        using var w = Workbook.New(SheetCulture.English);
        var package = OfficePackage.Open(w.ToBytes());
        var xml = package.ReadText("xl/workbook.xml");
        var at = xml.IndexOf("<bookViews", StringComparison.Ordinal) is >= 0 and var views ? views : xml.IndexOf("<sheets", StringComparison.Ordinal);
        package.SetText("xl/workbook.xml", xml.Insert(at, "<workbookProtection workbookPassword=\"CBEB\" lockStructure=\"1\" lockWindows=\"1\"/>"));
        using var old = Workbook.Open(OfficePackage.Open(package.ToBytes()), SheetCulture.English);
        Assert.True(old.Protection!.Opens("test"));
        old.Editor.SetWorkbookProtection((old.Protection with { Structure = false }).WithPassword(null));
        using var again = Saved(old);
        Assert.Contains("<workbookProtection lockWindows=\"1\"/>", again.Package.ReadText("xl/workbook.xml"));
    }

    [Theory]
    [InlineData("aurora")]
    [InlineData("graphite")]
    [InlineData("daylight")]
    public void Pictures(string theme)
    {
        ViewHarness.FormPictures(theme, "protect", "protect-1", static h => h.Fill("A1", ["a", 1]));
        ViewHarness.FormPictures(theme, "protectBook", "protect-book", static h => h.Fill("A1", ["a", 1]));
        ViewHarness.FormPictures(theme, "protect", "protect-2", static h => h.Form("protect", ("password", "x"), ("again", "x")));
    }
}
