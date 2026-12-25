#if DEBUG
using System.Windows.Input;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office;
using BetterNotepad.Sheet;
using static BetterNotepad.Modules.Office.OfficeSelfTest;

namespace BetterNotepad.Modules.Sheet;

/// <summary>
/// Debug self-test (part of <see cref="OfficeSelfTest"/>): goal seeking, flash fill, paste special and the locks of sheet and workbook,
/// used with keyboard and mouse in the real window on the hidden desktop, saved and opened again.
/// </summary>
internal static class SheetToolsSelfTest
{
    private const int Tab = 9, Enter = 0x0D, Down = 0x28;

    public static async Task Run()
    {
        var path = F("tools.xlsx");
        OfficeFixtures.WriteXlsx(path);
        OwnWindowInput.Focus(_w);
        OwnWindowInput.UseLayout(0x0415);
        var tab = await Open(path);
        Check(await Until(() => tab.IsKeyboardFocusWithin, 3000), "the workbook has the keyboard");

        // flash fill: one example, Ctrl+E
        await Column(tab, "K1", "ab cd", "ef gh", "ij kl");
        await Column(tab, "L1", "cd");
        await OwnWindowInput.KeyAsync(tab, 'E', ctrl: true);
        Check(await Until(() => Text(tab, "L2") == "gh" && Text(tab, "L3") == "kl", 3000), $"flash fill: {Text(tab, "L2")}, {Text(tab, "L3")}");

        // paste special: only values, multiplied with what is there
        await Column(tab, "N1", "2", "3", "4");
        await Column(tab, "P1", "10");
        OfficeProbe.Select(tab.Content!, "P1");
        await OwnWindowInput.KeyAsync(tab, 'C', ctrl: true);
        OfficeProbe.Select(tab.Content!, "N1:N3");
        OfficeProbe.Execute(tab.Content!, "sheet.paste.dialog", null);
        if (await FormOpen(tab, "paste special"))
        {
            await OwnWindowInput.KeyAsync(tab, Down);
            await OwnWindowInput.KeyAsync(tab, Tab);
            for (var i = 0; i < 3; i++) await OwnWindowInput.KeyAsync(tab, Down); // add, subtract, multiply
            await OwnWindowInput.KeyAsync(tab, Enter);
            Check(await Until(() => Text(tab, "N1") == "20" && Text(tab, "N3") == "40", 3000), $"pasted with an operation: {Text(tab, "N1")}, {Text(tab, "N2")}, {Text(tab, "N3")}");
        }

        // goal seek: the formula is selected, goal and cell are typed
        await Column(tab, "R1", "5", "=R1*3");
        OfficeProbe.Select(tab.Content!, "R2");
        OfficeProbe.Execute(tab.Content!, "sheet.goalseek", null);
        Check(await Until(() => View(tab).GoalPanel is { IsKeyboardFocusWithin: true }, 3000), "the panel of goal seek has the keyboard: " + Keyboard.FocusedElement?.GetType().Name);
        if (View(tab).GoalPanel is { } panel)
        {
            Check(panel.SetCell.Text == "R2", "goal seek takes the selected formula: " + panel.SetCell.Text);
            if (!panel.Goal.IsKeyboardFocused) await OwnWindowInput.KeyAsync(tab, Tab);
            Check(panel.Goal.IsKeyboardFocused, "Tab goes to the goal");
            await Type(tab, "60");
            await OwnWindowInput.KeyAsync(tab, Tab);
            await Type(tab, "R1");
            await OwnWindowInput.KeyAsync(tab, Enter);
            Check(await Until(() => Text(tab, "R1") == "20", 5000), "the goal is found: " + Text(tab, "R1"));
            await Idle(200);
            await OwnWindowInput.KeyAsync(tab, Enter); // OK
            Check(await Until(() => View(tab).GoalPanel is null, 3000) && Text(tab, "R1") == "20", "Enter keeps the result and closes the panel");
        }
        Check(await Until(() => tab.IsKeyboardFocusWithin, 2000), "the keyboard is back in the sheet");

        // both locks from the ribbon, with a password
        await OwnWindowInput.ClickAsync(OfficeProbe.RibbonPart(tab.Content!, "sheet.tab.review")!);
        await Until(() => OfficeProbe.RibbonTab(tab.Content!) == "sheet.tab.review", 2000);
        await Idle(300);
        await Lock(tab, "sheet.protect", tabs: 1, "sheet");
        Check(await Until(() => View(tab).IsProtected, 3000), "the sheet is protected");
        await Lock(tab, "sheet.protect.book", tabs: 0, "workbook");
        Check(await Until(() => View(tab).IsWorkbookProtected, 3000), "the workbook is protected");
        OfficeProbe.Select(tab.Content!, "R1");
        await OwnWindowInput.KeyAsync(tab, '7');
        await OwnWindowInput.KeyAsync(tab, Enter);
        Check(Text(tab, "R1") == "20", "a locked cell takes nothing: " + Text(tab, "R1"));
        OfficeProbe.Execute(tab.Content!, "sheet.sheet.insert", null);
        Check(View(tab).Book!.Sheets.Count == 1, "a locked workbook takes no new sheet");

        // saved, closed, opened again
        Check(await _w.SaveAsync(tab.Document) && !tab.Document.IsDirty, "saved");
        var raw = OfficeFixtures.Parts(path);
        Check(raw["xl/workbook.xml"].AsSpan().IndexOf("workbookHashValue"u8) > 0 && raw.All(static p => p.Value.AsSpan().IndexOf("\"ab\""u8) < 0), "the file holds the hash and not the password");
        await CloseAll();
        tab = await Open(path);
        Check(await Until(() => tab.IsKeyboardFocusWithin, 3000), "opened again");
        Check(View(tab) is { IsProtected: true, IsWorkbookProtected: true }, "both locks are in the file");
        Check((Text(tab, "L3"), Text(tab, "N2"), Text(tab, "R1"), Text(tab, "R2")) == ("kl", "30", "20", "60"), $"the results are in the file: {Text(tab, "L3")}, {Text(tab, "N2")}, {Text(tab, "R1")}, {Text(tab, "R2")}");

        // the password opens the workbook, a wrong one does not
        OfficeProbe.Execute(tab.Content!, "sheet.protect.book", null);
        if (await FormOpen(tab, "unprotect workbook"))
        {
            await Type(tab, "x");
            await OwnWindowInput.KeyAsync(tab, Enter);
            await Idle(700);
            Check(View(tab).IsWorkbookProtected && View(tab).OpenFormFrame is not null, "a wrong password leaves the lock and the form");
            await OwnWindowInput.KeyAsync(tab, 'A', ctrl: true);
            await Type(tab, "ab");
            await OwnWindowInput.KeyAsync(tab, Enter);
            Check(await Until(() => !View(tab).IsWorkbookProtected, 3000), "the right password opens the workbook");
        }
        OfficeProbe.Execute(tab.Content!, "sheet.sheet.insert", null);
        Check(View(tab).Book!.Sheets.Count == 2, "now a sheet can be added");
        await _w.SaveAsync(tab.Document);
    }

    private static BetterNotepad.Sheet.Wpf.WorkbookView View(OfficeDocumentView tab) => ((SheetTabContent)tab.Content!).View;

    private static string Text(OfficeDocumentView tab, string cell) => CellRef.Parse(cell) is { } c ? View(tab).Book!.Sheets[0].Text(c.Row, c.Column).Text : "";

    /// <summary>Letters, digits, blanks and "=*" as the Polish (or the US) keyboard has them.</summary>
    private static async Task Type(OfficeDocumentView tab, string text)
    {
        foreach (var c in text)
        {
            if (c == '=') await OwnWindowInput.KeyAsync(tab, 0xBB);
            else if (c == '*') await OwnWindowInput.KeyAsync(tab, '8', shift: true);
            else await OwnWindowInput.KeyAsync(tab, char.ToUpperInvariant(c), shift: char.IsUpper(c));
        }
    }

    private static async Task Column(OfficeDocumentView tab, string cell, params string[] texts)
    {
        OfficeProbe.Select(tab.Content!, cell);
        foreach (var t in texts)
        {
            await Type(tab, t);
            await OwnWindowInput.KeyAsync(tab, Enter);
        }
    }

    private static async Task<bool> FormOpen(OfficeDocumentView tab, string what)
    {
        var open = await Until(() => View(tab).OpenFormFrame is { IsKeyboardFocusWithin: true }, 3000);
        Check(open, $"{what}: the form is open and has the keyboard: {Keyboard.FocusedElement?.GetType().Name}");
        return open;
    }

    /// <summary>A click on the button, the password twice, Enter.</summary>
    private static async Task Lock(OfficeDocumentView tab, string button, int tabs, string what)
    {
        await OwnWindowInput.ClickAsync(OfficeProbe.RibbonPart(tab.Content!, button)!);
        if (!await FormOpen(tab, "protect " + what)) return;
        for (var i = 0; i < tabs; i++) await OwnWindowInput.KeyAsync(tab, Tab);
        Check(Keyboard.FocusedElement is System.Windows.Controls.PasswordBox, $"protect {what}: the password field has the keyboard: {Keyboard.FocusedElement?.GetType().Name}");
        await Type(tab, "ab");
        await OwnWindowInput.KeyAsync(tab, Tab);
        await Type(tab, "ab");
        await OwnWindowInput.KeyAsync(tab, Enter);
        await Until(() => View(tab).OpenFormFrame is null, 3000);
    }
}
#endif
