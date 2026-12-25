using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.UI;
using BetterNotepad.UI.Controls;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Modules.Office;

/// <summary>The question before the first comment: which name to sign with. The field is empty; the Windows name is only offered.</summary>
internal static class SignatureQuestion
{
    /// <summary>A test never shows whose computer it runs on.</summary>
    private static string WindowsName => AppEnv.TestMode ? "Tester" : Environment.UserName;

    /// <summary>False = cancelled; then it is asked again next time.</summary>
    public static async Task<bool> AskAsync(MainWindow w)
    {
        var box = new TextBox { Height = 36, Padding = new Thickness(10, 0, 10, 0), VerticalContentAlignment = VerticalAlignment.Center, Uid = "sign.name", MaxLength = 80 };
        var suggest = SettingsUi.Button(Loc.T("office.sign.suggest", WindowsName), (_, _) =>
        {
            box.Text = WindowsName;
            box.CaretIndex = box.Text.Length;
            box.Focus();
        }, "GhostButton", id: "sign.suggest");
        suggest.HorizontalAlignment = HorizontalAlignment.Left;
        suggest.Margin = new Thickness(0, 8, 0, 0);
        var form = new StackPanel();
        form.Children.Add(box);
        form.Children.Add(suggest);
        var answer = await w.DialogLayer.Show(Loc.T("office.sign.title"), Loc.T("office.sign.text"),
        [
            new DialogButton("ok", Loc.T("office.sign.ok"), DialogButtonKind.Primary, IsDefault: true),
            new DialogButton("cancel", Loc.T("common.cancel"), DialogButtonKind.Ghost, IsCancel: true),
        ], form, Glyphs.Comment, focus: box);
        if (answer != "ok") return false;
        var s = SettingsService.I.Get<OfficeSettings>();
        (s.Author, s.AuthorKnown) = (box.Text, true);
        return true;
    }
}
