using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>A theme whose accent is nearly white: selected text still shows on the white page.</summary>
public class LightAccentTests
{
    [Fact]
    public void SelectedTextShows() => ViewHarness.Run(() =>
    {
        long Darkness(bool selected)
        {
            using var h = ViewHarness.Of(["Lorem ipsum dolor sit amet", "koniec"], dark: true);
            h.View.Resources.MergedDictionaries.Add(Grid.LightAccentTests.Accents());
            h.View.ShowsCaretAlways = true;
            h.Settle();
            if (selected) h.Editor.Select(new BetterNotepad.Word.Editing.DocRange(ViewHarness.At(0, 0), ViewHarness.At(0, 26)));
            h.Settle();
            var picture = new PngBitmapDecoder(new Uri(h.Save("light-accent-" + (selected ? "selected" : "plain"), 1)), BitmapCreateOptions.None, BitmapCacheOption.OnLoad).Frames[0];
            var pixels = new uint[picture.PixelWidth * picture.PixelHeight];
            picture.CopyPixels(pixels, picture.PixelWidth * 4, 0);
            // light gray and nothing else: the film of the selection on white paper
            return pixels.LongCount(static p => (p & 255) is > 180 and < 245 && Math.Abs((int)(p & 255) - (int)(p >> 16 & 255)) < 12);
        }
        long without = Darkness(false), with = Darkness(true);
        Assert.True(with > without + 1500, $"{without} → {with}");
    });
}
