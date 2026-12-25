using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>Letters shown on tabs and tools after Alt: made from the labels, so they fit any language and need no table.</summary>
internal static class KeyTips
{
    private const string Spare = "1234567890QWERTYUIOPASDFGHJKLZXCVBNM";

    /// <summary>One tip per label: one letter where it is the only label with that first letter, otherwise two. No tip is the beginning of another.</summary>
    public static string[] Assign(IReadOnlyList<string> labels)
    {
        var plain = labels.Select(Letters).ToArray();
        var tips = new string[labels.Count];
        foreach (var group in Enumerable.Range(0, labels.Count).GroupBy(i => plain[i].Length > 0 ? plain[i][0] : 'X'))
        {
            var members = group.ToList();
            if (members.Count == 1)
            {
                tips[members[0]] = group.Key.ToString();
                continue;
            }
            var used = new HashSet<char>();
            foreach (var i in members)
            {
                // the second letter: from the label itself if one is free, the start of its second word first
                var text = labels[i];
                var word = text.IndexOf(' ') is >= 0 and var s ? Letters(text[(s + 1)..]) : "";
                var second = (word.Length > 0 ? word[..1] : "") + plain[i][Math.Min(1, plain[i].Length)..] + Spare;
                var c = second.FirstOrDefault(used.Add);
                tips[i] = c == '\0' ? "" : $"{group.Key}{c}";
            }
        }
        return tips;
    }

    /// <summary>Capital letters and digits without accents: "Układ strony" → "UKLADSTRONY".</summary>
    private static string Letters(string s)
    {
        var b = new StringBuilder(s.Length);
        foreach (var c in s.Replace('ł', 'l').Replace('Ł', 'L').Normalize(NormalizationForm.FormD))
            if (char.IsAsciiLetterOrDigit(c)) b.Append(char.ToUpperInvariant(c));
        return b.ToString();
    }
}

/// <summary>Draws the key tips over the ribbon; takes no mouse.</summary>
internal sealed class KeyTipLayer : FrameworkElement
{
    private IReadOnlyList<(string Text, Point At)> _tips = [];

    public KeyTipLayer() => IsHitTestVisible = false;

    /// <param name="tips">Text and the middle of the badge.</param>
    public void Show(IReadOnlyList<(string Text, Point At)> tips)
    {
        var appear = tips.Count > 0 && _tips.Count == 0;
        _tips = tips;
        InvalidateVisual();
        if (appear) OfficeMotion.Appear(this, 3, 1, 140);
    }

    protected override void OnRender(DrawingContext dc)
    {
        var (skin, scale) = (Skin.Of(this), TextScale.Of(this));
        foreach (var (text, at) in _tips)
        {
            var t = Txt.Make(text, Txt.Small, skin.Text, scale, semi: true);
            double w = Math.Max(18, Math.Ceiling(t.Width) + 10), h = 18;
            var box = new Rect(scale.Snap(at.X - w / 2) + 0.5, scale.Snap(at.Y - h / 2) + 0.5, w - 1, h - 1);
            // the app's key cap: a hairline frame, a little thicker below
            dc.DrawRoundedRectangle(skin.BorderStrong, null, new Rect(box.X - 0.5, box.Y - 0.5, box.Width + 1, box.Height + 2), 5, 5);
            dc.DrawRoundedRectangle(skin.Surface, skin.Pen(skin.Dim, 1), box, 4.5, 4.5);
            Txt.Line(dc, t, box.X + (box.Width - t.Width) / 2, box.Y + box.Height / 2, scale);
        }
    }
}
