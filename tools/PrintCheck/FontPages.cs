using System.Globalization;
using System.Windows;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Fonts;
using BetterNotepad.Office.Wpf.Printing;

namespace PrintCheck;

/// <summary>One page for each of some named fonts of Windows: collections, East Asian, symbols, fonts of other scripts, each with bold and italic.</summary>
internal static class FontPages
{
    private static readonly (string Family, string Text)[] Samples =
    [
        ("Cambria", "Zażółć gęślą jaźń 0123 ½ fi"), ("Cambria Math", "∑ ∫ √ x² α β γ ∞ ≤ ≥"), ("Calibri", "Zażółć gęślą jaźń ŁÓDŹ €"), ("Times New Roman", "Zażółć gęślą jaźń Ωμέγα Кириллица"), ("Arial", "Zażółć gęślą jaźń ŠĐČĆŽ"),
        ("Sitka Text", "Zażółć gęślą jaźń"), ("Segoe UI", "Zażółć gęślą jaźń Ελληνικά"), ("Segoe UI Symbol", "☎ ✓ ★ ☂ ♫"), ("Segoe UI Emoji", "☺ ☀ ❤"), ("Consolas", "if (x != 0) return;"), ("Courier New", "Zażółć gęślą jaźń"), ("Georgia", "Zażółć 0123456789"),
        ("Palatino Linotype", "Zażółć gęślą jaźń"), ("Bahnschrift", "Zażółć gęślą 123"), ("Symbol", "abgd DWS"), ("Wingdings", "lnqvü"), ("Webdings", "aGk"),
        ("MS Gothic", "日本語の文字 カタカナ"), ("MS Mincho", "日本語の文字"), ("Yu Gothic", "日本語の文字 漢字"), ("Yu Mincho", "日本語の文字 漢字"), ("Meiryo", "日本語の文字"), ("SimSun", "中文字体测试 简体"), ("Microsoft YaHei", "中文字体测试 简体"), ("DengXian", "中文字体测试"),
        ("SimHei", "中文字体"), ("Microsoft JhengHei", "繁體中文字型"), ("MingLiU-ExtB", "繁體 abc"), ("PMingLiU-ExtB", "繁體 abc"), ("MingLiU", "繁體中文"), ("Malgun Gothic", "한국어 글꼴"), ("Batang", "한국어"), ("Gulim", "한국어"),
        ("Nirmala UI", "हिन्दी বাংলা"), ("Leelawadee UI", "ภาษาไทย"), ("Javanese Text", "ꦗꦮ"), ("Myanmar Text", "မြန်မာ"), ("Ebrima", "አማርኛ"), ("Mongolian Baiti", "abc"), ("Gabriola", "Zażółć gęślą"), ("Impact", "Zażółć"), ("Comic Sans MS", "Zażółć gęślą"),
        ("Arabic Typesetting", "العربية"), ("Traditional Arabic", "العربية"), ("Sakkal Majalla", "العربية"), ("Segoe UI", "العربية עברית"), ("Aptos", "Zażółć gęślą jaźń"), ("Aptos Narrow", "Zażółć gęślą jaźń"),
    ];

    public static List<(string Name, PrintPage Page)> Make()
    {
        var pages = new List<(string, PrintPage)>();
        foreach (var (family, text) in Samples)
        {
            if (!FontLibrary.Has(family)) continue;
            var lines = new List<FormattedText>();
            foreach (var (bold, italic) in new[] { (false, false), (true, false), (false, true) })
            {
                var name = new FontFamily(family);
                lines.Add(new FormattedText(text, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, new Typeface(name, italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal), 22, Brushes.Black, 1));
            }
            pages.Add((family, new PrintPage(480, 150, dc =>
            {
                for (var i = 0; i < lines.Count; i++) dc.DrawText(lines[i], new Point(12, 6 + 46 * i));
            })));
        }
        return pages;
    }
}
