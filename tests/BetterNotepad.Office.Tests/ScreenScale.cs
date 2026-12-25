using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Tests;

/// <summary>
/// The screen scale all elements without a window have in the tests: 100 %, whatever the screen of this computer is set to. The variable
/// BN_TEST_SCALE ("1.25") runs the same tests as on another screen.
/// </summary>
internal static class ScreenScale
{
    public static double Value { get; } = double.TryParse(Environment.GetEnvironmentVariable("BN_TEST_SCALE"), NumberStyles.Float, CultureInfo.InvariantCulture, out var s) && s is >= 1 and <= 4 ? s : 1;

    /// <summary>The first scale WPF is told of becomes that of every element outside of a window, in the whole process.</summary>
    [ModuleInitializer]
    internal static void Set() => VisualTreeHelper.SetRootDpi(new DrawingVisual(), new DpiScale(Value, Value));
}
