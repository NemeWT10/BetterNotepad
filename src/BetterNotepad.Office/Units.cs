namespace BetterNotepad.Office;

/// <summary>
/// Office measures in EMU (drawings, 914400 per inch), twips (Word, 1440 per inch), half and eighth points. This app lays out in
/// points as double and draws in WPF units (96 per inch).
/// </summary>
public static class Units
{
    public const double EmuPerPoint = 12700, EmuPerInch = 914400, EmuPerPixel = 9525, TwipsPerPoint = 20, PixelsPerPoint = 96.0 / 72;

    public static double EmuToPt(double emu) => emu / EmuPerPoint;
    public static double TwipsToPt(double twips) => twips / TwipsPerPoint;
    public static double PtToPx(double pt) => pt * PixelsPerPoint;
    public static double PxToPt(double px) => px / PixelsPerPoint;
    public static long PtToEmu(double pt) => (long)Math.Round(pt * EmuPerPoint);
    public static int PtToTwips(double pt) => (int)Math.Round(pt * TwipsPerPoint);
}
