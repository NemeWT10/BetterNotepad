using System.Buffers.Binary;

namespace BetterNotepad.Slides.Wpf.View.Objects;

/// <summary>How long a film or sound plays, as its file says; nothing is played or decoded for it.</summary>
internal static class MediaLength
{
    /// <summary>Milliseconds; 0 = not known.</summary>
    public static double Of(byte[] b, string extension)
    {
        try
        {
            return extension.ToLowerInvariant() switch { ".mp4" or ".m4v" or ".m4a" or ".mov" => Mp4(b), ".wav" => Wave(b), ".mp3" => Mp3(b), _ => 0 };
        }
        catch (ArgumentOutOfRangeException)
        {
            // cut off or not what its name says
            return 0;
        }
    }

    private static uint Big(byte[] b, long at) => BinaryPrimitives.ReadUInt32BigEndian(b.AsSpan((int)at, 4));

    private static uint Little(byte[] b, int at) => BinaryPrimitives.ReadUInt32LittleEndian(b.AsSpan(at, 4));

    private static bool Is(byte[] b, long at, string name) => at + 4 <= b.Length && b[at] == name[0] && b[at + 1] == name[1] && b[at + 2] == name[2] && b[at + 3] == name[3];

    /// <summary>moov / mvhd: units per second, and how many of them.</summary>
    private static double Mp4(byte[] b)
    {
        for (long at = 0, end = b.Length; at + 8 <= end;)
        {
            long size = Big(b, at), head = 8;
            if (size == 1) (size, head) = (BinaryPrimitives.ReadInt64BigEndian(b.AsSpan((int)at + 8, 8)), 16);
            else if (size == 0) size = end - at;
            if (size < head) return 0;
            if (Is(b, at + 4, "moov"))
            {
                // into it
                end = Math.Min(end, at + size);
                at += head;
                continue;
            }
            if (Is(b, at + 4, "mvhd"))
            {
                var p = at + head;
                var wide = b[p] == 1;
                double units = Big(b, p + (wide ? 20 : 12)), length = wide ? BinaryPrimitives.ReadUInt64BigEndian(b.AsSpan((int)p + 24, 8)) : Big(b, p + 16);
                return units > 0 && length < 4e18 ? length / units * 1000 : 0;
            }
            at += size;
        }
        return 0;
    }

    private static double Wave(byte[] b)
    {
        if (!Is(b, 0, "RIFF") || !Is(b, 8, "WAVE")) return 0;
        double perSecond = 0;
        for (var at = 12; at + 8 <= b.Length;)
        {
            var size = Little(b, at + 4);
            if (Is(b, at, "fmt ")) perSecond = Little(b, at + 16);
            else if (Is(b, at, "data")) return perSecond > 0 ? Math.Min(size, b.Length - at - 8) / perSecond * 1000 : 0;
            if (size > int.MaxValue - at - 9) return 0;
            at += 8 + (int)size + (int)(size & 1);
        }
        return 0;
    }

    private static readonly int[] Rates1 = [0, 32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320], Rates2 = [0, 8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160];

    /// <summary>The count of frames where the first one says it, else by the rate of the first frame.</summary>
    private static double Mp3(byte[] b)
    {
        var at = 0;
        if (b.Length > 10 && b[0] == 'I' && b[1] == 'D' && b[2] == '3') at = 10 + ((b[6] & 127) << 21 | (b[7] & 127) << 14 | (b[8] & 127) << 7 | b[9] & 127);
        for (var last = Math.Min(b.Length - 4, at + 65536); at < last; at++)
        {
            if (b[at] != 0xFF || (b[at + 1] & 0xE6) != 0xE2) continue; // a frame of layer III
            int version = b[at + 1] >> 3 & 3, rate = b[at + 2] >> 4, speed = b[at + 2] >> 2 & 3;
            if (version == 1 || rate is 0 or 15 || speed == 3) continue;
            var first = version == 3;
            double samples = new[] { 44100, 48000, 32000 }[speed] / (first ? 1.0 : version == 2 ? 2 : 4);
            var mono = b[at + 3] >> 6 == 3;
            var tag = at + 4 + (first ? mono ? 17 : 32 : mono ? 9 : 17);
            if ((Is(b, tag, "Xing") || Is(b, tag, "Info")) && (b[tag + 7] & 1) != 0) return Big(b, tag + 8) * (first ? 1152 : 576) / samples * 1000;
            return (b.Length - at) * 8.0 / (first ? Rates1 : Rates2)[rate];
        }
        return 0;
    }
}
