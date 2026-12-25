using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace SlidesCorpus.Xml;

/// <summary>Tiny sounds and films: a chord as PCM, a moving ball encoded by the Media Foundation of Windows.</summary>
public static unsafe class Media
{
    public static byte[] Wav(double seconds = 1.5, params double[] tones)
    {
        const int rate = 22050;
        if (tones.Length == 0) tones = [440, 554.37, 659.25];
        var n = (int)(rate * seconds);
        using var s = new MemoryStream();
        using var w = new BinaryWriter(s);
        w.Write("RIFF"u8); w.Write(36 + n * 2); w.Write("WAVEfmt "u8); w.Write(16); w.Write((short)1); w.Write((short)1); w.Write(rate); w.Write(rate * 2); w.Write((short)2); w.Write((short)16);
        w.Write("data"u8); w.Write(n * 2);
        for (var i = 0; i < n; i++)
        {
            var t = (double)i / rate;
            var loud = Math.Min(1, t * 20) * Math.Exp(-t * 2.2) * 0.8 / tones.Length;
            w.Write((short)(short.MaxValue * loud * tones.Sum(f => Math.Sin(2 * Math.PI * f * t))));
        }
        w.Flush();
        return s.ToArray();
    }

    [DllImport("mfplat.dll")] private static extern int MFStartup(uint version, uint flags);
    [DllImport("mfplat.dll")] private static extern int MFShutdown();
    [DllImport("mfplat.dll")] private static extern int MFCreateMediaType(out nint type);
    [DllImport("mfplat.dll")] private static extern int MFCreateSample(out nint sample);
    [DllImport("mfplat.dll")] private static extern int MFCreateMemoryBuffer(int size, out nint buffer);
    [DllImport("mfreadwrite.dll")] private static extern int MFCreateSinkWriterFromURL([MarshalAs(UnmanagedType.LPWStr)] string url, nint stream, nint attributes, out nint writer);

    private static void Ok(int hr) => Marshal.ThrowExceptionForHR(hr);

    private static nint* Table(nint o) => *(nint**)o;

    // Places in the method tables of IMFAttributes, IMFSample, IMFMediaBuffer and IMFSinkWriter.
    private static void Set(nint type, string key, uint value) { var k = new Guid(key); Ok(((delegate* unmanaged<nint, Guid*, uint, int>)Table(type)[21])(type, &k, value)); }

    private static void Set(nint type, string key, ulong value) { var k = new Guid(key); Ok(((delegate* unmanaged<nint, Guid*, ulong, int>)Table(type)[22])(type, &k, value)); }

    private static void Set(nint type, string key, string value) { Guid k = new(key), v = new(value); Ok(((delegate* unmanaged<nint, Guid*, Guid*, int>)Table(type)[24])(type, &k, &v)); }

    private static nint VideoType(string subtype, int w, int h, int fps)
    {
        Ok(MFCreateMediaType(out var t));
        Set(t, "48eba18e-f8c9-4687-bf11-0a74c9f96a8f", "73646976-0000-0010-8000-00AA00389B71");
        Set(t, "f7e34c9a-42e8-4714-b74b-cb29d72c35e5", subtype);
        Set(t, "1652c33d-d6b2-4012-b834-72030849a37d", ((ulong)w << 32) | (uint)h);
        Set(t, "c459a2e8-3d2c-4e44-b132-fee5156c7bb0", ((ulong)fps << 32) | 1);
        Set(t, "c6376a1e-8d0a-4027-be45-6d9a0ad39bb6", (1UL << 32) | 1);
        Set(t, "e2724bb8-e676-4806-b4b2-a8d6efb44ccd", 2u);
        return t;
    }

    /// <summary>A short silent H.264 film.</summary>
    public static byte[] Mp4(string scratch, int w = 640, int h = 360, int fps = 25, double seconds = 3)
    {
        var path = Path.Combine(scratch, $"film-{Environment.ProcessId}.mp4");
        Ok(MFStartup(0x20070, 0));
        try
        {
            Ok(MFCreateSinkWriterFromURL(path, 0, 0, out var writer));
            var target = VideoType("34363248-0000-0010-8000-00AA00389B71", w, h, fps);
            Set(target, "20332624-fb0d-4d9e-bd0d-cbf6786c102e", 800_000u);
            uint stream;
            Ok(((delegate* unmanaged<nint, nint, uint*, int>)Table(writer)[3])(writer, target, &stream));
            var source = VideoType("00000016-0000-0010-8000-00AA00389B71", w, h, fps);
            Set(source, "644b4e48-1e02-4516-b0eb-c01ca9d49ac6", (uint)(w * 4));
            Ok(((delegate* unmanaged<nint, uint, nint, nint, int>)Table(writer)[4])(writer, stream, source, 0));
            Ok(((delegate* unmanaged<nint, int>)Table(writer)[5])(writer));
            var frames = (int)(fps * seconds);
            var pixels = new byte[w * h * 4];
            for (var f = 0; f < frames; f++)
            {
                Frame(w, h, (double)f / frames).CopyPixels(pixels, w * 4, 0);
                Ok(MFCreateMemoryBuffer(pixels.Length, out var buffer));
                byte* to;
                Ok(((delegate* unmanaged<nint, byte**, int*, int*, int>)Table(buffer)[3])(buffer, &to, null, null));
                Marshal.Copy(pixels, 0, (nint)to, pixels.Length);
                Ok(((delegate* unmanaged<nint, int>)Table(buffer)[4])(buffer));
                Ok(((delegate* unmanaged<nint, int, int>)Table(buffer)[6])(buffer, pixels.Length));
                Ok(MFCreateSample(out var sample));
                Ok(((delegate* unmanaged<nint, nint, int>)Table(sample)[42])(sample, buffer));
                Ok(((delegate* unmanaged<nint, long, int>)Table(sample)[36])(sample, 10_000_000L * f / fps));
                Ok(((delegate* unmanaged<nint, long, int>)Table(sample)[38])(sample, 10_000_000L / fps));
                Ok(((delegate* unmanaged<nint, uint, nint, int>)Table(writer)[6])(writer, stream, sample));
                Marshal.Release(sample);
                Marshal.Release(buffer);
            }
            Ok(((delegate* unmanaged<nint, int>)Table(writer)[11])(writer));
            Marshal.Release(target);
            Marshal.Release(source);
            Marshal.Release(writer);
        }
        finally { MFShutdown(); }
        var film = File.ReadAllBytes(path);
        File.Delete(path);
        return film;
    }

    private static BitmapSource Frame(int w, int h, double t)
    {
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(new LinearGradientBrush(Color.FromRgb(20, 40, 80), Color.FromRgb(60, 130, 160), 90), null, new Rect(0, 0, w, h));
            dc.DrawEllipse(Brushes.Orange, null, new Point(w * (0.1 + 0.8 * t), h * (0.8 - 0.6 * Math.Abs(Math.Sin(t * Math.PI * 3)))), h * 0.08, h * 0.08);
            dc.DrawRectangle(Brushes.White, null, new Rect(0, h - 8, w * t, 8));
        }
        var bmp = new RenderTargetBitmap(w, h, 96, 96, PixelFormats.Pbgra32);
        bmp.Render(visual);
        return bmp;
    }
}
