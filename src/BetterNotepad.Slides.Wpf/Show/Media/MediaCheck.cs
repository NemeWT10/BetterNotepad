using System.Buffers.Binary;
using System.IO;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Show.Media;

/// <summary>Why a film or sound will not play, or only here.</summary>
public enum MediaTrouble
{
    /// <summary>It is not in the presentation but in a file beside it, which is there now: on another computer it will be missing.</summary>
    Linked,
    /// <summary>The file it refers to is not there.</summary>
    Missing,
    /// <summary>A kind of file Windows has no player for.</summary>
    Format,
    /// <summary>A film in a compression (HEVC, AV1) not every Windows can play.</summary>
    Codec,
    /// <summary>Windows was asked and could not open it.</summary>
    Refused,
}

/// <summary>A film or sound that needs attention before the show.</summary>
/// <param name="Slide">Its place in the presentation, from 0.</param>
/// <param name="Name">The shape's name, usually that of the file.</param>
/// <param name="Target">The part in the file, or the address outside.</param>
public sealed record MediaProblem(int Slide, int Shape, string Name, bool IsVideo, MediaTrouble Trouble, string Target)
{
    /// <summary>The compression in question ("hvc1"), if that is it.</summary>
    public string? Detail { get; init; }

    /// <summary>It will not play here either; else only elsewhere.</summary>
    public bool FailsHere => Trouble is MediaTrouble.Missing or MediaTrouble.Format or MediaTrouble.Refused;
}

/// <summary>Where the bytes of a film or sound are.</summary>
/// <param name="Part">A part of the file; null = outside.</param>
internal sealed record MediaSource(string? Part, string? Path)
{
    /// <param name="folder">Where the presentation is saved: linked files are looked for beside it.</param>
    public static MediaSource? Of(OfficePackage package, string page, MediaInfo media, string? folder)
    {
        foreach (var id in new[] { media.EmbedRelId, media.RelId })
            if (package.RelById(page, id) is { External: false } inside && package.Exists(inside.Target)) return new MediaSource(inside.Target, null);
        if (package.RelById(page, media.RelId) is not { External: true } link) return null;
        var target = Uri.UnescapeDataString(link.Target);
        if (target.StartsWith("file:", StringComparison.OrdinalIgnoreCase) && Uri.TryCreate(target, UriKind.Absolute, out var uri)) target = uri.LocalPath;
        // nothing is ever fetched from a network: not from the web, not from another computer
        if (target.Contains("://", StringComparison.Ordinal) || target.StartsWith(@"\\", StringComparison.Ordinal) || target.StartsWith("//", StringComparison.Ordinal)) return new MediaSource(null, null);
        try
        {
            var path = System.IO.Path.IsPathFullyQualified(target) ? target : folder is null ? null : System.IO.Path.GetFullPath(System.IO.Path.Combine(folder, target));
            return new MediaSource(null, path is { } p && !p.StartsWith(@"\\", StringComparison.Ordinal) && File.Exists(p) ? p : null);
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return new MediaSource(null, null);
        }
    }

    public Stream Open(OfficePackage package) => Part is { } part ? package.OpenRead(part) : File.OpenRead(Path!);
}

/// <summary>Looks through the films and sounds of a presentation before the show: what will not play, what is not stored in the file.</summary>
public static class MediaCheck
{
    /// <summary>What can be told from the files themselves, without playing anything. Any thread; reads every slide.</summary>
    /// <param name="folder">Where the presentation is saved, for files beside it.</param>
    public static IReadOnlyList<MediaProblem> Look(Presentation presentation, OfficePackage package, string? folder, CancellationToken cancel = default)
    {
        var found = new List<MediaProblem>();
        for (var i = 0; i < presentation.Slides.Length; i++)
        {
            cancel.ThrowIfCancellationRequested();
            var slide = presentation.Slides[i];
            foreach (var shape in slide.AllShapes().OfType<PictureShape>())
            {
                if (shape.Media is not { } media) continue;
                var address = package.RelById(slide.Part, media.RelId)?.Target ?? "";
                var source = MediaSource.Of(package, slide.Part, media, folder);
                if (source is null or { Part: null, Path: null })
                {
                    Add(MediaTrouble.Missing, address);
                    continue;
                }
                if (source.Path is { } outside) Add(MediaTrouble.Linked, outside);
                try
                {
                    using var s = source.Open(package);
                    var (kind, codec) = MediaKind.Of(s);
                    if (kind is null) Add(MediaTrouble.Format, source.Part ?? source.Path!);
                    else if (codec is not null) Add(MediaTrouble.Codec, source.Part ?? source.Path!, codec);
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException or InvalidDataException)
                {
                    Add(MediaTrouble.Missing, source.Part ?? source.Path!);
                }

                void Add(MediaTrouble trouble, string target, string? detail = null) => found.Add(new MediaProblem(i, shape.Id, shape.Name, media.IsVideo, trouble, target) { Detail = detail });
            }
        }
        return found;
    }
}

/// <summary>Recognizes sound and film files by their first bytes; the name of a file says little.</summary>
internal static class MediaKind
{
    private const int LargestIndex = 32 << 20;

    /// <returns>The kind ("wav", "mp3", "mp4", "asf", "avi", "mpeg", "aac"), null = Windows does not play it; and a compression that is not in every Windows.</returns>
    public static (string? Kind, string? Codec) Of(Stream s)
    {
        Span<byte> h = stackalloc byte[16];
        var n = s.ReadAtLeast(h, h.Length, throwOnEndOfStream: false);
        h = h[..n];
        if (n < 4) return (null, null);
        if (Is(h, 0, "RIFF")) return Is(h, 8, "WAVE") ? ("wav", null) : Is(h, 8, "AVI ") ? ("avi", null) : (null, null);
        if (Is(h, 0, "ID3")) return ("mp3", null);
        if (h[0] == 0xFF && (h[1] & 0xE0) == 0xE0) return ((h[1] & 0x06) == 0 ? "aac" : "mp3", null);
        if (h is [0x30, 0x26, 0xB2, 0x75, ..]) return ("asf", null);
        if (h is [0, 0, 1, 0xBA or 0xB3, ..] or [0x47, ..]) return ("mpeg", null);
        return Is(h, 4, "ftyp") || Is(h, 4, "moov") || Is(h, 4, "mdat") || Is(h, 4, "wide") || Is(h, 4, "free") ? ("mp4", CodecOf(s, h.ToArray())) : (null, null);
    }

    private static bool Is(ReadOnlySpan<byte> b, int at, string word)
    {
        if (b.Length < at + word.Length) return false;
        for (var i = 0; i < word.Length; i++)
            if (b[at + i] != word[i]) return false;
        return true;
    }

    /// <summary>Walks through the boxes of an mp4 to its index and reads the names of the compressions there.</summary>
    private static string? CodecOf(Stream s, byte[] head)
    {
        var ahead = head.AsMemory();
        var box = new byte[16];
        while (true)
        {
            if (!Read(box.AsSpan(0, 8))) return null;
            long size = BinaryPrimitives.ReadUInt32BigEndian(box);
            var length = 8;
            if (size == 1)
            {
                if (!Read(box.AsSpan(8, 8))) return null;
                size = (long)BinaryPrimitives.ReadUInt64BigEndian(box.AsSpan(8));
                length = 16;
            }
            var rest = size - length;
            if (Is(box, 4, "moov"))
            {
                if (rest is <= 0 or > LargestIndex) return null;
                var index = new byte[rest];
                if (!Read(index)) return null;
                for (var i = 0; i + 20 < index.Length; i++)
                {
                    if (index[i] != 's' || !Is(index, i, "stsd")) continue;
                    var name = System.Text.Encoding.ASCII.GetString(index, i + 16, 4);
                    if (name is "hvc1" or "hev1" or "av01" or "vp09" or "dvh1" or "dvhe") return name;
                }
                return null;
            }
            if (size == 0 || rest < 0) return null;
            Skip(rest);
        }

        bool Read(Span<byte> into)
        {
            var from = Math.Min(ahead.Length, into.Length);
            ahead.Span[..from].CopyTo(into);
            ahead = ahead[from..];
            return into.Length == from || s.ReadAtLeast(into[from..], into.Length - from, throwOnEndOfStream: false) == into.Length - from;
        }

        void Skip(long n)
        {
            var from = (int)Math.Min(ahead.Length, n);
            ahead = ahead[from..];
            n -= from;
            if (s.CanSeek) s.Seek(n, SeekOrigin.Current);
            else
            {
                var buffer = new byte[81920];
                while (n > 0 && s.Read(buffer, 0, (int)Math.Min(n, buffer.Length)) is > 0 and var got) n -= got;
            }
        }
    }
}
