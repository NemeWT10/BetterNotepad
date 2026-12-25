using System.Buffers.Binary;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>Numbers of the records of an old presentation.</summary>
internal static class Ppt
{
    public const int Document = 1000, DocumentAtom = 1001, Slide = 1006, SlideAtom = 1007, Notes = 1008, NotesAtom = 1009, Environment = 1010, SlidePersist = 1011, MainMaster = 1016, ShowInfo = 1017,
        ShowDocInfo = 1025, ExternalObjects = 1033, DrawingGroup = 1035, Drawing = 1036, NewTheme = 1038, NewColorMap = 1039, NewLayout = 1054, NewShapeId = 1055, NewFooterPlace = 1056, NewLayoutId = 1058,
        NewTextStyles = 1059, NewNotesStyles = 1063, NewTableStyles = 1064, List = 2000, Fonts = 2005, Sounds = 2020, Sound = 2022, SoundData = 2023, ColorScheme = 2032, Blips9 = 2040, Blip9 = 2041,
        ObjectRef = 3009, Placeholder = 3011, NewPlaceholderId = 3037, OutlineText = 3998, TextHeader = 3999, TextChars = 4000, TextStyle = 4001, MasterTextStyle = 4002, MasterStyle = 4003, CharDefaults = 4004,
        ParaDefaults = 4005, Ruler = 4006, TextBytes = 4008, SpecialDefaults = 4009, SpecialInfo = 4010, TextStyle9 = 4012, MasterStyle9 = 4013, OutlineProps9 = 4014, OutlineHeader9 = 4015, Defaults9 = 4016, Font = 4023,
        Text = 4026, LinkAtom = 4051, Link = 4055, NumberField = 4056, HeadersFooters = 4057, HeadersFootersAtom = 4058, LinkRange = 4063, SlideList = 4080, AnimationAtom = 4081, Action = 4082, ActionAtom = 4083,
        UserEdit = 4085, CurrentUser = 4086, DateField = 4087, GenericDateField = 4088, HeaderField = 4089, FooterField = 4090, Media = 4100, Video = 4101, Avi = 4102, Mci = 4103, Midi = 4109, Cd = 4110,
        WavEmbedded = 4111, WavLink = 4112, WavEmbeddedAtom = 4115, Animation = 4116, RtfDateField = 4117, Tags = 5000, BinaryTag = 5002, TagData = 5003, PersistDirectory = 6002, VisualPage = 11009, VisualShape = 11003,
        BuildList = 11010, Comment = 12000, CommentAtom = 12001, CryptSession = 12052;

    /// <summary>Lengths are counted in 576ths of an inch.</summary>
    public static long Emu(int units) => (long)Math.Round(units * 1587.5);

    public static byte Byte(this EscherRecord? r, int at) => r is not null && at < r.Data.Length ? r.Data.Span[at] : (byte)0;

    public static short I16(this EscherRecord r, int at) => (short)r.Short(at);

    /// <summary>The text of a string record, up to its first zero.</summary>
    public static string String(this EscherRecord? r) => r is null ? "" : Encoding.Unicode.GetString(r.Data.Span[..(r.Data.Length & ~1)]).Split('\0')[0];

    /// <summary>A string among the children by its number.</summary>
    public static string String(this EscherRecord r, int instance) => r.Children.Find(c => c.Type == Text && c.Instance == instance).String();

    /// <summary>What a later version added, by its name: "___PPT9" (2000), "___PPT10" (2002).</summary>
    public static List<EscherRecord> Added(this EscherRecord r, string version) =>
        r.Child(Tags)?.All(BinaryTag).FirstOrDefault(t => t.Child(Text).String() == version)?.Child(TagData) is { } data ? EscherRecord.Read(data.Data, any: true) : [];

    public static bool Is(this EscherRecord r, int type, int instance) => r.Type == type && r.Instance == instance;
}

/// <summary>
/// The objects of a .ppt by their number. A file saved quickly holds old versions of objects too: the newest edit says where
/// each object is, and whom to ask about the others.
/// </summary>
internal sealed class PptFile
{
    private const int MaxEdits = 10_000, MaxObjects = 1 << 20;

    private readonly byte[] _stream;
    private readonly Dictionary<int, int> _places = [];
    private readonly Action<int, Memory<byte>>? _open;

    private PptFile(byte[] stream, ReadOnlyMemory<byte> pictures, Action<int, Memory<byte>>? open, Dictionary<int, int> places) => (_stream, Pictures, _open, _places) = (stream, pictures, open, places);

    /// <summary>The pictures one after another; the list in the document says where each begins.</summary>
    public ReadOnlyMemory<byte> Pictures { get; }

    public int DocumentId { get; private set; }

    /// <summary>One object, read anew at every call; null when it is not there.</summary>
    public EscherRecord? Object(int id)
    {
        if (!_places.TryGetValue(id, out var at) || at < 0 || at + 8 > _stream.Length) return null;
        ReadOnlyMemory<byte> data = _stream.AsMemory(at);
        if (_open is not null)
        {
            // the length is encrypted like everything else
            var head = _stream.AsSpan(at, 8).ToArray();
            _open(id, head);
            var length = 8 + (long)BinaryPrimitives.ReadUInt32LittleEndian(head.AsSpan(4));
            var copy = _stream.AsSpan(at, (int)Math.Min(length, _stream.Length - at)).ToArray();
            _open(id, copy);
            data = copy;
        }
        return EscherRecord.Read(data, one: true, any: true).FirstOrDefault();
    }

    /// <param name="status">Not Ok when the file is protected and the password does not open it; the result is null then.</param>
    /// <exception cref="InvalidDataException">The file has no usable list of its objects.</exception>
    public static PptFile? Open(IReadOnlyDictionary<string, byte[]> streams, string? password, out DecryptStatus status)
    {
        var stream = streams["PowerPoint Document"];
        streams.TryGetValue("Pictures", out var pictures);
        var places = new Dictionary<int, int>();
        int document = 0, session = 0;
        var first = true;
        var at = LastEdit(streams, stream);
        var seen = new HashSet<int>();
        while (at > 0 && at + 8 + 28 <= stream.Length && seen.Count < MaxEdits && seen.Add(at))
        {
            var edit = EscherRecord.Read(stream.AsMemory(at), one: true, any: true)[0];
            if (edit.Type != Ppt.UserEdit) break;
            if (first) (document, session, first) = (edit.Int(16), edit.Data.Length >= 32 ? edit.Int(28) : 0, false);
            Directory(stream, edit.Int(12), places);
            at = edit.Int(8);
        }
        if (first || places.Count == 0) throw new InvalidDataException("The presentation does not say where its objects are.");

        status = DecryptStatus.Ok;
        Action<int, Memory<byte>>? open = null;
        if (session != 0 && places.TryGetValue(session, out var place) && place >= 0 && place + 8 <= stream.Length && BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(place + 2)) == Ppt.CryptSession)
        {
            // marked as holding other records, but what it holds is the header of the encryption
            var header = stream.AsSpan(place + 8, (int)Math.Min(BinaryPrimitives.ReadUInt32LittleEndian(stream.AsSpan(place + 4)), stream.Length - place - 8));
            status = BinaryCrypto.FindPowerPointKey(header, password, out open);
            if (open is null) return null;
            if (pictures is not null) OpenPictures(pictures = (byte[])pictures.Clone(), open);
        }
        return new PptFile(stream, pictures, open, places) { DocumentId = document };
    }

    /// <summary>The stream of the current user says where the newest edit is; without it the last one in the file is taken.</summary>
    private static int LastEdit(IReadOnlyDictionary<string, byte[]> streams, byte[] stream)
    {
        if (streams.TryGetValue("Current User", out var user) && user.Length >= 20)
        {
            var at = BinaryPrimitives.ReadInt32LittleEndian(user.AsSpan(16));
            if (at > 0 && at + 8 <= stream.Length && BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2)) == Ppt.UserEdit) return at;
        }
        var last = 0;
        for (var at = 0L; at + 8 <= stream.Length; at += 8 + BinaryPrimitives.ReadUInt32LittleEndian(stream.AsSpan((int)at + 4)))
            if (BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan((int)at + 2)) == Ppt.UserEdit) last = (int)at;
        return last;
    }

    private static void Directory(byte[] stream, int at, Dictionary<int, int> places)
    {
        if (at < 0 || at + 8 > stream.Length) return;
        var r = EscherRecord.Read(stream.AsMemory(at), one: true, any: true)[0];
        if (r.Type != Ppt.PersistDirectory) return;
        for (var i = 0; i + 4 <= r.Data.Length;)
        {
            var head = (uint)r.Int(i);
            int id = (int)(head & 0xFFFFF), count = (int)(head >> 20);
            i += 4;
            for (var n = 0; n < count && i + 4 <= r.Data.Length && places.Count < MaxObjects; n++, i += 4) places.TryAdd(id + n, r.Int(i));
        }
    }

    /// <summary>Every field of a picture is encrypted for itself, always from the start of the same key.</summary>
    private static void OpenPictures(byte[] all, Action<int, Memory<byte>> open)
    {
        var at = 0;
        bool Next(int count)
        {
            if (count < 0 || at + (long)count > all.Length) return false;
            open(0, all.AsMemory(at, count));
            at += count;
            return true;
        }
        while (Next(8))
        {
            int kind = BinaryPrimitives.ReadUInt16LittleEndian(all.AsSpan(at - 8)) >> 4, type = BinaryPrimitives.ReadUInt16LittleEndian(all.AsSpan(at - 6));
            var end = at + (long)BinaryPrimitives.ReadUInt32LittleEndian(all.AsSpan(at - 4));
            if (end > all.Length) return;
            if (type == EscherRecord.BlipEntry)
            {
                foreach (var part in new[] { 1, 1, 16, 2, 4, 4, 4, 1, 1, 1, 1 })
                    if (!Next(part)) return;
                if (!Next(all[at - 3])) return;
                if (at >= end) continue;
                if (!Next(8)) return;
                (kind, type) = (BinaryPrimitives.ReadUInt16LittleEndian(all.AsSpan(at - 8)) >> 4, BinaryPrimitives.ReadUInt16LittleEndian(all.AsSpan(at - 6)));
            }
            if (!Next(16) || ((kind & 1) != 0 && !Next(16)) || !Next(type is >= 0xF01A and <= 0xF01C ? 34 : 1) || !Next((int)(end - at))) return;
        }
    }
}
