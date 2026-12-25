using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows;

namespace BetterNotepad.Office.Tests.Clips;

/// <summary>
/// What the real Word and Excel hand over for a small invented text and table (tools/OfficeCorpus/data-object.ps1; names and paths replaced by
/// others of the same length), given out as a program that is not this one does on the clipboard: raw bytes per format, through COM.
/// </summary>
internal static class OfficeClips
{
    public static System.Windows.IDataObject Of(string program, params string[] formats)
    {
        using var zip = new ZipArchive(typeof(OfficeClips).Assembly.GetManifestResourceStream("office.zip")!);
        var all = new List<(string, byte[])>();
        foreach (var e in zip.Entries.Where(e => e.FullName.StartsWith(program + "/", StringComparison.Ordinal) && (formats.Length == 0 || formats.Contains(e.Name))))
        {
            using var s = e.Open();
            using var m = new MemoryStream();
            s.CopyTo(m);
            all.Add((e.Name, m.ToArray()));
        }
        Assert.NotEmpty(all);
        return new DataObject(new Foreign(all));
    }

    private sealed class Foreign(List<(string Name, byte[] Bytes)> all) : System.Runtime.InteropServices.ComTypes.IDataObject
    {
        private const int BadFormat = unchecked((int)0x80040064), NotThere = unchecked((int)0x80004001);

        private readonly Dictionary<short, byte[]> _bytes = all.ToDictionary(static x => Id(x.Name), static x => x.Bytes);

        private static short Id(string name) => name switch { "Text" => 1, "UnicodeText" => 13, _ => unchecked((short)DataFormats.GetDataFormat(name).Id) };

        private static FORMATETC Kind(short id) => new() { cfFormat = id, dwAspect = DVASPECT.DVASPECT_CONTENT, lindex = -1, tymed = TYMED.TYMED_HGLOBAL };

        public void GetData(ref FORMATETC format, out STGMEDIUM medium)
        {
            if (QueryGetData(ref format) != 0) throw new COMException("format", BadFormat);
            var bytes = _bytes[format.cfFormat];
            var memory = Marshal.AllocHGlobal(bytes.Length);
            Marshal.Copy(bytes, 0, memory, bytes.Length);
            medium = new STGMEDIUM { tymed = TYMED.TYMED_HGLOBAL, unionmember = memory };
        }

        public int QueryGetData(ref FORMATETC format) => _bytes.ContainsKey(format.cfFormat) && (format.tymed & TYMED.TYMED_HGLOBAL) != 0 ? 0 : BadFormat;

        public IEnumFORMATETC EnumFormatEtc(DATADIR direction) => new List([.. _bytes.Keys.Select(Kind)]);

        public void GetDataHere(ref FORMATETC format, ref STGMEDIUM medium) => throw new COMException("format", BadFormat);
        public int GetCanonicalFormatEtc(ref FORMATETC formatIn, out FORMATETC formatOut) { formatOut = formatIn; return NotThere; }
        public void SetData(ref FORMATETC formatIn, ref STGMEDIUM medium, bool release) => throw new COMException("read only", NotThere);
        public int DAdvise(ref FORMATETC format, ADVF advf, IAdviseSink adviseSink, out int connection) { connection = 0; return NotThere; }
        public void DUnadvise(int connection) { }
        public int EnumDAdvise(out IEnumSTATDATA? enumAdvise) { enumAdvise = null; return NotThere; }
    }

    private sealed class List(FORMATETC[] all) : IEnumFORMATETC
    {
        private int _at;

        public int Next(int celt, FORMATETC[] rgelt, int[]? pceltFetched)
        {
            var n = 0;
            while (n < celt && _at < all.Length) rgelt[n++] = all[_at++];
            if (pceltFetched is { Length: > 0 }) pceltFetched[0] = n;
            return n == celt ? 0 : 1;
        }

        public int Skip(int celt) => (_at += celt) <= all.Length ? 0 : 1;
        public int Reset() => _at = 0;
        public void Clone(out IEnumFORMATETC newEnum) => newEnum = new List(all) { _at = _at };
    }
}
