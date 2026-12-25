using System.IO;

namespace BetterNotepad.Office.Wpf.Drawing;

/// <summary>
/// The bytes of a picture for as long as it is decoded. A BitmapImage keeps its stream for life, also when it was told to take all pixels at
/// once and never reads there again: the file of a photo, some megabytes, would stay in memory beside its pixels. Closed, this one lets go of it.
/// </summary>
internal sealed class LentStream(byte[] data) : Stream
{
    private MemoryStream? _data = new(data, writable: false);

    private MemoryStream Data => _data ?? throw new ObjectDisposedException(nameof(LentStream));

    public override bool CanRead => _data is not null;
    public override bool CanSeek => _data is not null;
    public override bool CanWrite => false;
    public override long Length => Data.Length;
    public override long Position { get => Data.Position; set => Data.Position = value; }

    public override int Read(byte[] buffer, int offset, int count) => Data.Read(buffer, offset, count);
    public override int Read(Span<byte> buffer) => Data.Read(buffer);
    public override int ReadByte() => Data.ReadByte();
    public override long Seek(long offset, SeekOrigin origin) => Data.Seek(offset, origin);
    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing)
    {
        _data = null;
        base.Dispose(disposing);
    }
}
