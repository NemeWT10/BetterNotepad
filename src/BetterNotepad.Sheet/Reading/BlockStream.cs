using System.Collections.Concurrent;

namespace BetterNotepad.Sheet.Reading;

/// <summary>Reads a stream ahead on another thread in big blocks: unpacking a large sheet and parsing it then run side by side.</summary>
internal sealed class BlockStream : IDisposable
{
    private const int BlockSize = 1 << 19, Blocks = 4;

    private readonly Stream _source;
    private readonly BlockingCollection<(byte[] Data, int Length)> _full = new(Blocks);
    private readonly BlockingCollection<byte[]> _empty = new(Blocks + 1);
    private readonly CancellationTokenSource _stop = new();
    private readonly Task _task;
    private Exception? _error;
    private byte[]? _block;
    private int _at, _length;

    public BlockStream(Stream source)
    {
        _source = source;
        for (var i = 0; i < Blocks; i++) _empty.Add(new byte[BlockSize]);
        _task = Task.Run(Fill);
    }

    private void Fill()
    {
        try
        {
            while (true)
            {
                var b = _empty.Take(_stop.Token);
                var n = _source.ReadAtLeast(b, b.Length, throwOnEndOfStream: false);
                if (n > 0) _full.Add((b, n), _stop.Token);
                if (n < b.Length) break;
            }
        }
        catch (OperationCanceledException) { }
        catch (Exception e)
        {
            _error = e;
        }
        finally
        {
            _full.CompleteAdding();
        }
    }

    public int Read(Span<byte> into)
    {
        if (_at == _length)
        {
            if (_block is not null) _empty.Add(_block);
            _block = null;
            if (!_full.TryTake(out var next, Timeout.Infinite))
            {
                if (_error is not null) throw new InvalidDataException("The sheet is damaged.", _error);
                return 0;
            }
            (_block, _length) = next;
            _at = 0;
        }
        var n = Math.Min(into.Length, _length - _at);
        _block.AsSpan(_at, n).CopyTo(into);
        _at += n;
        return n;
    }

    public void Dispose()
    {
        _stop.Cancel();
        _task.Wait();
        _source.Dispose();
        _full.Dispose();
        _empty.Dispose();
        _stop.Dispose();
    }
}
