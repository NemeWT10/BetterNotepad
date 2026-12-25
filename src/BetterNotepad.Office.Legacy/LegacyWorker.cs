using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Text;

namespace BetterNotepad.Office.Legacy;

/// <summary>
/// The other side of <see cref="WorkerProcess"/>: the program started with <see cref="Flag"/> converts one file and ends.
/// The file and its password come through standard input and the result leaves through standard output: nothing is written to disk.
/// </summary>
public static partial class LegacyWorker
{
    /// <summary>The only argument of the program when it is started as a converter.</summary>
    public const string Flag = "--convert-office";

    internal const uint Magic = 0x31574C42; // "BLW1"
    internal const byte Converted = 0xFF;

    /// <summary>Converts what standard input holds; the exit code is 0 when an answer was written (a refusal is an answer too).</summary>
    public static int Run(string[] args)
    {
        if (!args.Contains(Flag, StringComparer.Ordinal)) return 2;
        if (OperatingSystem.IsWindows()) SetErrorMode(0x0001 | 0x0002); // a crash here is expected with broken files: no crash window, no report
        using var input = Console.OpenStandardInput();
        using var output = Console.OpenStandardOutput();
        // the library may print; standard output belongs to the answer
        Console.SetOut(TextWriter.Null);
        Console.SetError(TextWriter.Null);
        try
        {
            var head = new byte[14];
            input.ReadExactly(head);
            if (BinaryPrimitives.ReadUInt32LittleEndian(head) != Magic) return 2;
            var kind = (LegacyKind)head[4];
            var passwordBytes = BinaryPrimitives.ReadInt32LittleEndian(head.AsSpan(6));
            var length = BinaryPrimitives.ReadInt32LittleEndian(head.AsSpan(10));
            if (passwordBytes is < 0 or > 4096 || length is < 0 or > (int)LegacyConverter.MaxLength) return 2;
            var password = new byte[passwordBytes];
            input.ReadExactly(password);
            var file = new byte[length];
            input.ReadExactly(file);

            byte status = Converted;
            byte[]? answer = null;
            // parsers of nested structures are recursive: a large stack lets them go as deep as real files do
            var thread = new Thread(() =>
            {
                try
                {
                    answer = LegacyConverter.ConvertHere(kind, file, head[5] == 0 ? null : Encoding.Unicode.GetString(password));
                }
                catch (LegacyException e)
                {
                    (status, answer) = ((byte)e.Problem, Encoding.UTF8.GetBytes(e.Message));
                }
            }, 64 << 20);
            thread.Start();
            thread.Join();
            var answerHead = new byte[9];
            BinaryPrimitives.WriteUInt32LittleEndian(answerHead, Magic);
            answerHead[4] = status;
            BinaryPrimitives.WriteInt32LittleEndian(answerHead.AsSpan(5), answer!.Length);
            output.Write(answerHead);
            output.Write(answer);
            output.Flush();
            return 0;
        }
        catch (Exception e) when (e is IOException or OutOfMemoryException)
        {
            return 3; // the caller went away, or the limit was reached
        }
    }

    [LibraryImport("kernel32.dll")]
    private static partial uint SetErrorMode(uint mode);
}
