using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Text;
using BetterNotepad.Office.Formats;

namespace BetterNotepad.Office.Legacy;

/// <summary>
/// The other side of <see cref="WorkerProcess"/>: the program started with <see cref="Flag"/> converts one file and ends.
/// The file and its password come through standard input and the result leaves through standard output: nothing is written to disk.
/// </summary>
public static partial class FormatWorker
{
    /// <summary>The only argument of the program when it is started as a converter.</summary>
    public const string Flag = "--convert-office";

    internal const uint Magic = 0x32574C42; // "BLW2"
    internal const byte Converted = 0xFF;

    // request: magic, format, flags, bytes of the password, bytes of the file; both follow
    internal const int RequestHead = 14;
    internal const int HasPassword = 1, Writes = 2, InPolish = 4;

    // answer: magic, Converted or the problem, bytes of the result (or the message), how many losses; the losses (kind, count) and the result follow
    internal const int AnswerHead = 10;
    internal const int LossSize = 5;

    /// <summary>Exit code: there was a result, but no memory left to give it back.</summary>
    internal const int OutOfMemory = 4;

    /// <summary>Converts what standard input holds; the exit code is 0 when an answer was written (a refusal is an answer too).</summary>
    /// <param name="register">Adds the converters of other libraries.</param>
    public static int Run(string[] args, Action? register = null)
    {
        if (!args.Contains(Flag, StringComparer.Ordinal)) return 2;
        if (OperatingSystem.IsWindows()) SetErrorMode(0x0001 | 0x0002); // a crash here is expected with broken files: no crash window, no report
        using var input = Console.OpenStandardInput();
        using var output = Console.OpenStandardOutput();
        // the library may print; standard output belongs to the answer
        Console.SetOut(TextWriter.Null);
        Console.SetError(TextWriter.Null);
        FormatConverter.RegisterOwn();
        register?.Invoke();
        try
        {
            var head = new byte[RequestHead];
            input.ReadExactly(head);
            if (BinaryPrimitives.ReadUInt32LittleEndian(head) != Magic) return 2;
            var passwordBytes = BinaryPrimitives.ReadInt32LittleEndian(head.AsSpan(6));
            var length = BinaryPrimitives.ReadInt32LittleEndian(head.AsSpan(10));
            if (passwordBytes is < 0 or > 4096 || length is < 0 or > (int)FormatConverter.MaxLength) return 2;
            var password = new byte[passwordBytes];
            input.ReadExactly(password);
            var file = new byte[length];
            input.ReadExactly(file);
            var request = new WorkerRequest((head[5] & Writes) != 0, (ForeignFormat)head[4], file,
                new ForeignOptions { Password = (head[5] & HasPassword) == 0 ? null : Encoding.Unicode.GetString(password), Polish = (head[5] & InPolish) != 0 });

            byte status = Converted;
            ForeignResult? result = null;
            // parsers of nested structures are recursive: a large stack lets them go as deep as real files do
            var thread = new Thread(() =>
            {
                try
                {
                    result = FormatConverter.ConvertHere(request);
                }
                catch (ForeignException e)
                {
                    (status, result) = ((byte)e.Problem, new ForeignResult(Encoding.UTF8.GetBytes(e.Message)));
                }
            }, 64 << 20);
            thread.Start();
            thread.Join();
            var losses = result!.Losses.GroupBy(l => l.Kind).Take(byte.MaxValue).Select(g => new ForeignLoss(g.Key, (int)Math.Min(int.MaxValue, g.Sum(l => (long)l.Count)))).ToList();
            var answerHead = new byte[AnswerHead + losses.Count * LossSize];
            BinaryPrimitives.WriteUInt32LittleEndian(answerHead, Magic);
            answerHead[4] = status;
            BinaryPrimitives.WriteInt32LittleEndian(answerHead.AsSpan(5), result.Bytes.Length);
            answerHead[9] = (byte)losses.Count;
            for (var i = 0; i < losses.Count; i++)
            {
                var at = AnswerHead + i * LossSize;
                answerHead[at] = (byte)losses[i].Kind;
                BinaryPrimitives.WriteInt32LittleEndian(answerHead.AsSpan(at + 1), losses[i].Count);
            }
            output.Write(answerHead);
            output.Write(result.Bytes);
            output.Flush();
            return 0;
        }
        catch (IOException)
        {
            return 3; // the caller went away
        }
        catch (OutOfMemoryException)
        {
            return OutOfMemory;
        }
    }

    [LibraryImport("kernel32.dll")]
    private static partial uint SetErrorMode(uint mode);
}
