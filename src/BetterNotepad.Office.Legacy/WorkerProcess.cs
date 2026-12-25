using System.Buffers.Binary;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using BetterNotepad.Office.Formats;

namespace BetterNotepad.Office.Legacy;

/// <summary>One conversion as it is sent to the worker.</summary>
/// <param name="Write">From the package to the format; else from the format to the package.</param>
internal sealed record WorkerRequest(bool Write, ForeignFormat Format, byte[] File, ForeignOptions Options);

/// <summary>
/// Runs one conversion in a process of its own. Whatever a broken file does to the parser — an endless loop, a stack overflow,
/// memory without end — ends that process and never this one: it lives in a job with a memory limit that dies with its handle.
/// </summary>
internal static partial class WorkerProcess
{
    private const long Megabyte = 1 << 20;

    /// <summary>What the runtime and the largest usual files need, plus room that grows with the file. The flat formats are put together as one text.</summary>
    internal static long MemoryLimit(WorkerRequest request) => Math.Min(3072 * Megabyte, 2048 * Megabyte + request.File.LongLength * (request switch { { Write: true, Format: ForeignFormat.Fodt or ForeignFormat.Fods or ForeignFormat.Fodp } => 400, _ => IsPacked(request) ? 40 : 12 }));

    /// <summary>A zip: the XML of a sheet is forty times as large as what the file holds of it.</summary>
    private static bool IsPacked(WorkerRequest r) => r.Write || r.File.AsSpan().StartsWith("PK"u8);

    /// <param name="limit">
    /// How long a converter that is at work may take. On a busy computer it may hardly get to work: then it has three times as long,
    /// and what is said in the end is not that the file is damaged.
    /// </param>
    /// <param name="test">Tells the converter of the tests how to misbehave.</param>
    /// <param name="started">Gets the number of the process, for tests that watch it end.</param>
    public static async Task<ForeignResult> Convert(string program, WorkerRequest request, TimeSpan limit, CancellationToken cancel, string? test = null, Action<int>? started = null)
    {
        cancel.ThrowIfCancellationRequested();
        var start = new ProcessStartInfo(program)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            WorkingDirectory = Environment.SystemDirectory,
        };
        start.ArgumentList.Add(FormatWorker.Flag);
        // a heap limit of its own makes the runtime collect in time instead of running into the limit of the job
        start.Environment["DOTNET_GCHeapHardLimit"] = (MemoryLimit(request) * 3 / 4).ToString("X");
        start.Environment["DOTNET_gcConcurrent"] = "0";
        start.Environment["DOTNET_DbgEnableMiniDump"] = "0";
        if (test is not null) start.Environment["LEGACY_HOST_TEST"] = test;

        using var job = new Job(MemoryLimit(request));
        using var process = new Process { StartInfo = start };
        try
        {
            process.Start();
            // the converter waits for its input, so nothing of the file is touched before the limits hold
            job.Add(process);
            started?.Invoke(process.Id);
        }
        catch (Win32Exception e)
        {
            Stop(process);
            throw new ForeignException(ForeignProblem.Failed, "The converter could not be started.", e);
        }
        try
        {
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancel);
            var clock = Stopwatch.StartNew();
            var idle = false;
            using var watch = new Timer(_ =>
            {
                idle = WorkOf(process) < limit / 2;
                if (idle && clock.Elapsed < limit * 3) return;
                try
                {
                    timeout.Cancel();
                }
                catch (ObjectDisposedException)
                {
                    // it answered at this very moment
                }
            }, null, limit, limit / 4);
            // reads and writes of these pipes cannot be cancelled: ending the process breaks them off
            using var stop = timeout.Token.Register(() => Stop(process));
            try
            {
                // reading starts at once: a converter that refuses early must not block the writing
                var reading = Answer(process.StandardOutput.BaseStream);
                try
                {
                    await Ask(process.StandardInput.BaseStream, request).ConfigureAwait(false);
                }
                catch (IOException)
                {
                    // it ended before it took everything: the missing answer tells
                }
                return await reading.ConfigureAwait(false);
            }
            catch (ForeignException e) when (e.InnerException is IOException && !timeout.IsCancellationRequested && FormatConverter.IsLarge(request) && EndedWithoutMemory(process))
            {
                throw FormatConverter.TooLarge(e);
            }
            catch (ForeignException e) when (e.InnerException is IOException && timeout.IsCancellationRequested)
            {
                cancel.ThrowIfCancellationRequested();
                throw idle ? new ForeignException(ForeignProblem.Failed, "The conversion got no time from the computer.")
                    : new ForeignException(ForeignProblem.Damaged, "The conversion took too long; the file is most likely damaged.");
            }
        }
        finally
        {
            Stop(process);
        }
    }

    private static async Task Ask(Stream to, WorkerRequest request)
    {
        var (file, password) = (request.File, request.Options.Password);
        var letters = Encoding.Unicode.GetBytes(password ?? "");
        var head = new byte[FormatWorker.RequestHead + letters.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(head, FormatWorker.Magic);
        head[4] = (byte)request.Format;
        head[5] = (byte)((password is null ? 0 : FormatWorker.HasPassword) | (request.Write ? FormatWorker.Writes : 0) | (request.Options.Polish ? FormatWorker.InPolish : 0));
        BinaryPrimitives.WriteInt32LittleEndian(head.AsSpan(6), letters.Length);
        BinaryPrimitives.WriteInt32LittleEndian(head.AsSpan(10), file.Length);
        letters.CopyTo(head, FormatWorker.RequestHead);
        try
        {
            await to.WriteAsync(head).ConfigureAwait(false);
            await to.WriteAsync(file).ConfigureAwait(false);
            await to.FlushAsync().ConfigureAwait(false);
            to.Close();
        }
        finally
        {
            Array.Clear(head);
            Array.Clear(letters);
        }
    }

    private static async Task<ForeignResult> Answer(Stream from)
    {
        try
        {
            var head = new byte[FormatWorker.AnswerHead];
            await from.ReadExactlyAsync(head).ConfigureAwait(false);
            var length = BinaryPrimitives.ReadInt32LittleEndian(head.AsSpan(5));
            int losses = head[9];
            if (BinaryPrimitives.ReadUInt32LittleEndian(head) != FormatWorker.Magic || length < 0) throw NoAnswer();
            var list = new byte[losses * FormatWorker.LossSize];
            await from.ReadExactlyAsync(list).ConfigureAwait(false);
            var answer = new byte[length];
            await from.ReadExactlyAsync(answer).ConfigureAwait(false);
            if (head[4] != FormatWorker.Converted) throw new ForeignException((ForeignProblem)head[4], Encoding.UTF8.GetString(answer));
            return new ForeignResult(answer, [.. Enumerable.Range(0, losses).Select(i => i * FormatWorker.LossSize).Select(at => new ForeignLoss((LossKind)list[at], BinaryPrimitives.ReadInt32LittleEndian(list.AsSpan(at + 1))))]);
        }
        catch (IOException e) // the end of the stream too: the process crashed or was stopped by its memory limit
        {
            throw NoAnswer(e);
        }
    }

    private static ForeignException NoAnswer(Exception? inner = null) => new(ForeignProblem.Damaged, "The conversion ended without a result; the file is most likely damaged.", inner);

    private static TimeSpan WorkOf(Process process)
    {
        try
        {
            return process.TotalProcessorTime;
        }
        catch (Exception e) when (e is InvalidOperationException or Win32Exception)
        {
            return TimeSpan.Zero; // it is gone: whoever waits for its answer knows already
        }
    }

    /// <summary>By its own word, or because the runtime found no memory to go on with.</summary>
    private static bool EndedWithoutMemory(Process process)
    {
        try
        {
            return process.WaitForExit(5000) && process.ExitCode is FormatWorker.OutOfMemory or unchecked((int)0x8007000E);
        }
        catch (Exception e) when (e is InvalidOperationException or Win32Exception)
        {
            return false;
        }
    }

    private static void Stop(Process process)
    {
        try
        {
            if (!process.HasExited) process.Kill();
        }
        catch (Exception e) when (e is InvalidOperationException or Win32Exception)
        {
            // never started, or gone in the meantime
        }
    }

    /// <summary>A job object: closing it ends the process in it, also when this program itself is killed.</summary>
    private sealed partial class Job : IDisposable
    {
        private const uint LimitProcessMemory = 0x100, LimitJobMemory = 0x200, LimitActive = 0x8, KillOnClose = 0x2000, DieOnException = 0x400, LimitPriority = 0x20;
        private const uint Normal = 0x20; // somebody is waiting for the file

        private nint _handle;

        public Job(long memory)
        {
            _handle = CreateJobObjectW(0, 0);
            if (_handle == 0) throw new ForeignException(ForeignProblem.Failed, "The converter could not be started.", new Win32Exception());
            var limits = new ExtendedLimits
            {
                Flags = LimitProcessMemory | LimitJobMemory | LimitActive | KillOnClose | DieOnException | LimitPriority,
                ActiveProcesses = 1,
                PriorityClass = Normal,
                ProcessMemory = (nuint)memory,
                JobMemory = (nuint)memory,
            };
            if (SetInformationJobObject(_handle, 9, ref limits, (uint)Marshal.SizeOf<ExtendedLimits>())) return;
            var error = new Win32Exception();
            Dispose();
            throw new ForeignException(ForeignProblem.Failed, "The converter could not be limited.", error);
        }

        /// <exception cref="Win32Exception">The process could not be put into the job.</exception>
        public void Add(Process process)
        {
            if (!AssignProcessToJobObject(_handle, process.Handle)) throw new Win32Exception();
        }

        public void Dispose()
        {
            if (_handle != 0) CloseHandle(_handle);
            _handle = 0;
        }

        /// <summary>JOBOBJECT_EXTENDED_LIMIT_INFORMATION, flat.</summary>
        [StructLayout(LayoutKind.Sequential)]
        private struct ExtendedLimits
        {
            public long ProcessTime, JobTime;
            public uint Flags;
            public nuint MinimumWorkingSet, MaximumWorkingSet;
            public uint ActiveProcesses;
            public nuint Affinity;
            public uint PriorityClass, SchedulingClass;
            public ulong ReadOperations, WriteOperations, OtherOperations, ReadBytes, WriteBytes, OtherBytes;
            public nuint ProcessMemory, JobMemory, PeakProcessMemory, PeakJobMemory;
        }

        [LibraryImport("kernel32.dll", SetLastError = true)]
        private static partial nint CreateJobObjectW(nint attributes, nint name);

        [LibraryImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static partial bool SetInformationJobObject(nint job, int kind, ref ExtendedLimits limits, uint size);

        [LibraryImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static partial bool AssignProcessToJobObject(nint job, nint process);

        [LibraryImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static partial bool CloseHandle(nint handle);
    }
}
