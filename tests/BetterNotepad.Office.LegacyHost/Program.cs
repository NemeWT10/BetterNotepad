using System.Diagnostics;
using BetterNotepad.Office.Legacy;

namespace BetterNotepad.Office.LegacyHost;

/// <summary>The converter process of the tests, with a few ways to misbehave, and a small command line tool.</summary>
internal static class Program
{
    private static int Main(string[] args)
    {
        if (args is [LegacyWorker.Flag])
        {
            var how = Environment.GetEnvironmentVariable("LEGACY_HOST_TEST");
            // like the real one it does nothing before its input comes: ending earlier would look as if it could not be started
            if (how is "overflow" or "memory" or "exit") Console.OpenStandardInput().ReadByte();
            switch (how)
            {
                case "hang":
                    while (true) Thread.SpinWait(1000);
                case "idle":
                    Thread.Sleep(Timeout.Infinite);
                    break;
                case "overflow":
                    return Deeper(1);
                case "memory":
                    var all = new List<byte[]>();
                    while (true)
                    {
                        all.Add(new byte[16 << 20]);
                        Array.Fill(all[^1], (byte)1);
                    }
                case "exit":
                    return 5;
            }
            return LegacyWorker.Run(args);
        }
        return args switch
        {
            ["convert", var from, var to, ..] => Convert(from, to, args.ElementAtOrDefault(3)),
            ["rows", var from] => Rows(from),
            ["shapes", var from] => Shapes(from),
            ["call", var from, ..] => Call(from, args.ElementAtOrDefault(2)),
            ["unprotect", var from, var to, var password] => Unprotect(from, to, password),
            ["protect", var from, var to, var password] => Protect(from, to, password),
            ["fuzz", var from, var count, ..] => Fuzz(from, int.Parse(count), args.Length > 3 ? int.Parse(args[3]) : 1),
            _ => 2,
        };
    }

    private static LegacyKind? KindOf(string file) => Path.GetExtension(file).ToLowerInvariant() switch
    {
        ".doc" => LegacyKind.Word, ".xls" => LegacyKind.Excel, ".ppt" or ".pps" or ".pot" => LegacyKind.PowerPoint, _ => null,
    };

    /// <summary>Converts the way the app does, in a process of its own, and shows how long it takes from start to end.</summary>
    private static int Call(string from, string? password)
    {
        for (var i = 0; i < 5; i++)
        {
            var time = Stopwatch.StartNew();
            using var file = File.OpenRead(from);
            var result = (KindOf(from) switch { LegacyKind.Word => LegacyConverter.ToDocxAsync(file, password), LegacyKind.PowerPoint => LegacyConverter.ToPptxAsync(file, password), _ => LegacyConverter.ToXlsxAsync(file, password) }).GetAwaiter().GetResult();
            Console.WriteLine($"{Path.GetFileName(from)}: {result.Length} bytes in {time.ElapsedMilliseconds} ms");
        }
        return 0;
    }

    private static int Unprotect(string from, string to, string password)
    {
        var file = File.ReadAllBytes(from);
        var time = Stopwatch.StartNew();
        var opened = Protection.OfficeCrypto.Decrypt(file, password);
        Console.WriteLine($"{Path.GetFileName(from)}: without {Protection.OfficeCrypto.Decrypt(file).Status}, wrong {Protection.OfficeCrypto.Decrypt(file, password + "x").Status}, right {opened.Status} ({time.ElapsedMilliseconds} ms)");
        if (opened.Package is { } package) File.WriteAllBytes(to, package);
        return opened.Package is null ? 1 : 0;
    }

    private static int Protect(string from, string to, string password)
    {
        File.WriteAllBytes(to, Protection.OfficeCrypto.Encrypt(File.ReadAllBytes(from), password));
        return 0;
    }

    /// <summary>
    /// Damages every old file of a folder in many ways and converts the results here, three at a time. What throws anything but
    /// the one expected kind of exception, takes long or a lot of memory is shown.
    /// </summary>
    private static int Fuzz(string folder, int count, int seed)
    {
        using (var me = Process.GetCurrentProcess()) me.PriorityClass = ProcessPriorityClass.BelowNormal;
        var files = Directory.GetFiles(folder).Where(f => Path.GetExtension(f) is ".doc" or ".xls").Order().ToArray();
        int bad = 0, converted = 0, refused = 0;
        var slowest = 0L;
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = 3 }, file =>
        {
            var kind = Path.GetExtension(file) == ".doc" ? LegacyKind.Word : LegacyKind.Excel;
            var good = File.ReadAllBytes(file);
            var streams = new OldFile(Protection.CompoundFile.Open(good)).Streams;
            for (var run = 0; run < count; run++)
            {
                var random = new Random(unchecked(seed * 1000003 + run * 31 + good.Length));
                byte[] bytes;
                if (run % 4 == 0)
                {
                    bytes = run % 8 == 0 ? good[..random.Next(good.Length)] : (byte[])good.Clone();
                    Damage(bytes, random);
                }
                else
                {
                    // the container stays whole, so that the damage reaches the reader of the content
                    var w = new Protection.CompoundWriter();
                    var hit = random.Next(streams.Count);
                    foreach (var (name, data) in streams)
                    {
                        var copy = (byte[])data.Clone();
                        if (hit-- == 0 || random.Next(3) == 0) Damage(copy, random);
                        w.Add(name, copy);
                    }
                    bytes = w.ToArray();
                }
                var time = Stopwatch.StartNew();
                var before = GC.GetAllocatedBytesForCurrentThread();
                var how = "";
                var thread = new Thread(() =>
                {
                    try
                    {
                        LegacyConverter.ConvertHere(kind, bytes);
                        Interlocked.Increment(ref converted);
                    }
                    catch (LegacyException)
                    {
                        Interlocked.Increment(ref refused);
                    }
                    catch (Exception e)
                    {
                        how = e.ToString();
                    }
                    before = GC.GetAllocatedBytesForCurrentThread();
                }, 64 << 20) { IsBackground = true };
                thread.Start();
                if (!thread.Join(10_000)) how = "hangs";
                InterlockedMax(ref slowest, time.ElapsedMilliseconds);
                if (how.Length == 0 && time.ElapsedMilliseconds > 3000) how = $"takes {time.ElapsedMilliseconds} ms";
                if (how.Length == 0 && before > 2L << 30) how = $"uses {before >> 20} MB";
                if (how.Length == 0) continue;
                Interlocked.Increment(ref bad);
                Console.WriteLine($"{Path.GetFileName(file)} run {run}: {how}");
                if (how == "hangs") break;
            }
        });
        Console.WriteLine($"{files.Length} files, {converted} converted, {refused} refused, {bad} bad, slowest {slowest} ms");
        return bad;

        static void Damage(byte[] bytes, Random random)
        {
            if (bytes.Length == 0) return;
            for (var i = random.Next(1, 12); i > 0; i--)
            {
                var at = random.Next(3) == 0 ? random.Next(Math.Min(bytes.Length, 1500)) : random.Next(bytes.Length);
                bytes[at] = random.Next(5) switch { 0 => 0xFF, 1 => 0, 2 => (byte)(bytes[at] ^ 1 << random.Next(8)), 3 => 0x7F, _ => (byte)random.Next(256) };
            }
        }

        static void InterlockedMax(ref long target, long value)
        {
            for (var seen = target; value > seen; seen = target)
                if (Interlocked.CompareExchange(ref target, value, seen) == seen) return;
        }
    }

    /// <summary>Shows the stored properties of the table rows of a .doc.</summary>
    private static int Rows(string path)
    {
        var old = new OldFile(Protection.CompoundFile.Open(File.ReadAllBytes(path)));
        var file = new Legacy.Word.DocFile(old.Streams);
        var last = "";
        for (var i = 0; i < file.Text.Length; i++)
        {
            if (file.Text[i] is not ('\a' or '\r')) continue;
            var changes = file.ParagraphChanges(i).Changes;
            if (!changes.Exists(c => c.Code is 0x2417 or 0x244C && c.Byte != 0)) continue;
            var line = string.Join(' ', changes.Select(c => $"{c.Code:X4}={System.Convert.ToHexString(c.Value.Span[..Math.Min(40, c.Value.Length)])}"));
            if (line != last) Console.WriteLine($"{i}: {last = line}");
        }
        return 0;
    }

    /// <summary>Shows the stored options of the shapes of a .doc.</summary>
    private static int Shapes(string path)
    {
        var file = new Legacy.Word.DocFile(new OldFile(Protection.CompoundFile.Open(File.ReadAllBytes(path))).Streams);
        var data = file.Entry(Legacy.Word.DocFile.DrawingInfo);
        for (var at = 8 + Legacy.Word.DocFile.I32(data.Span, 4); at + 9 < data.Length; at += 9 + Legacy.Word.DocFile.I32(data.Span, at + 5))
            foreach (var r in Legacy.Drawing.EscherRecord.Read(data[(at + 1)..], one: true)) Show(r, "");
        foreach (var (from, _, item) in file.Plc(Legacy.Word.DocFile.ShapesMain, 26)) Console.WriteLine($"{from}: {Legacy.Word.DocAnchor.Read(item.Span)}");
        return 0;

        static void Show(Legacy.Drawing.EscherRecord r, string indent)
        {
            Console.WriteLine($"{indent}{r.Type:X4} {r.Instance:X} {System.Convert.ToHexString(r.Data.Span[..Math.Min(64, r.Data.Length)])}");
            if (r.Type is 0xF00B or 0xF121 or 0xF122)
                Console.WriteLine(indent + "  " + string.Join(' ', Enumerable.Range(0, r.Instance).Where(i => (i + 1) * 6 <= r.Data.Length).Select(i => $"{r.Short(i * 6) & 0x3FFF:X3}={r.Int(i * 6 + 2):X}")));
            foreach (var c in r.Children) Show(c, indent + "  ");
        }
    }

    private static int Deeper(int n) => n == 0 ? 0 : Deeper(n + 1) + Deeper(n - 1);

    /// <summary>One file, or every .doc / .xls of a folder, in this process.</summary>
    private static int Convert(string from, string to, string? password)
    {
        var failed = 0;
        foreach (var file in Directory.Exists(from) ? Directory.GetFiles(from).Order().ToArray() : [from])
        {
            if (KindOf(file) is not { } k) continue;
            var target = Directory.Exists(to) ? Path.Combine(to, Path.GetFileName(file) + "x") : to;
            var time = Stopwatch.StartNew();
            try
            {
                File.WriteAllBytes(target, LegacyConverter.ConvertHere(k, File.ReadAllBytes(file), password));
                Console.WriteLine($"{Path.GetFileName(file)}: {time.ElapsedMilliseconds} ms");
            }
            catch (LegacyException e)
            {
                failed++;
                Console.WriteLine($"{Path.GetFileName(file)}: {e.Problem} {e.Message} {e.InnerException}");
            }
        }
        return failed;
    }
}
