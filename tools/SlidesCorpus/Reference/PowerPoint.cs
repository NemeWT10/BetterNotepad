// Compiled by Windows PowerShell 5.1 (C# 5): not part of the project.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Management;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
namespace SlidesCorpus
{
    // One run of PowerPoint for a few files. Everything happens on a thread of its own: when it ends, so do all references to PowerPoint,
    // which would otherwise not close.
    public sealed partial class PowerPoint
    {
        delegate bool WindowProc(IntPtr hwnd, IntPtr state);
        [DllImport("user32.dll")] static extern bool EnumWindows(WindowProc proc, IntPtr state);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);

        public string Root, CopyDir, OldDir;
        public bool OpenOnly, NoImages, Refit, Sites, Looks, Behaviour, Setup, Film;
        public readonly List<string> Failed = new List<string>();
        // Somebody else uses the instance; it was left running.
        public bool LeftToUser;
        public string Problem;
        int _pid; DateTime _started; volatile bool _late;

        public static bool AnyRuns() { return Process.GetProcessesByName("POWERPNT").Length > 0; }

        static bool ShowsWindow(int pid)
        {
            var found = false;
            EnumWindows((h, s) => { uint p; GetWindowThreadProcessId(h, out p); if (p == pid && IsWindowVisible(h)) found = true; return !found; }, IntPtr.Zero);
            return found;
        }

        // Ends the process this run started, unless it shows a window: then somebody is using it.
        bool End()
        {
            try
            {
                var p = Process.GetProcessById(_pid);
                if (p.StartTime != _started) return true;
                if (ShowsWindow(_pid)) return false;
                p.Kill();
                p.WaitForExit(5000);
            }
            catch (Exception) { }
            return true;
        }

        // files and targets go in pairs.
        public void Run(string[] files, string[] targets, int seconds)
        {
            var thread = new Thread(() => { try { Work(files, targets); } catch (Exception e) { Problem = e.Message; } GC.Collect(); GC.WaitForPendingFinalizers(); });
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
            if (!thread.Join(seconds * 1000))
            {
                _late = true;
                Problem = "No answer for " + seconds + " s.";
                if (_pid != 0 && !End()) LeftToUser = true;
                thread.Join(5000);
            }
            if (_pid == 0 || LeftToUser) return;
            Process mine = null;
            try { mine = Process.GetProcessById(_pid); if (mine.StartTime != _started) mine = null; } catch (Exception) { }
            if (mine != null && !mine.WaitForExit(20000))
            {
                Console.WriteLine("  PowerPoint did not close by itself.");
                if (!End()) LeftToUser = true;
            }
        }

        bool Ours(string path) { return path.StartsWith(Root + "\\", StringComparison.OrdinalIgnoreCase); }

        // An open presentation that is not one of ours. Between files none is open.
        bool Foreign(dynamic app)
        {
            int n = app.Presentations.Count;
            for (var i = 1; i <= n; i++) if (!Ours((string)app.Presentations.Item(i).FullName)) return true;
            return false;
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        void Work(string[] files, string[] targets)
        {
            if (AnyRuns()) throw new InvalidOperationException("PowerPoint is running: nothing was started. Try again when it is closed.");
            var before = DateTime.Now.AddSeconds(-1);
            dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application", true));
            // Only instances started for automation are listed, so the command line of a PowerPoint somebody uses is never read.
            var mine = new List<int>();
            using (var search = new ManagementObjectSearcher("SELECT ProcessId FROM Win32_Process WHERE Name='POWERPNT.EXE' AND CommandLine LIKE '%-Embedding%'"))
                foreach (var o in search.Get()) mine.Add(Convert.ToInt32(o["ProcessId"]));
            var all = Process.GetProcessesByName("POWERPNT");
            if (mine.Count != 1 || all.Length != 1 || all[0].Id != mine[0] || all[0].StartTime < before || (int)app.Presentations.Count != 0)
            {
                Marshal.FinalReleaseComObject(app);
                throw new InvalidOperationException("The PowerPoint that answered is not a fresh one of ours; it was left alone.");
            }
            _started = all[0].StartTime;
            _pid = all[0].Id;
            try
            {
                app.DisplayAlerts = 1;
                app.AutomationSecurity = 3;
                for (var i = 0; i < files.Length && !_late; i++)
                {
                    if (Foreign(app)) break;
                    try { if (Looks) WriteLooks(app, files[i], targets[i]); else if (Behaviour) WriteBehaviour(app, files[i], targets[i]); else if (Setup) WriteSetup(app, files[i], targets[i]); else if (Film) WriteFilm(app, files[i], targets[i]); else One(app, files[i], targets[i]); }
                    catch (Exception e) { Failed.Add(files[i]); Console.WriteLine(Path.GetFileName(files[i]) + ": " + e.Message); }
                }
            }
            finally
            {
                if (!_late)
                {
                    if (Foreign(app)) { app.DisplayAlerts = 2; app.Visible = -1; LeftToUser = true; }
                    else app.Quit();
                }
            }
        }

        static string N(object value) { return Math.Round(Convert.ToDouble(value), 3).ToString(CultureInfo.InvariantCulture); }

        static void Quote(StringBuilder to, string text)
        {
            to.Append('"');
            foreach (var c in text) { if (c == '"' || c == '\\') to.Append('\\').Append(c); else if (c < 32) to.Append("\\u").Append(((int)c).ToString("x4")); else to.Append(c); }
            to.Append('"');
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        void One(dynamic app, string file, string target)
        {
            var clock = Stopwatch.StartNew();
            var name = Path.GetFileNameWithoutExtension(file);
            // Read-only, with its own name, without a window.
            dynamic deck = app.Presentations.Open(file, -1, 0, 0);
            try
            {
                int count = deck.Slides.Count;
                if (Refit) foreach (dynamic slide in deck.Slides) foreach (dynamic shape in slide.Shapes) FitAgain(shape);
                if (Sites) { Directory.CreateDirectory(target); WriteSites(deck, Path.Combine(target, "sites.json")); }
                if (CopyDir != null) deck.SaveCopyAs(Path.Combine(CopyDir, Path.GetFileName(target) + ".pptx"), 24);
                if (OldDir != null) SaveOld(deck, file);
                if (!OpenOnly && !Sites)
                {
                    Directory.CreateDirectory(target);
                    foreach (var old in Directory.GetFiles(target)) if (Path.GetFileName(old) != "sites.json") File.Delete(old);
                    double width = deck.PageSetup.SlideWidth, height = deck.PageSetup.SlideHeight;
                    var sb = new StringBuilder("{\"width\":" + N(width) + ",\"height\":" + N(height) + ",\"slides\":[");
                    for (var s = 1; s <= count; s++)
                    {
                        dynamic slide = deck.Slides.Item(s);
                        if (!NoImages) slide.Export(Path.Combine(target, "slide-" + s + ".png"), "PNG", 1920, (int)Math.Round(1920 * height / width));
                        var lines = new List<string>();
                        var boxes = new List<string>();
                        foreach (dynamic shape in slide.Shapes) Shape(shape, lines, boxes);
                        sb.Append(s > 1 ? "," : "").Append("\n{\"slide\":" + s + ",\"shapes\":[\n" + string.Join(",\n", boxes) + "],\n\"lines\":[\n" + string.Join(",\n", lines) + "]}");
                    }
                    File.WriteAllText(Path.Combine(target, "lines.json"), sb.Append("]}").ToString(), new UTF8Encoding(false));
                    deck.SaveCopyAs(Path.Combine(target, "slides.pdf"), 32);
                }
                Console.WriteLine(name + ": " + count + " slides, " + clock.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " s");
            }
            finally { deck.Saved = -1; deck.Close(); }
        }

        static void WriteSites(dynamic deck, string file)
        {
            var all = new List<string>();
            foreach (dynamic slide in deck.Slides)
            {
                int shapes = slide.Shapes.Count;
                for (var i = 1; i <= shapes; i++)
                {
                    dynamic shape = slide.Shapes.Item(i);
                    // Text boxes only label the others.
                    if ((int)shape.Type == 17) continue;
                    double left = shape.Left, top = shape.Top, width = shape.Width, height = shape.Height;
                    // For an arc PowerPoint names the box of the quarter that shows, not that of the whole ellipse in the file.
                    if ((int)shape.AutoShapeType == 25) { left -= width; width *= 2; height *= 2; }
                    int count = shape.ConnectionSiteCount;
                    if (count == 0) all.Add("{\"shape\":\"" + shape.Name + "\",\"count\":0}");
                    for (var n = 1; n <= count; n++)
                    {
                        dynamic line = slide.Shapes.AddConnector(1, 0, 0, 7, 11);
                        line.ConnectorFormat.BeginConnect(shape, n);
                        // The begin is the top left corner of the line unless it is flipped.
                        double x = (double)line.Left + ((int)line.HorizontalFlip != 0 ? (double)line.Width : 0), y = (double)line.Top + ((int)line.VerticalFlip != 0 ? (double)line.Height : 0);
                        all.Add("{\"shape\":\"" + shape.Name + "\",\"count\":" + count + ",\"idx\":" + (n - 1) + ",\"x\":" + Part(x - left, width) + ",\"y\":" + Part(y - top, height) + "}");
                    }
                }
            }
            File.WriteAllText(file, "[\n" + string.Join(",\n", all) + "\n]", new UTF8Encoding(false));
        }

        static string Part(double at, double size) { return Math.Round(at / size, 5).ToString(CultureInfo.InvariantCulture); }

        // Only shapes that grow with their text (1); one whose text shrinks (2) would lose its scale without getting a new one.
        static void FitAgain(dynamic shape)
        {
            if ((int)shape.Type == 6) { foreach (dynamic member in shape.GroupItems) FitAgain(member); return; }
            if ((int)shape.HasTextFrame == 0 || (int)shape.TextFrame2.HasText == 0) return;
            if ((int)shape.TextFrame2.AutoSize != 1) return;
            shape.TextFrame2.AutoSize = 0;
            shape.TextFrame2.AutoSize = 1;
        }

        static void Shape(dynamic shape, List<string> lines, List<string> boxes)
        {
            int id = shape.Id, type = shape.Type;
            boxes.Add("{\"shape\":" + id + ",\"type\":" + type + ",\"left\":" + N(shape.Left) + ",\"top\":" + N(shape.Top) + ",\"width\":" + N(shape.Width) + ",\"height\":" + N(shape.Height) + ",\"rotation\":" + N(shape.Rotation) + "}");
            // 6 = a group: its members, however deep, are in one list.
            if (type == 6) { foreach (dynamic member in shape.GroupItems) Shape(member, lines, boxes); return; }
            if ((int)shape.HasTable != 0)
            {
                dynamic table = shape.Table;
                int rows = table.Rows.Count, columns = table.Columns.Count;
                for (var r = 1; r <= rows; r++)
                    for (var c = 1; c <= columns; c++) Lines(table.Cell(r, c).Shape.TextFrame2, id, ",\"row\":" + r + ",\"column\":" + c, lines);
                return;
            }
            if ((int)shape.HasTextFrame != 0) Lines(shape.TextFrame2, id, "", lines);
        }

        // The lines of one text: where they are on the slide (before the shape is turned) and the size of each run as shown.
        static void Lines(dynamic frame, int id, string extra, List<string> to)
        {
            if ((int)frame.HasText == 0) return;
            dynamic range = frame.TextRange;
            int count = range.Lines.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic line = range.Lines[i, 1];
                var sb = new StringBuilder("{\"shape\":" + id + extra + ",\"line\":" + i + ",\"text\":");
                Quote(sb, (string)line.Text);
                sb.Append(",\"left\":" + N(line.BoundLeft) + ",\"top\":" + N(line.BoundTop) + ",\"width\":" + N(line.BoundWidth) + ",\"height\":" + N(line.BoundHeight));
                double size = line.Font.Size;
                if (size > 0) sb.Append(",\"size\":" + N(size));
                else
                {
                    var sizes = new List<string>();
                    foreach (dynamic run in line.Runs) sizes.Add(N(run.Font.Size));
                    sb.Append(",\"sizes\":[" + string.Join(",", sizes) + "]");
                }
                to.Add(sb.Append('}').ToString());
            }
        }
    }
}
