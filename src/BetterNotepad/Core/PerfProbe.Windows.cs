using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows.Media;
using System.Windows.Xps.Packaging;
using BetterNotepad.Office.Wpf.Printing;
using DataFormats = System.Windows.DataFormats;
using DataObject = System.Windows.DataObject;

namespace BetterNotepad.Core;

/// <summary>
/// What goes through other parts of Windows and the runtime, tried in the very exe that is published (scenario <c>officekinds</c>): some of the
/// runtime is left out of it. Without anybody's printer, clipboard or Word.
/// </summary>
internal static partial class PerfProbe
{
    // (out of line: a tab without Office does not load its assemblies)
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static void ThroughWindows()
    {
        Try("pages for a printer", static () =>
        {
            // the way they are spooled, into a file
            var path = Path.Combine(AppEnv.LocalDir, "pages.xps");
            var pages = Enumerable.Range(0, 3).Select(static i => new PrintPage(595, 842, dc => dc.DrawRectangle(Brushes.Navy, null, new System.Windows.Rect(20, 20 + i * 30, 100, 20)))).ToList();
            using (var xps = new XpsDocument(path, FileAccess.ReadWrite)) PagePrinter.Write(XpsDocument.CreateXpsDocumentWriter(xps), pages, new PrintSettings());
            using var again = new XpsDocument(path, FileAccess.Read);
            return $"{again.GetFixedDocumentSequence().DocumentPaginator.PageCount} pages, {new FileInfo(path).Length} bytes";
        });
        Try("calls by name", static () =>
        {
            // Word is driven like this when it turns a PDF into a document; here it is a dictionary of Windows
            var type = Type.GetTypeFromProgID("Scripting.Dictionary", throwOnError: true)!;
            var words = Activator.CreateInstance(type)!;
            try
            {
                type.InvokeMember("CompareMode", BindingFlags.SetProperty, null, words, [1]);
                type.InvokeMember("Add", BindingFlags.InvokeMethod, null, words, ["value", "KEY"], null, null, ["Item", "Key"]);
                return $"{type.InvokeMember("Count", BindingFlags.GetProperty, null, words, null)} entry, {type.InvokeMember("Item", BindingFlags.GetProperty, null, words, ["key"])}";
            }
            finally
            {
                Marshal.FinalReleaseComObject(words);
            }
        });
        Try("data of another program", static () =>
        {
            var ours = new DataObject();
            ours.SetData(DataFormats.FileDrop, new[] { @"C:\a.png", @"C:\b.png" });
            ours.SetData(DataFormats.UnicodeText, "zażółć");
            ours.SetData("BetterNotepad.Probe", "own format");
            var theirs = new DataObject(new ByInterface(ours));
            return $"{((string[])theirs.GetData(DataFormats.FileDrop)!).Length} files, {theirs.GetData(DataFormats.UnicodeText)}, {theirs.GetData("BetterNotepad.Probe")}";
        });

        Try("classes of all libraries in use", static () =>
        {
            // somebody may ask a library of the runtime for all of its classes: the stand-ins have to be complete enough
            // for that. PresentationUI has windows of Windows Forms for the old XPS viewer: a dead end
            var all = AppDomain.CurrentDomain.GetAssemblies().Where(static a => !a.IsDynamic && a.GetName().Name is not "PresentationUI" && !a.GetName().Name!.StartsWith("Microsoft.Web", StringComparison.Ordinal)).ToList();
            var bad = new List<string>();
            var classes = all.Sum(a => TypesOf(a, bad).Count());
            return bad.Count == 0 ? $"{classes} in {all.Count}" : throw new InvalidOperationException(string.Join("; ", bad));
        });

        static void Try(string what, Func<string> run)
        {
            try
            {
                Line($"through Windows: {what}: {run()}");
            }
            catch (Exception ex)
            {
                Line($"PERF FAIL: through Windows: {what}: {ex}");
            }
        }
    }

    /// <summary>A data object seen only through the interface of the system, as bytes: the way it comes from the clipboard or a drag.</summary>
    private sealed class ByInterface(IDataObject inner) : IDataObject
    {
        public void GetData(ref FORMATETC format, out STGMEDIUM medium) => inner.GetData(ref format, out medium);
        public void GetDataHere(ref FORMATETC format, ref STGMEDIUM medium) => inner.GetDataHere(ref format, ref medium);
        public int QueryGetData(ref FORMATETC format) => inner.QueryGetData(ref format);
        public int GetCanonicalFormatEtc(ref FORMATETC formatIn, out FORMATETC formatOut) => inner.GetCanonicalFormatEtc(ref formatIn, out formatOut);
        public void SetData(ref FORMATETC formatIn, ref STGMEDIUM medium, bool release) => throw new NotSupportedException();
        public IEnumFORMATETC EnumFormatEtc(DATADIR direction) => inner.EnumFormatEtc(direction);
        public int DAdvise(ref FORMATETC format, ADVF advf, IAdviseSink sink, out int connection) => throw new NotSupportedException();
        public void DUnadvise(int connection) => throw new NotSupportedException();
        public int EnumDAdvise(out IEnumSTATDATA enumAdvise) => throw new NotSupportedException();
    }
}
