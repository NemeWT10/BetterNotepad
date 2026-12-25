using System.Collections.Concurrent;
using System.Reflection;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

// What there is to do when an operation is not there yet or goes wrong.
public sealed partial class PresentationEditor
{
    private static readonly ConcurrentDictionary<string, bool> Written = new(StringComparer.Ordinal);

    /// <summary>
    /// Whether an operation ("SetLink") does something already. One that is only declared consists of nothing but the throw; whoever asks
    /// here needs no change when it is written.
    /// </summary>
    public static bool Has(string operation) => Written.GetOrAdd(operation, static name =>
    {
        const byte @throw = 0x7A;
        var found = typeof(PresentationEditor).GetMember(name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly);
        var bodies = found.Select(static m => (m as MethodInfo ?? (m as PropertyInfo)?.GetMethod)?.GetMethodBody()?.GetILAsByteArray()).OfType<byte[]>().ToList();
        // (an overload that hands on to the unwritten one does not count for itself)
        return bodies.Count > 0 && !bodies.Exists(static il => il.Length <= 8 && il[^1] == @throw);
    });

    /// <summary>
    /// Takes back what was done since a version of the presentation, as if it had never been: an error in the middle of several operations
    /// leaves no half of them behind. Nothing happens when no step began with that version.
    /// </summary>
    internal void GoBackTo(Presentation version)
    {
        if (_group > 0 || ReferenceEquals(Presentation, version)) return;
        var first = _undo.FindLastIndex(s => ReferenceEquals(s.Before, version));
        if (first < 0) return;
        for (var n = _undo.Count - first; n > 0; n--)
        {
            Undo();
            _redo.RemoveAt(_redo.Count - 1);
        }
    }
}
