using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Timing;

/// <summary>Changes of p:timing that work on any tree, also on one the effect list cannot show.</summary>
internal static class TimingEdit
{
    /// <summary>Takes out everything that moves shapes which are gone, and what is empty then.</summary>
    public static void RemoveTargets(XmlEdit edit, XElem root, IReadOnlySet<int> gone)
    {
        if (root.Child("p:timing") is not { } timing) return;
        if (!timing.Descendants().Any(d => d.Name is "p:spTgt" or "p:bldP" or "p:bldGraphic" or "p:bldDgm" or "p:bldOleChart" && d.Int("spid") is { } id && gone.Contains(id))) return;
        var builds = timing.Child("p:bldLst");
        var tree = timing.Path("p:tnLst", "p:par");
        if (tree is null || !Keeps(tree, true))
        {
            edit.Remove(timing);
            return;
        }
        if (builds is null) return;
        var left = builds.Children.Where(b => b.Int("spid") is not { } id || !gone.Contains(id)).ToList();
        if (left.Count == 0) edit.Remove(builds);
        else
            foreach (var b in builds.Children)
                if (!left.Contains(b)) edit.Remove(b);

        // false = nothing of the node is left; its parent takes it out
        bool Keeps(XElem node, bool top)
        {
            if (node.Name is not ("p:par" or "p:seq" or "p:excl")) return !Targets(node);
            var tn = node.Child("p:cTn");
            // a sequence started by a click on a shape that is gone can never start
            if (node.Name == "p:seq" && tn?["nodeType"] == "interactiveSeq" && tn.Child("p:stCondLst") is { } start && Targets(start)) return false;
            if (tn?.Child("p:childTnLst") is not { } children) return top || tn is not null && !Targets(tn);
            var lost = children.Children.Where(c => !Keeps(c, false)).ToList();
            if (lost.Count == children.Children.Count) return false;
            foreach (var c in lost) edit.Remove(c);
            return true;
        }

        bool Targets(XElem e) => e.Descendants().Any(d => d.Name == "p:spTgt" && d.Int("spid") is { } id && gone.Contains(id));
    }
}
