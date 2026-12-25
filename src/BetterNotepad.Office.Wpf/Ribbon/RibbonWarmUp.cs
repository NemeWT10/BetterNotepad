using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;

namespace BetterNotepad.Office.Wpf.Ribbon;

/// <summary>
/// Gets what the first ribbon needs ready on a thread of its own, for programs that are not compiled ahead of time: there compiling is most of
/// what a first ribbon costs. The published app is compiled and does without: a second thread that draws made its first page later, not sooner.
/// </summary>
public static class RibbonWarmUp
{
    private static readonly Type[] Used =
    [
        typeof(RibbonView), typeof(TabStrip), typeof(TabHeader), typeof(GlyphButton), typeof(BodyView), typeof(GroupView), typeof(LauncherButton), typeof(GroupLayout), typeof(ButtonView), typeof(FieldView), typeof(GalleryView), typeof(CheckView), typeof(GroupButton), typeof(PressElement),
        typeof(ChoiceCell), typeof(CellGrid), typeof(Skin), typeof(Txt), typeof(OfficeMotion), typeof(KeyTipLayer), typeof(MenuHost), typeof(PopupStack), typeof(RibbonLabels), typeof(RibbonState), typeof(RibbonItem), typeof(RibbonChoice), typeof(RibbonMemory), typeof(RibbonColor), typeof(Placement), typeof(TextScale),
    ];

    private static Task? _done;

    /// <summary>Call it when a file of this kind starts loading; more calls do nothing. Safe to leave out.</summary>
    /// <param name="labels">The labels the ribbon will have, so their widths are known already.</param>
    /// <param name="dpi">Scale of the window (1.5 = 150 %).</param>
    public static Task Start(RibbonDefinition definition, RibbonLabels? labels = null, double dpi = 1)
    {
        if (_done is not null) return _done;
        var done = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        _done = done.Task;
        var thread = new Thread(() =>
        {
            try
            {
                Rehearse(definition, labels ?? new RibbonLabels(), new TextScale(dpi, TextFormattingMode.Display));
                foreach (var type in Used.Concat(Used.SelectMany(static t => t.GetNestedTypes(BindingFlags.NonPublic)))) Compile(type);
            }
            catch (Exception ex) when (ex is NotSupportedException or InvalidOperationException or ArgumentException or PlatformNotSupportedException)
            {
                // the ribbon does all of this itself when it has to
            }
            finally
            {
                Dispatcher.CurrentDispatcher.InvokeShutdown(); // measuring text gave this thread one
                done.SetResult();
            }
        }) { IsBackground = true, Name = "Ribbon warm-up" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return _done;
    }

    /// <summary>Lays out the first tab and paints its labels and icons into nothing.</summary>
    private static void Rehearse(RibbonDefinition definition, RibbonLabels labels, TextScale scale)
    {
        var tab = definition.Tabs[0];
        foreach (var t in definition.Tabs) Txt.Width(labels[t.Id], Txt.Tab, scale, semi: true);
        var steps = tab.Groups.Select(g => GroupLayout.Steps(g, labels, scale)).ToArray();
        AdaptivePlan.Fit(1000, [.. steps.Select(static s => s.Select(static l => l.Width).ToArray())], [.. tab.Groups.Select(static g => g.Rank)]);
        var skin = Skin.Plain();
        using var dc = new DrawingVisual().RenderOpen();
        foreach (var p in steps.SelectMany(static s => s[0].Items))
        {
            if (p.Item.Kind is not (RibbonKind.Combo or RibbonKind.Gallery or RibbonKind.Check)) IconArt.Draw(dc, p.Item.Icon, default, ButtonView.IconSize(p.Mode), skin, scale.Dpi);
            Txt.Line(dc, Txt.Make(labels[p.Item.Id], Txt.Label, skin.Text, scale, maxWidth: 100), 0, 10, scale);
        }
        new TextLook("Calibri", 13, Color: BetterNotepad.Office.Drawing.Rgba.Black).Draw(dc, "Aa", new Rect(0, 0, 90, 50), skin, scale);
    }

    private static void Compile(Type type)
    {
        if (type.ContainsGenericParameters) return;
        foreach (var m in type.GetMembers(BindingFlags.DeclaredOnly | BindingFlags.Instance | BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic).OfType<MethodBase>())
            if (!m.IsAbstract && !m.ContainsGenericParameters) RuntimeHelpers.PrepareMethod(m.MethodHandle);
    }
}
