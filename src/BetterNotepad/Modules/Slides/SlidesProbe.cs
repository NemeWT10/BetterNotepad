using System.Runtime.CompilerServices;
using System.Windows;
using BetterNotepad.Modules.Office;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Modules.Slides;

/// <summary>
/// For the self test, the snapshots and the memory probe: reads an open presentation as plain lines and adds one. Every method stays out of
/// line, so that asking about a Word tab does not load the assemblies of presentations.
/// </summary>
internal static class SlidesProbe
{
    /// <summary>The paragraphs of all slides, table cells one by one; empty ones are left out.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static IReadOnlyList<string> Lines(IOfficeSession session) =>
        [.. ((SlidesSession)session).Editor.Presentation.Slides.SelectMany(PresentationEditor.TextsOf).SelectMany(static t => t.Body.Paragraphs).Select(static p => p.Text.Replace(TextParagraph.Object, '\u25A1').Replace(TextParagraph.LineBreak, ' ')).Where(static l => l.Length > 0)];

    /// <summary>One step of undo: a paragraph at the end of the last text of the last slide.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void Append(IOfficeSession session, string line)
    {
        var e = ((SlidesSession)session).Editor;
        var slide = e.Presentation.Slides[^1];
        e.Seal();
        e.Group(SlideEditKind.Typing, () =>
        {
            if (PresentationEditor.TextsOf(slide).LastOrDefault() is { Body: { } body } last)
            {
                e.Select(new TextPosition(last.Ref, body.Paragraphs.Length - 1, body.Paragraphs[^1].Length));
                if (!body.IsEmpty) e.InsertParagraph();
            }
            else
            {
                e.SelectPage(slide.Part);
                e.AddTextBox(new ShapeBox(600_000, 600_000, 6_000_000, 400_000));
            }
            e.TypeText(line);
        });
        e.Seal();
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void Go(IOfficeContent content, int slide) => ((SlidesContent)content).View.GoToSlide(slide);

    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void NextInShow(IOfficeContent content) => ((SlidesContent)content).Show?.Press(System.Windows.Input.Key.Right);

    /// <summary>With two the presenter view comes too, and nobody is asked which screen the audience sees.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void PretendScreens(bool two)
    {
        ShowHost.TestScreens = two ? ShowHost.TwoScreens : ShowHost.OneScreen;
        BetterNotepad.Core.Settings.SettingsService.I.Get<SlidesSettings>().AudienceScreen = two ? "test-2" : "";
    }

    /// <summary>The small pictures of the slides in sight are drawn.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static Task Thumbnails(IOfficeContent content) => ((SlidesContent)content).View.WhenThumbnailsReady();

    [MethodImpl(MethodImplOptions.NoInlining)]
    public static bool HasDrawn(IOfficeContent content) => ((SlidesContent)content).View.Scene is not null;

    [MethodImpl(MethodImplOptions.NoInlining)]
    public static FrameworkElement Surface(IOfficeContent content) => ((SlidesContent)content).View.Surface;

    [MethodImpl(MethodImplOptions.NoInlining)]
    public static IReadOnlyList<string> Dead(IOfficeContent content) => ((SlidesContent)content).Dead;

    /// <summary>The last object of the slide in front: one with an animation if there is any.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void SelectAnObject(IOfficeContent content)
    {
        var editor = ((SlidesContent)content).View.Editor;
        if (editor.Page is not { Shapes.Length: > 0 } page) return;
        var moving = (page as BetterNotepad.Slides.Model.Slide)?.Timing.Effects.Select(static e => e.Target.Shape).Where(id => page.Find(id) is not null).ToList();
        editor.SelectShapes(moving is { Count: > 0 } ? moving[0] : page.Shapes[^1].Id);
    }

    /// <summary>
    /// One thing a picture needs: "select=title", "select=chart|table|picture|media|diagram|group|connector|shape|equation", "caret" (into the first text of the slide, a word selected),
    /// "text" (into the body), "run=command", "run=command:value", "switch=command" (a pane; closed again after the picture), "menu=button of the ribbon", "tab=slides.tab.picture" (one that comes with a selection), "clipboard=text".
    /// </summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void Step(IOfficeContent content, string step)
    {
        var slides = (SlidesContent)content;
        var (view, editor) = (slides.View, slides.View.Editor);
        var (what, value) = step.IndexOf('=') is > 0 and var at ? (step[..at], step[(at + 1)..]) : (step, "");
        switch (what)
        {
            case "object": SelectAnObject(content); break;
            case "select":
                var found = editor.Page!.Shapes.FirstOrDefault(s => value switch
                {
                    "title" => s.Placeholder is { IsTitle: true }, "chart" => s is ChartShape, "table" => s is TableShape, "picture" => s is PictureShape { Media: null }, "media" => s is PictureShape { Media: not null },
                    "group" => s is GroupShape, "connector" => s is ConnectorShape, "body" => s is AutoShape { Placeholder: { IsTitle: false, IsFooter: false }, Text.IsEmpty: false },
                    "equation" => s is AutoShape { Text.HasEquation: true }, "shape" => s is AutoShape { Placeholder: null }, _ => throw new ArgumentException(step),
                }) ?? throw new InvalidOperationException("nothing on the slide for " + step);
                editor.SelectShapes(found.Id);
                break;
            case "caret" or "text":
                var text = editor.Page!.Shapes.OfType<AutoShape>().First(s => s.Text is { IsEmpty: false } && (what == "caret" || s.Placeholder is not { IsTitle: true }));
                var from = new TextPosition(new TextRef(editor.Selection.Page, text.Id), 0, 0);
                editor.Select(new TextRange(from, from.At(Math.Max(1, text.Text!.Paragraphs[0].Text.IndexOf(' ')))));
                break;
            case "run" or "switch":
                var (id, argument) = value.IndexOf(':') is > 0 and var colon ? (value[..colon], value[(colon + 1)..]) : (value, null);
                if (!((BetterNotepad.Office.Wpf.Ribbon.IRibbonCommands)view.Commands).State(id).Enabled) throw new InvalidOperationException(id + " is off");
                OfficeProbe.Execute(content, id, argument is "true" ? true : argument);
                break;
            case "menu":
                var ribbon = slides.Ribbon!;
                var definition = BetterNotepad.Office.Wpf.Ribbon.SlidesRibbon.Definition;
                var popup = definition.Tabs.SelectMany(definition.Items).FirstOrDefault(i => i.Id == value && i.Popup is not null)?.Popup ?? throw new ArgumentException("no menu: " + value);
                ribbon.Host.Open(popup, ribbon.AnchorOf(value));
                break;
            case "tab": slides.Ribbon!.SelectedTab = value; break;
            case "clipboard": OfficeDocumentView.TestClipboard = new DataObject(DataFormats.UnicodeText, value.Replace("\\n", "\n")); break;
            default: throw new ArgumentException(step);
        }
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ClosePopups(IOfficeContent content) => ((SlidesContent)content).View.Menu.Popups.CloseAll();

    /// <summary>What must be gone after its tab was closed.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static IEnumerable<(string, WeakReference)> Parts(IOfficeContent content, IOfficeSession session) =>
        [("SlidesView", new(((SlidesContent)content).View)), ("Presentation", new(((SlidesSession)session).Editor.Presentation))];
}
