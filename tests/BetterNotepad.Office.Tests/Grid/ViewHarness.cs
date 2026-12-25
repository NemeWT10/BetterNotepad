using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>A workbook view with everything around it faked: clipboard, questions, messages.</summary>
internal sealed class ViewHarness : IDisposable
{
    /// <summary>Every test runs on a thread of its own, and what one copies is nothing to the others.</summary>
    [ThreadStatic]
    private static BetterNotepad.Sheet.Wpf.Exchange.SheetClips? _clips;

    public ViewHarness(Workbook book, bool polish = true, bool dark = false, ISheetSpelling? spelling = null)
    {
        View = new WorkbookView(new WorkbookViewOptions
        {
            Labels = SheetLabels.In(polish), Animated = static () => false, SetClipboard = d => Clipboard = d, GetClipboard = () => Clipboard,
            Ask = (text, _) =>
            {
                Questions.Add(text);
                return Task.FromResult(Answer);
            },
            Sign = () =>
            {
                Signings++;
                return Signing ?? Task.FromResult(true);
            },
            Author = () => Author, Spelling = spelling, Clips = _clips ??= new(),
        });
        View.Resources.MergedDictionaries.Add(Theme(dark));
        View.Message += (text, _) => Messages.Add(text);
        View.DialogRequested += Dialogs.Add;
        View.LinkRequested += Links.Add;
        Book = book;
        book.LoadAllAsync().GetAwaiter().GetResult();
        View.Book = book;
        GridHarness.Arrange(View, 1000, 640);
    }

    public ViewHarness(SheetCulture? culture = null, ISheetSpelling? spelling = null) : this(Workbook.New(culture ?? SheetCulture.Polish), spelling: spelling) { }

    public WorkbookView View { get; }
    public Workbook Book { get; }
    public Worksheet Sheet => View.Sheet!;
    public IDataObject? Clipboard { get; set; }
    public List<string> Messages { get; } = [];
    public List<string> Questions { get; } = [];
    public List<string> Dialogs { get; } = [];
    public List<string> Links { get; } = [];
    public bool Answer { get; set; } = true;
    /// <summary>How often the app was asked for a signature, its answer (null = yes at once), and the signature.</summary>
    public int Signings { get; private set; }
    public Task<bool>? Signing { get; set; }
    public string Author { get; set; } = "";

    public static CellRef C(string s) => CellRef.Parse(s)!.Value;
    public static CellRange R(string s) => CellRange.Parse(s)!.Value;

    public string Text(string cell) => Sheet.Text(C(cell).Row, C(cell).Column).Text;
    public string? Formula(string cell) => Sheet.Formula(C(cell).Row, C(cell).Column);
    public string Active => View.Selection!.Active.ToString();
    public string Selected => string.Join(",", View.Selection!.Ranges);

    public ViewHarness Select(string range)
    {
        View.Selection!.Select(R(range));
        return this;
    }

    /// <summary>Types a text into a cell and presses Enter.</summary>
    public ViewHarness Type(string cell, string text)
    {
        Select(cell);
        Assert.True(View.BeginEdit(text));
        Assert.True(View.CommitEdit());
        return this;
    }

    public ViewHarness Fill(string from, params object?[][] rows)
    {
        var at = C(from);
        for (var r = 0; r < rows.Length; r++)
            for (var c = 0; c < rows[r].Length; c++)
                if (rows[r][c] is { } v) Book.Editor.SetValue(Sheet, at.Row + r, at.Column + c, v switch { double d => CellValue.Of(d), int i => CellValue.Of((double)i), bool b => CellValue.Of(b),
                    _ => CellValue.Of((string)v) });
        return this;
    }

    public ViewHarness Key(Key key, bool shift = false, bool ctrl = false, bool alt = false)
    {
        View.HandleKey(key, shift, ctrl, alt);
        return this;
    }

    public BetterNotepad.Sheet.Wpf.Editing.FormulaBox Editor => View.EditorBox;

    /// <summary>Letters coming from the keyboard into the cell editor, one after the other.</summary>
    public ViewHarness Letters(string text)
    {
        foreach (var c in text)
        {
            Editor.RaiseEvent(new TextCompositionEventArgs(Keyboard.PrimaryDevice, new TextComposition(InputManager.Current, Editor,
                c.ToString())) { RoutedEvent = TextCompositionManager.TextInputEvent });
            GridHarness.Pump(System.Windows.Threading.DispatcherPriority.Background);
        }
        return this;
    }

    /// <summary>
    /// Opens a form the way ribbon and keys do, types values into it and accepts it. The values of fields with a control of their own are
    /// read from the control unless they are given here. Gives what the form complains about, null = accepted.
    /// </summary>
    public string? Form(string name, params (string Key, object Value)[] values)
    {
        View.RequestDialog(name);
        var form = View.LastForm ?? throw new InvalidOperationException("No form was opened.");
        var all = form.AllFields.Where(static f => f.Key.Length > 0).ToDictionary(static f => f.Key, static f => f switch
        {
            BetterNotepad.Office.Wpf.Controls.FormText t => (object)t.Value, BetterNotepad.Office.Wpf.Controls.FormNumber n => n.Value, BetterNotepad.Office.Wpf.Controls.FormCheck c => c.Value,
                BetterNotepad.Office.Wpf.Controls.FormChoice c => c.Value,
            BetterNotepad.Office.Wpf.Controls.FormCustom c => c.Read(), _ => "",
        });
        foreach (var (key, value) in values)
        {
            Assert.True(all.ContainsKey(key), $"{name}: no field {key}");
            if (value is string or double or int or bool) Assert.Equal(all[key].GetType(), value.GetType());
            all[key] = value;
        }
        if (form.Check?.Invoke(all) is { } problem) return problem;
        form.Done(all);
        return null;
    }

    /// <summary>To look at: a form as it opens over a sheet prepared by <paramref name="make"/>, in both languages. A thread sees one theme only.</summary>
    public static void FormPictures(string theme, string name, string file, Action<ViewHarness> make) => GridHarness.OnUi(() =>
    {
        foreach (var polish in new[] { true, false })
        {
            using var h = new ViewHarness(Workbook.New(polish ? SheetCulture.Polish : SheetCulture.English), polish);
            var look = SlidesViews.SlidesHarness.WithScrollBars(WordViews.TestTheme.Of(BetterNotepad.UI.Themes.Palettes.ById(theme)));
            h.View.Resources.MergedDictionaries.Clear();
            h.View.Resources.MergedDictionaries.Add(look);
            make(h);
            h.View.RequestDialog(name);
            var panel = new System.Windows.Controls.Border { Child = h.View.PanelOf(h.View.LastForm!), Padding = new Thickness(16) };
            panel.SetResourceReference(System.Windows.Controls.Border.BackgroundProperty, "Brush.Panel");
            var ground = new System.Windows.Controls.Border { Resources = look, Child = panel };
            ground.SetResourceReference(System.Windows.Controls.Border.BackgroundProperty, "Brush.Bg");
            BetterNotepad.Office.Wpf.Controls.Skin.Follow(ground);
            ground.Measure(new Size(1000, 1000));
            GridHarness.Save(GridHarness.Draw(ground, Math.Ceiling(ground.DesiredSize.Width), Math.Ceiling(ground.DesiredSize.Height), 144), $"{file}-{theme}-{(polish ? "pl" : "en")}");
        }
    });

    /// <summary>OK in the form opened last, with what its controls hold.</summary>
    public void Accept()
    {
        var panel = View.PanelOf(View.LastForm!);
        panel.Accept();
    }

    /// <summary>The control of a field in the form opened last.</summary>
    public T Control<T>(string key) where T : FrameworkElement => (T)View.LastForm!.AllFields.OfType<BetterNotepad.Office.Wpf.Controls.FormCustom>().Single(f => f.Key == key).Element;

    public void Dispose()
    {
        View.Dispose();
        Book.Dispose();
    }

    /// <summary>The app's brushes (Daylight / Aurora) as far as the view uses them.</summary>
    public static ResourceDictionary Theme(bool dark)
    {
        var d = new ResourceDictionary();
        void B(string name, string light, string night)
        {
            var b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(dark ? night : light));
            b.Freeze();
            d["Brush." + name] = b;
        }
        B("Bg", "#F5F6FA", "#0F1117");
        B("BgAlt", "#ECEEF5", "#0B0D12");
        B("Surface", "#FFFFFF", "#161922");
        B("SurfaceHover", "#F1F3F9", "#1E2230");
        B("SurfacePressed", "#E6E9F2", "#262B3B");
        B("Border", "#E2E5EE", "#252A37");
        B("BorderStrong", "#CBD0DD", "#353B4D");
        B("Text", "#161A26", "#EEF0F7");
        B("TextDim", "#586074", "#A2A8B8");
        B("TextFaint", "#7E8699", "#6A7185");
        B("Accent", "#4F46E5", "#7C5CFF");
        B("AccentText", "#4F46E5", "#B39DFF");
        B("AccentSoft", "#1F4F46E5", "#2E7C5CFF");
        B("OnAccent", "#FFFFFF", "#FFFFFF");
        B("PanelHover", "#121E2340", "#1CFFFFFF");
        B("Danger", "#E11D48", "#F43F5E");
        B("Editor.Bg", "#FFFFFF", "#12141C");
        B("Editor.Text", "#1B2030", "#E4E7F0");
        return d;
    }
}
