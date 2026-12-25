namespace SlidesCorpus
{
    // Tries what PowerPoint makes of a presentation that gets another slide size, of placeholders put on a layout, and of footers when slides
    // are added. Every try starts from the file as it is and is saved beside the others: <name>-<what was done>.pptx. The file itself is only read.
    public sealed partial class PowerPoint
    {
        [MethodImpl(MethodImplOptions.NoInlining)]
        void WriteSetup(object app, string file, string target)
        {
            Directory.CreateDirectory(target);
            // ppSlideSizeOnScreen, LetterPaper, A4Paper, OnScreen16x9, OnScreen16x10; 0 with an orientation: only turned.
            Try(app, file, target, "size-4x3", deck => deck.PageSetup.SlideSize = 1);
            Try(app, file, target, "size-a4", deck => deck.PageSetup.SlideSize = 3);
            Try(app, file, target, "size-16x9", deck => deck.PageSetup.SlideSize = 15);
            Try(app, file, target, "size-16x10", deck => deck.PageSetup.SlideSize = 16);
            Try(app, file, target, "size-turned", deck => deck.PageSetup.SlideOrientation = 1);
            // One side at a time, to see whether the other one matters.
            Try(app, file, target, "size-narrower", deck => deck.PageSetup.SlideWidth = (float)deck.PageSetup.SlideWidth * 0.75f);
            Try(app, file, target, "size-wider", deck => deck.PageSetup.SlideWidth = (float)deck.PageSetup.SlideWidth * 1.25f);
            Try(app, file, target, "size-lower", deck => deck.PageSetup.SlideHeight = (float)deck.PageSetup.SlideHeight * 0.75f);

            Try(app, file, target, "layouts", Placeholders);
            Try(app, file, target, "footers", Footers);
            // What becomes of slides with colors of their own when the deck gets another theme (here: its own once more) or another color.
            Try(app, file, target, "theme-applied", deck => deck.ApplyTheme(file));
            Try(app, file, target, "color-changed", deck => deck.SlideMaster.Theme.ThemeColorScheme.Colors(5).RGB = 0x3366CC);
            // The range of a show when the first slide has the number 5: how the file's own is read, then ranges that are only possible as a
            // count from the first slide (2 to 3) or only as the numbers on the slides (6 to 7, in a deck of five). No show is started.
            Try(app, file, target, "range-as-is", deck => TellRange(deck));
            Try(app, file, target, "range-count", deck => { deck.PageSetup.FirstSlideNumber = 5; SetRange(deck, 2, 3); });
            Try(app, file, target, "range-numbers", deck => { deck.PageSetup.FirstSlideNumber = 5; SetRange(deck, 6, 7); });
            Try(app, file, target, "range-before-number", deck => { deck.PageSetup.FirstSlideNumber = 1; SetRange(deck, 2, 3); deck.PageSetup.FirstSlideNumber = 5; TellRange(deck); });
            Console.WriteLine(Path.GetFileNameWithoutExtension(file) + ": done");
        }

        // One try on a fresh copy in memory. What fails is told and leaves nothing behind.
        void Try(object app, string file, string target, string what, Action<dynamic> change)
        {
            if (_late || Foreign(app)) return;
            dynamic deck = ((dynamic)app).Presentations.Open(file, -1, 0, 0);
            try
            {
                change(deck);
                deck.SaveCopyAs(Path.Combine(target, Path.GetFileNameWithoutExtension(file) + "-" + what + ".pptx"), 24);
            }
            catch (Exception e) { Console.WriteLine("  " + what + ": " + e.Message.Trim()); }
            finally { deck.Saved = -1; deck.Close(); }
        }

        // The steps of a try that may fail each for itself.
        static void Step(string what, Action step)
        {
            try { step(); }
            catch (Exception e) { Console.WriteLine("  " + what + ": " + e.Message.Trim()); }
        }

        // ppShowSlideRange = 2. The end first: the start may not lie behind it.
        static void SetRange(dynamic deck, int from, int to)
        {
            dynamic show = deck.SlideShowSettings;
            Step("range " + from + " to " + to, () => show.RangeType = 2);
            Step("ending slide " + to, () => show.EndingSlide = to);
            Step("starting slide " + from, () => show.StartingSlide = from);
            TellRange(deck);
        }

        static void TellRange(dynamic deck)
        {
            dynamic show = deck.SlideShowSettings;
            Console.WriteLine("  " + (int)deck.Slides.Count + " slides from number " + (int)deck.PageSetup.FirstSlideNumber + ": range type " + (int)show.RangeType + ", " + (int)show.StartingSlide + " to " + (int)show.EndingSlide);
        }

        // Layouts named after what was done to them.
        static void Placeholders(dynamic deck)
        {
            dynamic layouts = deck.SlideMaster.CustomLayouts;
            dynamic made = layouts.Add((int)layouts.Count + 1);
            made.Name = "new";
            // ppPlaceholderBody, VerticalBody, Object, Chart, Bitmap, MediaClip, OrgChart, Table, VerticalObject, Picture
            foreach (var type in new[] { 2, 6, 7, 8, 9, 10, 11, 12, 17, 18 })
                Step("placeholder " + type, () =>
                {
                    dynamic one = layouts.Add((int)layouts.Count + 1);
                    one.Name = "placeholder." + type;
                    one.Shapes.AddPlaceholder(type, 100f, 150f, 300f, 200f);
                });
            Step("two placeholders", () =>
            {
                dynamic two = layouts.Add((int)layouts.Count + 1);
                two.Name = "placeholders.two";
                two.Shapes.AddPlaceholder(7, 50f, 150f, 300f, 200f);
                two.Shapes.AddPlaceholder(18, 400f, 150f, 300f, 200f);
            });
            Step("title off", () => { dynamic l = layouts.Add((int)layouts.Count + 1); l.Name = "title.off"; l.Shapes.Title.Delete(); });
            Step("title on", () => { dynamic l = layouts.Add((int)layouts.Count + 1); l.Name = "title.on"; l.Shapes.Title.Delete(); l.Shapes.AddTitle(); });
            Step("footers off", () => { dynamic l = layouts.Add((int)layouts.Count + 1); l.Name = "footers.off"; Show(l, 0); });
            Step("footers on", () => { dynamic l = layouts.Add((int)layouts.Count + 1); l.Name = "footers.on"; Show(l, 0); Show(l, -1); });
        }

        static void Show(dynamic page, int on)
        {
            page.HeadersFooters.DateAndTime.Visible = on;
            page.HeadersFooters.Footer.Visible = on;
            page.HeadersFooters.SlideNumber.Visible = on;
        }

        // Slides named after what came before them: footers on one slide, on its layout, on the master.
        static void Footers(dynamic deck)
        {
            dynamic layout = deck.SlideMaster.CustomLayouts.Item(2);
            Action<string> add = name => { dynamic s = deck.Slides.AddSlide((int)deck.Slides.Count + 1, layout); s.Name = name; };
            add("before");
            Step("slide", () => { dynamic s = deck.Slides.Item("before"); Show(s, -1); s.HeadersFooters.Footer.Text = "Footer of a slide"; });
            add("behind-a-slide-with-footers");
            Step("copy", () => { dynamic s = deck.Slides.Item("before").Duplicate().Item(1); s.Name = "copy-of-a-slide-with-footers"; });
            Step("layout", () => { Show(layout, -1); layout.HeadersFooters.Footer.Text = "Footer of the layout"; });
            add("after-footers-on-the-layout");
            Step("master", () => { Show(deck.SlideMaster, -1); deck.SlideMaster.HeadersFooters.Footer.Text = "Footer of the master"; });
            add("after-footers-on-the-master");
        }
    }
}
