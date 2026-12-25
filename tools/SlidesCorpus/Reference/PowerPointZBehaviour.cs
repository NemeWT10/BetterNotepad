namespace SlidesCorpus
{
    // Tries what PowerPoint does with slides when they are duplicated, given another layout or added. Every result keeps the name of what was
    // done; what happened is then read from the copy.
    public sealed partial class PowerPoint
    {
        [MethodImpl(MethodImplOptions.NoInlining)]
        void WriteBehaviour(dynamic app, string file, string target)
        {
            Directory.CreateDirectory(target);
            dynamic deck = app.Presentations.Open(file, -1, 0, 0);
            try
            {
                int count = deck.Slides.Count;
                dynamic layouts = deck.SlideMaster.CustomLayouts;
                for (var i = 1; i <= count; i++) deck.Slides.Item(i).Name = "original." + i;
                for (var i = 1; i <= count; i++)
                {
                    dynamic slide = deck.Slides.Item("original." + i);
                    dynamic copy = slide.Duplicate().Item(1);
                    copy.Name = "duplicate." + i;
                    copy.MoveTo((int)deck.Slides.Count);
                    // Layouts: 1 title, 2 title and content, 3 section, 4 two contents, 5 comparison, 6 title only, 7 blank, 8 and 9 with caption.
                    foreach (var layout in new[] { 2, 4, 5, 6, 7, 8, 9 })
                    {
                        dynamic other = slide.Duplicate().Item(1);
                        other.Name = "layout" + layout + "." + i;
                        other.MoveTo((int)deck.Slides.Count);
                        other.CustomLayout = layouts.Item(layout);
                    }
                    // A new slide right behind this one, as "New slide" makes it.
                    dynamic added = deck.Slides.AddSlide((int)slide.SlideIndex + 1, slide.CustomLayout);
                    added.Name = "added-after." + i;
                }
                deck.SaveCopyAs(Path.Combine(target, Path.GetFileNameWithoutExtension(file) + "-result.pptx"), 24);
                Console.WriteLine(Path.GetFileNameWithoutExtension(file) + ": " + deck.Slides.Count + " slides");
            }
            finally { deck.Saved = -1; deck.Close(); }
        }
    }
}
