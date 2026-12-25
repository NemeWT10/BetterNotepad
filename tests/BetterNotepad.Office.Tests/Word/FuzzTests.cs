using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>
/// Thousands of random operations: after each one the document must be sound, undoing everything gives back the very first version,
/// and what is saved reads back equal. BN_FUZZ sets the number of operations per document (default 250), BN_SEED the first seed;
/// BN_KEEP names a folder for the saved results, to open them with Word; BN_ONLY takes only documents with this in their name.
/// </summary>
public class FuzzTests
{
    private static readonly int Steps = int.TryParse(Environment.GetEnvironmentVariable("BN_FUZZ"), out var n) ? n : 250;
    private static readonly int FirstSeed = int.TryParse(Environment.GetEnvironmentVariable("BN_SEED"), out var n) ? n : 1;

    public static IEnumerable<object[]> Runs => Samples.Names.Where(n => ((string)n[0]).Contains(Environment.GetEnvironmentVariable("BN_ONLY") ?? "", StringComparison.Ordinal)).SelectMany(n =>
        Enumerable.Range(FirstSeed, 3).Select(seed => new object[] { n[0], seed }));

    [Fact]
    public void Random_edits_keep_every_document_sound()
    {
        var failures = new System.Collections.Concurrent.ConcurrentBag<string>();
        Parallel.ForEach(Runs, new ParallelOptions { MaxDegreeOfParallelism = 3 }, run =>
        {
            var log = new List<string>();
            try
            {
                var saved = new Session((string)run[0], (int)run[1], log).Run(Steps);
                if (Environment.GetEnvironmentVariable("BN_KEEP") is not { Length: > 0 } folder) return;
                var name = Path.Combine(folder, $"{Path.GetFileNameWithoutExtension((string)run[0]).Replace(' ', '-')}-{run[1]}");
                File.WriteAllBytes(name + ".docx", saved);
                File.WriteAllLines(name + ".txt", log);
            }
            catch (Exception e)
            {
                var where = e is Xunit.Sdk.XunitException ? e.Message : e.GetType().Name + ": " + e.Message + "\n" + string.Join('\n', (e.StackTrace ?? "").Split('\n').Take(8));
                failures.Add($"{run[0]}, seed {run[1]}, step {log.Count}: {where}\n   last: {string.Join(" | ", log.TakeLast(3))}");
            }
        });
        Assert.True(failures.IsEmpty, $"{failures.Count} runs failed\n" + string.Join("\n\n", failures.OrderBy(f => f, StringComparer.Ordinal).Take(12)));
    }

    private sealed class Session
    {
        private readonly Random _random;
        private readonly List<string> _log;
        private readonly OfficePackage _package;
        private readonly WordDocument _first;
        private readonly DocumentEditor _e;
        private readonly HashSet<string> _loose;
        private readonly bool _large;
        private WordFragment? _clipboard;
        private FormatPainter? _painter;

        public Session(string name, int seed, List<string> log)
        {
            _random = new Random(seed * 7919 + name.Length * 31 + name[0]);
            _log = log;
            _package = Samples.Open(name);
            _first = WordReader.Read(_package);
            _loose = Invariants.Loose(_first);
            _e = new DocumentEditor(_first, _package);
            _large = _first.Paragraphs(StoryId.Body).Count() > 300;
            _e.Changed += Check;
        }

        /// <summary>The change event must describe exactly what changed: old blocks with the new ones put in give the new story.</summary>
        private static void Check(DocumentChange c)
        {
            foreach (var s in c.Stories.Where(s => s.Kind == StoryChangeKind.Changed))
            {
                var before = c.Before.Get(s.Story)!.Blocks;
                var after = c.After.Get(s.Story)!.Blocks;
                Assert.Equal(after.Length, before.Length - s.OldCount + s.NewCount);
                for (var i = 0; i < s.Start; i++) Assert.Same(before[i], after[i]);
                for (var i = 1; i <= before.Length - s.Start - s.OldCount; i++) Assert.Same(before[^i], after[^i]);
            }
            foreach (var id in c.Before.Stories.Keys.Union(c.After.Stories.Keys))
                if (c.Before.Get(id) is not { } was || c.After.Get(id) is not { } now || !was.Blocks.SequenceEqual(now.Blocks)) Assert.Contains(c.Stories, s => s.Story == id);
        }

        public byte[] Run(int steps)
        {
            for (var i = 0; i < steps; i++)
            {
                RandomSelection();
                var before = _e.Document;
                Operation();
                Assert.True(_e.Document.IsValid(_e.Selection.Anchor) && _e.Document.IsValid(_e.Selection.Focus), "the selection is nowhere: " + _e.Selection);
                if (!ReferenceEquals(before, _e.Document) && (!_large || i % 10 == 0)) Invariants.Check(_e.Document, _loose);
                if (i % (_large ? 100 : 40) == 39) Invariants.SavesAndReads(_e.Document, _package);
                if (_random.Next(12) == 0)
                    for (var k = _random.Next(1, 5); k > 0; k--) _ = _random.Next(2) == 0 ? _e.Undo() : _e.Redo();
            }
            Invariants.Check(_e.Document, _loose);
            var saved = Invariants.SavesAndReads(_e.Document, _package);
            while (_e.Redo())
            {
            }
            var last = _e.Document;
            while (_e.Undo())
            {
            }
            // more steps than the history holds: the first versions are gone
            if (steps < 900)
            {
                Assert.Same(_first, _e.Document);
                Assert.False(_e.IsModified);
            }
            while (_e.Redo())
            {
            }
            Assert.Same(last, _e.Document);
            _package.Dispose();
            return saved;
        }

        private DocPosition RandomPosition(StoryId story)
        {
            var all = _e.Document.Paragraphs(story).ToList();
            var (path, p) = all[_random.Next(all.Count)];
            var offset = _random.Next(4) switch { 0 => 0, 1 => p.Text.Length, _ => _random.Next(p.Text.Length + 1) };
            return new DocPosition(story, path, offset);
        }

        private void RandomSelection()
        {
            if (_random.Next(4) == 0 && _e.Document.IsValid(_e.Caret)) return; // go on where the last one ended
            var story = StoryId.Body;
            // the lines between text and notes are stories as well, but nobody can put the caret into them (and Word refuses pictures there)
            var others = _e.Document.AllStories().Where(x => x.NoteType is null && x.Id.Kind != StoryKind.Body).Select(x => x.Id).ToList();
            if (_random.Next(others.Exists(static x => x.Kind == StoryKind.TextBox) ? 3 : 8) == 0 && others.Count > 0) story = others[_random.Next(others.Count)];
            var a = RandomPosition(story);
            var b = a;
            switch (_random.Next(6))
            {
                case 0: b = RandomPosition(story); break;
                case 1 or 2: b = a.At(_random.Next(_e.Document.ParagraphAt(a).Text.Length + 1)); break;
                case 3:
                    // a few paragraphs on
                    var all = _e.Document.Paragraphs(story).Select(x => x.Path).ToList();
                    var path = all[Math.Min(all.Count - 1, all.IndexOf(a.Path) + _random.Next(4))];
                    b = new DocPosition(story, path, _random.Next(((Paragraph)_e.Document.BlockAt(story, path)).Text.Length + 1));
                    break;
            }
            _e.Select(new DocRange(a, b));
        }

        private T Pick<T>(params T[] of) => of[_random.Next(of.Length)];

        private void Operation()
        {
            var ops = new (int Weight, string Name, Action Run)[]
            {
                (30, "type", () => _e.TypeText(Pick("a", " ", "ż", "word ", "two\nlines", "tab\there", "😀", "x\r\n\r\ny"))),
                (12, "enter", _e.InsertParagraph), (12, "backspace", () => _e.Backspace(_random.Next(4) == 0)), (12, "delete", () => _e.DeleteForward(_random.Next(4) == 0)), (3, "line break",
                    _e.InsertLineBreak),
                (2, "page break", _e.InsertPageBreak), (1, "column break", _e.InsertColumnBreak), (2, "symbol", () => _e.InsertSymbol('\uF04A', "Wingdings")),
                (4, "bold", _e.ToggleBold), (2, "italic", _e.ToggleItalic), (2, "underline", () => _e.ToggleUnderline()), (1, "super", _e.ToggleSuperscript), (1, "strike", _e.ToggleStrike),
                (3, "format", () => _e.Format(new TextFormat { Font = Pick("Arial", "Calibri"), Size = Pick(9.0, 12, 14.5), Color = Pick(WColor.Automatic, WColor.Of(new global::BetterNotepad.Office.Drawing.Rgba(0xFF112233))),
                    Highlight = Pick("none", "yellow") })),
                (2, "grow", _e.GrowFont), (2, "shrink", _e.ShrinkFont), (2, "case", () => _e.ChangeCase(Pick(Enum.GetValues<CaseChange>()))), (2, "clear", _e.ClearFormatting),
                (2, "copy format", () => _painter = _e.CopyFormat()), (2, "paste format", () => { if (_painter is not null) _e.PasteFormat(_painter); }),
                (2, "align", () => _e.SetAlign(Pick(Enum.GetValues<ParaAlign>()))), (2, "indent", () => _e.ChangeIndent(_random.Next(2) == 0)), (1, "borders", () =>
                    _e.SetParagraphBorders(Pick(BorderSides.All, BorderSides.Top), Pick(null, new WBorder("single", WColor.Automatic, 4, 1)))),
                (3, "style", () => _e.ApplyStyle(_e.EnsureStyle(Pick("heading 1", "heading 2", "Normal", "Quote", "Strong", "Title")))),
                (1, "new style", () => _e.SetStyle(_e.StyleFromSelection("My style " + _random.Next(3)))), (1, "remove style", () => { if (_e.Document.Styles.All.FirstOrDefault(s => s.Custom
                    && s.Name.StartsWith("My", StringComparison.Ordinal)) is { } s) _e.RemoveStyle(s.Id); }),
                (3, "bullets", () => _e.ToggleBullets(Pick(null, "–", "✓"))), (3, "numbers", () => _e.ToggleNumbering(Pick(null, "a)", "I."))), (2, "list level", () => _e.ChangeListLevel(Pick(-1,
                    1))), (1, "multilevel", () => _e.SetList(Pick([.. ListTemplates.MultiLevel]))),
                (1, "restart", () => _e.RestartNumbering(_random.Next(1, 5))), (1, "continue", _e.ContinueNumbering), (1, "remove list", _e.RemoveList),
                (1, "section", () => _e.InsertSectionBreak(Pick(Enum.GetValues<SectionStart>()))), (1, "page setup", () => _e.ChangeSection(s => s with { MarginLeft = 1000,
                    Landscape = !s.Landscape }, _random.Next(2) == 0)),
                (2, "header", () => _e.EditHeader(Pick(Enum.GetValues<HeaderKind>()), _random.Next(2) == 0)), (1, "link header", () =>
                    { var n = _e.SectionNumber(_e.Caret); _e.LinkHeaderToPrevious(n, HeaderKind.Default, _random.Next(2) == 0, _random.Next(2) == 0); }),
                (1, "remove header", () => _e.RemoveHeader(_random.Next(2) == 0)), (1, "first page", () => _e.SetDifferentFirstPage(_random.Next(2) == 0)), (1, "odd even", () =>
                    _e.SetDifferentOddEven(_random.Next(2) == 0)), (1, "page number", () => _e.InsertPageNumber()),
                (1, "page color", () => _e.SetPageColor(Pick<WColor?>(null, WColor.Of(new global::BetterNotepad.Office.Drawing.Rgba(0xFFEEEEEE))))),
                (3, "table", () => _e.InsertTable(_random.Next(1, 4), _random.Next(1, 5))), (3, "rows", () => _e.InsertRows(_random.Next(2) == 0, _random.Next(1, 3))), (3, "columns", () =>
                    _e.InsertColumns(_random.Next(2) == 0, _random.Next(1, 3))),
                (2, "delete rows", _e.DeleteRows), (2, "delete columns", _e.DeleteColumns), (1, "delete table", _e.DeleteTable), (4, "merge", _e.MergeCells), (3, "split", () =>
                    _e.SplitCells(_random.Next(1, 4), _random.Next(1, 4))),
                (2, "cell borders", () => _e.SetCellBorders(Pick(BorderSides.All, BorderSides.Outside, BorderSides.InsideH, BorderSides.Top, BorderSides.DiagonalDown), Pick(null,
                    new WBorder("double", WColor.Automatic, 6, 0)))),
                (1, "cell color", () => _e.SetCellShading(Pick<WColor?>(null, WColor.Of(new global::BetterNotepad.Office.Drawing.Rgba(0xFFAABBCC))))), (1, "cell align", () => _e.SetCellAlign(Pick(Enum.GetValues<CellAlign>()),
                    Pick<ParaAlign?>(null, ParaAlign.Right))),
                (1, "column width", () => _e.SetColumnWidth(_random.Next(20, 200))), (1, "row height", () => _e.SetRowHeight(Pick<double?>(null, 30))), (1, "distribute", _e.DistributeColumns), (1,
                    "header row", () => _e.SetHeaderRow(_random.Next(2) == 0)),
                (1, "table style", () => _e.SetTableStyle(Pick("Plain Table 1", "Grid Table 4 Accent 1"))), (3, "tab", () => _e.NextCell(_random.Next(3) == 0)),
                (3, "picture", () => _e.InsertImage(new ImageData(Samples.Png) { Description = "a \"dot\"" }, Pick(null, new DrawingLayout { Wrap = Pick(Enum.GetValues<WrapKind>()), Width = 40,
                    Height = 20, XAlign = Pick(null, "right") }))),
                (3, "place picture", () => { if (Drawing() is { } at) _e.SetDrawing(at, _e.GetDrawing(at)! with { Wrap = Pick(Enum.GetValues<WrapKind>()), Width = _random.Next(10, 300),
                    Rotation = Pick(0, 90), Crop = Pick(default, (0.1, 0, 0, 0.2)) }); }),
                (2, "move picture", () => { if (Drawing() is { } at) _e.MoveDrawing(at, RandomPosition(at.Story)); }), (2, "amend", () => { if (Drawing() is { } at) _e.Amend(() => _e.MoveDrawing(at,
                    RandomPosition(at.Story), keepSelection: true)); }),
                (1, "drawing", () => { if (Drawing() is { } at && at.Story == _e.Caret.Story) _e.InsertDrawing(((DrawingObject)_e.Document.ParagraphAt(at).ObjectAtOffset(at.Offset)!).Raw); }), (1,
                    "replace picture", () => { if (Drawing() is { } at) _e.ReplaceImage(at, new ImageData(Samples.Png), _random.Next(2) == 0); }),
                (3, "link", () => _e.SetLink(Pick(null, "https://example.org/" + _random.Next(3)), Pick(null, "place"), Pick(null, "link text"))), (2, "remove link", _e.RemoveLink),
                (2, "bookmark", () => _e.AddBookmark("mark" + _random.Next(4))), (1, "remove bookmark", () => _e.RemoveBookmark("mark" + _random.Next(4))),
                (3, "note", () => _e.InsertNote(_random.Next(2) == 0, Pick("", "a note\nof two"))), (1, "delete note", () => { if (_e.Document.Stories.Keys.FirstOrDefault(k =>
                    k.Kind is StoryKind.Footnote) is { Key: not null } n) _e.DeleteNote(n); }),
                (3, "comment", () => _e.AddComment("why?", "Somebody", "S")), (2, "reply", () => { if (Comment() is { } c) _e.ReplyToComment(c, "because", "Else", "E"); }), (1, "resolve", () =>
                    { if (Comment() is { } c) _e.ResolveComment(c, true); }),
                (1, "edit comment", () => { if (Comment() is { } c) _e.EditComment(c, "changed\ntwice"); }), (1, "delete comment", () => { if (Comment() is { } c) _e.DeleteComment(c); }),
                (2, "caption", () => _e.InsertCaption(Pick("Figure", "Table no"), "text", _random.Next(2) == 0)), (2, "reference", Reference), (1, "contents", () =>
                    _e.InsertContents(new ContentsOptions { Title = "Contents" }, _ => "3")),
                (1, "update contents", () => _e.UpdateContents(p => (p.Path.Top % 7).ToString())), (2, "update fields", () => _e.UpdateFields(_ => "5", 9, _random.Next(2) == 0)), (1, "date", () => _e.InsertDate("d.MM.yyyy",
                    "1.02.2026", _random.Next(2) == 0)),
                (1, "equation", () => _e.InsertEquation("<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>", _random.Next(2) == 0)),
                (2, "replace all", () => _e.ReplaceAll(new FindOptions(Pick("a", "or", "word")) { WholeWords = _random.Next(2) == 0 }, Pick("", "A", "longer text"))), (1, "replace pattern", () =>
                    _e.ReplaceAll(new FindOptions("(\\w)(\\w+)") { Regex = true, Within = _e.Selection }, "$2$1")),
                (1, "replace", () => _e.Replace(new FindOptions("e"), "E")),
                (4, "copy", () => _clipboard = Transfer(_e.Copy())), (2, "paste kept", () => { if (_clipboard is not null) _e.Paste(_clipboard, Pick(PasteMode.Keep, PasteMode.Match, PasteMode.TextOnly)); }),
                (1, "change paste", () => _e.ChangePaste(Pick(PasteMode.Keep, PasteMode.Match, PasteMode.TextOnly))),
                (2, "number pages", () => _e.NumberPagesFrom(new PageNumbering(RandomPosition(StoryId.Body)) { FirstNumber = _random.Next(1, 9), Place = Pick(Enum.GetValues<NumberPlace>()), AlsoOnTitlePage = _random.Next(2) == 0 })),
                (1, "no page numbers", _e.RemovePageNumbers), (2, "turn pages", () => _e.TurnPages(new DocRange(RandomPosition(StoryId.Body), RandomPosition(StoryId.Body)), _random.Next(2) == 0)),
                (2, "blank page", () => { var (a, b) = (RandomPosition(StoryId.Body), RandomPosition(StoryId.Body)); if (_e.FindBlankPageCause(a < b ? a : b, _random.Next(3) == 0 ? null : a < b ? b : a) is { } c) Assert.True(_e.RemoveBlankPage(c)); }),
                (1, "short words", () => _e.BindShortWords(Pick("pl", "en"), Pick<DocRange?>(null, _e.Selection))), (1, "autocorrect", () => _e.AutoCorrect(_e.Selection, Pick("corrected", ""))),
                (3, "cut", () => _clipboard = Transfer(_e.Cut())), (6, "paste", () => { if (_clipboard is not null) _e.Paste(_clipboard); }),
                (3, "move", () => _e.Move(_e.Selection, RandomPosition(_e.Selection.Story), _random.Next(3) == 0)), (1, "text", () => _e.ToPlainText()), (1, "html", () => _e.ToHtml()), (2, "state",
                    () => _e.GetFormat()),
            };
            var at = _random.Next(ops.Sum(o => o.Weight));
            var op = ops.First(o => (at -= o.Weight) < 0);
            _log.Add($"{op.Name} at {_e.Selection}");
            op.Run();
        }

        /// <summary>Every other fragment goes through its bytes, as it does over the clipboard.</summary>
        private WordFragment Transfer(WordFragment f) => _random.Next(2) == 0 ? f : WordFragment.FromBytes(f.ToBytes());

        private DocPosition? Drawing()
        {
            var all = _e.Document.AllStories().SelectMany(s => BlockTree.Paragraphs(s.Blocks, BlockPath.Root).SelectMany(x => x.Paragraph.Objects.Where(o => o.Object is DrawingObject).Select(o =>
                new DocPosition(s.Id, x.Path, o.Offset))))
                .Where(p => _e.GetDrawing(p) is not null).ToList();
            return all.Count == 0 ? null : all[_random.Next(all.Count)];
        }

        private int? Comment() => _e.Document.Comments.Count == 0 ? null : _e.Document.Comments.Keys.Order().ElementAt(_random.Next(_e.Document.Comments.Count));

        private void Reference()
        {
            var targets = _e.ReferenceTargets(Pick(Enum.GetValues<ReferenceKind>()));
            if (targets.Count > 0) _e.InsertReference(targets[_random.Next(targets.Count)], Pick(Enum.GetValues<ReferenceShow>()), true, _ => "2");
        }
    }
}
