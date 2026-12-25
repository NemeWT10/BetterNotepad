using System.IO;
using System.Runtime.CompilerServices;
using BetterNotepad.Core;
using BetterNotepad.Core.Commands;
using BetterNotepad.Core.Localization;
using BetterNotepad.Documents;
using BetterNotepad.UI;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// What <see cref="IOfficeContent.CanRun"/> and <see cref="IOfficeContent.Run"/> are asked for. The app command is the same word
/// with a prefix: "office.bold" (all kinds), "word.alignLeft", "sheet.fillDown", "slides.newSlide".
/// </summary>
public static class OfficeCommandIds
{
    // Edit menu, clipboard and find: the app's own commands ("edit.undo", "editor.find"…) come through as these
    public const string Undo = "undo", Redo = "redo", Cut = "cut", Copy = "copy", Paste = "paste", SelectAll = "selectAll", Find = "find", Replace = "replace",
        FindNext = "findNext", FindPrevious = "findPrevious", GoTo = "goTo";

    // all kinds
    public const string PasteText = "pasteText", Bold = "bold", Italic = "italic", Underline = "underline", Strikethrough = "strikethrough", FontGrow = "fontGrow", FontShrink = "fontShrink",
        ClearFormat = "clearFormat", CopyFormat = "copyFormat", Link = "link", Comment = "comment", Spelling = "spelling", Picture = "picture", ToggleRibbon = "toggleRibbon";

    // Word
    public const string AlignLeft = "alignLeft", AlignCenter = "alignCenter", AlignRight = "alignRight", Justify = "justify", FontDialog = "fontDialog", ParagraphDialog = "paragraphDialog",
        LineSingle = "lineSingle", LineOneHalf = "lineOneHalf", LineDouble = "lineDouble", Indent = "indent", Outdent = "outdent", Bullets = "bullets", Numbering = "numbering",
        ClearParagraph = "clearParagraph", StyleNormal = "styleNormal", Heading1 = "heading1", Heading2 = "heading2", Heading3 = "heading3", Superscript = "superscript", Subscript = "subscript",
        PageBreak = "pageBreak", Table = "table", Equation = "equation", Footnote = "footnote", Caption = "caption", Contents = "contents", UpdateFields = "updateFields", ShowMarks = "showMarks",
        WordCount = "wordCount", ChangeCase = "changeCase", PageNumbersFrom = "pageNumbersFrom", TurnPage = "turnPage", ShortWords = "shortWords", Hyphenation = "hyphenation", RemoveBlankPage = "removeBlankPage",
        EditShapeText = "editShapeText";

    // Excel
    public const string FormatCells = "formatCells", FillDown = "fillDown", FillRight = "fillRight", AutoSum = "autoSum", InsertFunction = "insertFunction", EditCell = "editCell", Filter = "filter",
        SortAscending = "sortAscending", SortDescending = "sortDescending", InsertDate = "insertDate", InsertTime = "insertTime", FormatNumber = "formatNumber", FormatTime = "formatTime",
        FormatDate = "formatDate", FormatCurrency = "formatCurrency", FormatPercent = "formatPercent", FormatScientific = "formatScientific", FormatGeneral = "formatGeneral", Border = "border",
        MergeCells = "mergeCells", WrapText = "wrapText", HideRows = "hideRows", UnhideRows = "unhideRows", HideColumns = "hideColumns", UnhideColumns = "unhideColumns", InsertCells = "insertCells",
        DeleteCells = "deleteCells", FreezePanes = "freezePanes", PreviousSheet = "previousSheet", NextSheet = "nextSheet", NewSheet = "newSheet", ShowFormulas = "showFormulas", Recalculate = "recalculate",
        Names = "names", MakeTable = "makeTable", Chart = "chart", FreezeHeader = "freezeHeader", UnmergeFill = "unmergeFill", CenterAcross = "centerAcross", ConvertNumbers = "convertNumbers", GoalSeek = "goalSeek", ProtectSheet = "protectSheet", ProtectWorkbook = "protectWorkbook", FlashFill = "flashFill", PivotTable = "pivotTable", PivotRecommended = "pivotRecommended", PivotChart = "pivotChart", PivotRefresh = "pivotRefresh", PivotRefreshAll = "pivotRefreshAll",
        PivotFields = "pivotFields", PivotOptions = "pivotOptions", PivotSource = "pivotSource", PivotGroup = "pivotGroup", PivotUngroup = "pivotUngroup", PivotClearFilters = "pivotClearFilters", PivotSlicer = "pivotSlicer", PivotTimeline = "pivotTimeline";

    // PowerPoint
    public const string NewSlide = "newSlide", Duplicate = "duplicate", DuplicateSlide = "duplicateSlide", DeleteSlide = "deleteSlide", HideSlide = "hideSlide", ResetSlide = "resetSlide", AddSection = "addSection",
        ShowFromStart = "showFromStart", ShowFromHere = "showFromHere", PresenterView = "presenterView", ShowScreen = "showScreen", SetUpShow = "setUpShow", Group = "group", Ungroup = "ungroup", BringForward = "bringForward",
        SendBackward = "sendBackward", BringToFront = "bringToFront", SendToBack = "sendToBack", TextBox = "textBox", Video = "video", Audio = "audio", HeaderFooter = "headerFooter", NumbersAfterTitle = "numbersAfterTitle",
        SlideSize = "slideSize", Background = "background", FitText = "fitText", DeckFonts = "deckFonts", DeckSize = "deckSize", DeckLanguage = "deckLanguage", AnimationPane = "animationPane", SelectionPane = "selectionPane",
        Guides = "guides", Grid = "grid", Ruler = "ruler", Notes = "notes", SlideSorter = "slideSorter", NormalView = "normalView", MasterView = "masterView", FitWindow = "fitWindow", SavePictures = "savePictures";
}

/// <summary>
/// The Word, Excel and PowerPoint commands of the palette, the menus and the shortcut settings: one table, from which titles (PL / EN) and
/// shortcuts are registered. Shortcuts are those of the original programs and act only while the page, grid or slide has the keyboard; the
/// app's own (zoom, tabs, palette, save) stay, and Ctrl+Alt+letter is never used (AltGr on a Polish keyboard).
/// </summary>
internal static class OfficeCommands
{
    private static readonly DocumentKind[] Every = [DocumentKind.Word, DocumentKind.Sheet, DocumentKind.Slides], WordOnly = [DocumentKind.Word], SheetOnly = [DocumentKind.Sheet], SlidesOnly = [DocumentKind.Slides];

    private sealed record Entry(string Prefix, string Command, string? Gesture, string Pl, string En, string? Search = null, bool Alt = false)
    {
        public string Id => Prefix + "." + Command + (Alt ? "Alt" : "");

        public DocumentKind[] Kinds => Prefix switch { "word" => WordOnly, "sheet" => SheetOnly, "slides" => SlidesOnly, _ => Every };
    }

    private static readonly Entry[] Table =
    [
        new("office", OfficeCommandIds.PasteText, "Ctrl+Shift+V", "Wklej sam tekst", "Paste text only", "paste plain bez formatowania unformatted"),
        new("office", OfficeCommandIds.Bold, "Ctrl+B", "Pogrubienie", "Bold"),
        new("office", OfficeCommandIds.Italic, "Ctrl+I", "Kursywa", "Italic"),
        new("office", OfficeCommandIds.Underline, "Ctrl+U", "Podkreślenie", "Underline"),
        new("office", OfficeCommandIds.Strikethrough, null, "Przekreślenie", "Strikethrough"),
        new("office", OfficeCommandIds.FontGrow, "Ctrl+Shift+.", "Większa czcionka", "Larger font", "size rozmiar"),
        new("office", OfficeCommandIds.FontShrink, "Ctrl+Shift+,", "Mniejsza czcionka", "Smaller font", "size rozmiar"),
        new("office", OfficeCommandIds.CopyFormat, "Ctrl+Shift+C", "Kopiuj formatowanie (malarz formatów)", "Copy formatting (format painter)", "painter"),
        new("office", OfficeCommandIds.Link, "Ctrl+K", "Wstaw link…", "Insert link…", "hiperłącze hyperlink url"),
        new("office", OfficeCommandIds.Comment, "Shift+F2", "Nowy komentarz", "New comment", "notatka note"),
        new("office", OfficeCommandIds.Spelling, "F7", "Sprawdź pisownię", "Check spelling", "ortografia proofing"),
        new("office", OfficeCommandIds.Picture, null, "Wstaw obraz…", "Insert picture…", "zdjęcie grafika image photo"),
        new("office", OfficeCommandIds.ToggleRibbon, "Ctrl+F1", "Zwiń / rozwiń wstążkę", "Collapse / expand the ribbon", "pasek narzędzi toolbar"),

        new("word", OfficeCommandIds.AlignLeft, "Ctrl+L", "Wyrównaj do lewej", "Align left"),
        new("word", OfficeCommandIds.AlignCenter, "Ctrl+E", "Wyśrodkuj", "Center"),
        new("word", OfficeCommandIds.AlignRight, "Ctrl+R", "Wyrównaj do prawej", "Align right"),
        new("word", OfficeCommandIds.Justify, "Ctrl+J", "Wyjustuj", "Justify"),
        new("word", OfficeCommandIds.FontDialog, "Ctrl+D", "Czcionka…", "Font…"),
        new("word", OfficeCommandIds.ParagraphDialog, null, "Akapit…", "Paragraph…", "odstępy wcięcia spacing indent"),
        new("word", OfficeCommandIds.LineSingle, "Ctrl+1", "Interlinia 1", "Single line spacing", "odstęp"),
        new("word", OfficeCommandIds.LineOneHalf, "Ctrl+5", "Interlinia 1,5", "1.5 line spacing", "odstęp"),
        new("word", OfficeCommandIds.LineDouble, "Ctrl+2", "Interlinia 2", "Double line spacing", "odstęp"),
        new("word", OfficeCommandIds.Indent, "Ctrl+M", "Zwiększ wcięcie", "Increase indent"),
        new("word", OfficeCommandIds.Outdent, "Ctrl+Shift+M", "Zmniejsz wcięcie", "Decrease indent"),
        new("word", OfficeCommandIds.Bullets, "Ctrl+Shift+L", "Lista punktowana", "Bulleted list", "wypunktowanie"),
        new("word", OfficeCommandIds.Numbering, null, "Lista numerowana", "Numbered list", "numerowanie"),
        new("word", OfficeCommandIds.ClearFormat, "Ctrl+Space", "Wyczyść formatowanie znaków", "Clear character formatting", "reset"),
        new("word", OfficeCommandIds.ClearParagraph, "Ctrl+Q", "Wyczyść formatowanie akapitu", "Clear paragraph formatting", "reset"),
        new("word", OfficeCommandIds.StyleNormal, "Ctrl+Shift+N", "Styl: Normalny", "Style: Normal"),
        new("word", OfficeCommandIds.Heading1, "Ctrl+Alt+1", "Styl: Nagłówek 1", "Style: Heading 1"),
        new("word", OfficeCommandIds.Heading2, "Ctrl+Alt+2", "Styl: Nagłówek 2", "Style: Heading 2"),
        new("word", OfficeCommandIds.Heading3, "Ctrl+Alt+3", "Styl: Nagłówek 3", "Style: Heading 3"),
        new("word", OfficeCommandIds.Superscript, "Ctrl+Shift+=", "Indeks górny", "Superscript"),
        new("word", OfficeCommandIds.Subscript, "Ctrl+=", "Indeks dolny", "Subscript"),
        new("word", OfficeCommandIds.ChangeCase, "Shift+F3", "Zmień wielkość liter", "Change case", "wielkie małe litery uppercase lowercase"),
        new("word", OfficeCommandIds.PageBreak, "Ctrl+Enter", "Podział strony", "Page break", "nowa strona"),
        new("word", OfficeCommandIds.Table, null, "Wstaw tabelę…", "Insert table…"),
        new("word", OfficeCommandIds.Equation, "Alt+=", "Wstaw równanie", "Insert equation", "wzór formula math"),
        new("word", OfficeCommandIds.Footnote, null, "Wstaw przypis dolny", "Insert footnote"),
        new("word", OfficeCommandIds.Caption, null, "Wstaw podpis (Rysunek N)", "Insert caption (Figure N)", "rysunek tabela figure"),
        new("word", OfficeCommandIds.Contents, null, "Wstaw spis treści", "Insert table of contents", "toc"),
        new("word", OfficeCommandIds.UpdateFields, "F9", "Aktualizuj pola", "Update fields", "spis treści toc numery refresh"),
        new("word", OfficeCommandIds.ShowMarks, "Ctrl+Shift+8", "Pokaż znaki niedrukowane (¶)", "Show formatting marks (¶)", "akapit spacje paragraph"),
        new("word", OfficeCommandIds.WordCount, "Ctrl+Shift+G", "Liczba wyrazów…", "Word count…", "statystyka znaki statistics"),
        new("word", OfficeCommandIds.PageNumbersFrom, null, "Numeruj strony od…", "Number pages from…", "numery stron strona tytułowa page numbers title page"),
        new("word", OfficeCommandIds.TurnPage, null, "Ta strona poziomo", "Turn this page sideways", "orientacja landscape orientation portrait pionowo"),
        new("word", OfficeCommandIds.ShortWords, null, "Przenieś sieroty", "Fix short words", "wiszące spójniki koniec wiersza orphans widows"),
        new("word", OfficeCommandIds.Hyphenation, null, "Dzielenie wyrazów…", "Hyphenation…", "łącznik przenoszenie wyrazów koniec wiersza hyphens"),
        new("word", OfficeCommandIds.RemoveBlankPage, null, "Usuń pustą stronę", "Remove the blank page", "pusta kartka empty"),
        new("word", OfficeCommandIds.EditShapeText, "F2", "Edytuj tekst w zaznaczonym kształcie", "Edit the text in the selected shape", "pole tekstowe text box"),

        new("sheet", OfficeCommandIds.FormatCells, "Ctrl+1", "Formatuj komórki…", "Format cells…"),
        new("sheet", OfficeCommandIds.EditCell, "F2", "Edytuj komórkę", "Edit cell"),
        new("sheet", OfficeCommandIds.FillDown, "Ctrl+D", "Wypełnij w dół", "Fill down"),
        new("sheet", OfficeCommandIds.FillRight, "Ctrl+R", "Wypełnij w prawo", "Fill right"),
        new("sheet", OfficeCommandIds.AutoSum, "Alt+=", "Autosumowanie", "AutoSum", "suma sum"),
        new("sheet", OfficeCommandIds.InsertFunction, "Shift+F3", "Wstaw funkcję…", "Insert function…", "formuła formula fx"),
        new("sheet", OfficeCommandIds.Filter, "Ctrl+Shift+L", "Filtr", "Filter"),
        new("sheet", OfficeCommandIds.SortAscending, null, "Sortuj rosnąco", "Sort ascending", "a z"),
        new("sheet", OfficeCommandIds.SortDescending, null, "Sortuj malejąco", "Sort descending", "z a"),
        new("sheet", OfficeCommandIds.InsertDate, "Ctrl+;", "Wstaw dzisiejszą datę", "Insert today's date"),
        new("sheet", OfficeCommandIds.InsertTime, "Ctrl+Shift+;", "Wstaw bieżącą godzinę", "Insert the current time"),
        new("sheet", OfficeCommandIds.FormatGeneral, "Ctrl+Shift+`", "Format: ogólny", "Format: general"),
        new("sheet", OfficeCommandIds.FormatNumber, "Ctrl+Shift+1", "Format: liczbowy", "Format: number"),
        new("sheet", OfficeCommandIds.FormatTime, "Ctrl+Shift+2", "Format: godzina", "Format: time"),
        new("sheet", OfficeCommandIds.FormatDate, "Ctrl+Shift+3", "Format: data", "Format: date"),
        new("sheet", OfficeCommandIds.FormatCurrency, "Ctrl+Shift+4", "Format: walutowy", "Format: currency"),
        new("sheet", OfficeCommandIds.FormatPercent, "Ctrl+Shift+5", "Format: procentowy", "Format: percent"),
        new("sheet", OfficeCommandIds.FormatScientific, "Ctrl+Shift+6", "Format: naukowy", "Format: scientific"),
        new("sheet", OfficeCommandIds.ClearFormat, null, "Wyczyść formatowanie komórek", "Clear cell formatting", "reset"),
        new("sheet", OfficeCommandIds.Border, "Ctrl+Shift+7", "Obramowanie dookoła", "Outline border"),
        new("sheet", OfficeCommandIds.MergeCells, null, "Scal i wyśrodkuj", "Merge and center", "scalanie unmerge"),
        new("sheet", OfficeCommandIds.WrapText, null, "Zawijaj tekst w komórce", "Wrap text in the cell"),
        new("sheet", OfficeCommandIds.HideRows, "Ctrl+9", "Ukryj wiersze", "Hide rows"),
        new("sheet", OfficeCommandIds.UnhideRows, "Ctrl+Shift+9", "Odkryj wiersze", "Unhide rows"),
        new("sheet", OfficeCommandIds.HideColumns, "Ctrl+0", "Ukryj kolumny", "Hide columns"),
        new("sheet", OfficeCommandIds.UnhideColumns, null, "Odkryj kolumny", "Unhide columns"),
        new("sheet", OfficeCommandIds.InsertCells, "Ctrl+Shift+=", "Wstaw komórki…", "Insert cells…", "wiersz kolumna row column"),
        new("sheet", OfficeCommandIds.DeleteCells, "Ctrl+-", "Usuń komórki…", "Delete cells…", "wiersz kolumna row column"),
        new("sheet", OfficeCommandIds.InsertCells, "Ctrl+NumPlus", "Wstaw komórki (drugi skrót)", "Insert cells (alternate shortcut)", Alt: true),
        new("sheet", OfficeCommandIds.DeleteCells, "Ctrl+NumMinus", "Usuń komórki (drugi skrót)", "Delete cells (alternate shortcut)", Alt: true),
        new("sheet", OfficeCommandIds.FreezePanes, null, "Zablokuj / odblokuj okienka", "Freeze / unfreeze panes", "nagłówek przyklej"),
        new("sheet", OfficeCommandIds.FreezeHeader, null, "Zablokuj nagłówek", "Freeze the header", "przyklej wiersz górny top row"),
        new("sheet", OfficeCommandIds.UnmergeFill, null, "Rozłącz komórki i wypełnij", "Unmerge cells and fill", "scalone rozdziel split"),
        new("sheet", OfficeCommandIds.CenterAcross, null, "Wyśrodkuj tytuł bez scalania", "Center a title without merging", "scal center across selection"),
        new("sheet", OfficeCommandIds.ConvertNumbers, null, "Zamień tekst na liczby", "Convert text to numbers", "liczby jako tekst"),
        new("sheet", OfficeCommandIds.GoalSeek, null, "Szukaj wyniku…", "Goal seek…", "analiza warunkowa co jeśli cel what-if"),
        new("sheet", OfficeCommandIds.FlashFill, "Ctrl+E", "Wypełnianie błyskawiczne", "Flash fill", "uzupełnij kolumnę według przykładu wzoru pattern example"),
        new("sheet", OfficeCommandIds.ProtectSheet, null, "Chroń arkusz / nie chroń…", "Protect / unprotect the sheet…", "ochrona hasło zablokuj password lock"),
        new("sheet", OfficeCommandIds.ProtectWorkbook, null, "Chroń skoroszyt / nie chroń…", "Protect / unprotect the workbook…", "ochrona struktura arkusze hasło zablokuj password lock structure"),
        new("sheet", OfficeCommandIds.PivotTable, null, "Wstaw tabelę przestawną…", "Insert PivotTable…", "pivot zestawienie podsumowanie summary report raport"),
        new("sheet", OfficeCommandIds.PivotRecommended, null, "Polecane tabele przestawne…", "Recommended PivotTables…", "pivot zestawienie propozycje suggestions"),
        new("sheet", OfficeCommandIds.PivotChart, null, "Wstaw wykres przestawny", "Insert PivotChart", "pivot chart diagram"),
        new("sheet", OfficeCommandIds.PivotRefresh, "Alt+F5", "Odśwież tabelę przestawną", "Refresh the PivotTable", "pivot refresh przelicz"),
        new("sheet", OfficeCommandIds.PivotRefreshAll, "Ctrl+Alt+F5", "Odśwież wszystkie tabele przestawne", "Refresh all PivotTables", "pivot refresh przelicz"),
        new("sheet", OfficeCommandIds.PivotFields, null, "Tabela przestawna: pokaż / ukryj listę pól", "PivotTable: show / hide the field list", "pivot panel fields"),
        new("sheet", OfficeCommandIds.PivotOptions, null, "Tabela przestawna: opcje…", "PivotTable: options…", "pivot ustawienia settings"),
        new("sheet", OfficeCommandIds.PivotSource, null, "Tabela przestawna: zmień źródło danych…", "PivotTable: change data source…", "pivot zakres range"),
        new("sheet", OfficeCommandIds.PivotGroup, null, "Tabela przestawna: grupuj", "PivotTable: group", "pivot daty miesiące przedziały dates months"),
        new("sheet", OfficeCommandIds.PivotUngroup, null, "Tabela przestawna: rozgrupuj", "PivotTable: ungroup", "pivot"),
        new("sheet", OfficeCommandIds.PivotClearFilters, null, "Tabela przestawna: wyczyść filtry", "PivotTable: clear filters", "pivot filtr"),
        new("sheet", OfficeCommandIds.PivotSlicer, null, "Wstaw fragmentator…", "Insert slicer…", "pivot filtr przyciski slicer"),
        new("sheet", OfficeCommandIds.PivotTimeline, null, "Wstaw oś czasu…", "Insert timeline…", "pivot filtr daty timeline dates"),
        new("sheet", OfficeCommandIds.PreviousSheet, "Ctrl+PgUp", "Poprzedni arkusz", "Previous sheet"),
        new("sheet", OfficeCommandIds.NextSheet, "Ctrl+PgDn", "Następny arkusz", "Next sheet"),
        new("sheet", OfficeCommandIds.NewSheet, "Shift+F11", "Dodaj arkusz do skoroszytu", "Add a sheet to the workbook"),
        new("sheet", OfficeCommandIds.ShowFormulas, "Ctrl+`", "Pokaż formuły", "Show formulas"),
        new("sheet", OfficeCommandIds.Recalculate, "F9", "Przelicz", "Recalculate"),
        new("sheet", OfficeCommandIds.Names, "Ctrl+F3", "Menedżer nazw…", "Name manager…", "zakres range"),
        new("sheet", OfficeCommandIds.MakeTable, "Ctrl+T", "Formatuj jako tabelę…", "Format as table…"),
        new("sheet", OfficeCommandIds.Chart, null, "Wstaw wykres…", "Insert chart…", "diagram"),

        new("slides", OfficeCommandIds.NewSlide, "Ctrl+M", "Nowy slajd", "New slide", "dodaj add"),
        new("slides", OfficeCommandIds.Duplicate, "Ctrl+D", "Duplikuj zaznaczone", "Duplicate the selection", "kopia obiekt slajd copy object slide"),
        new("slides", OfficeCommandIds.DuplicateSlide, "Ctrl+Shift+D", "Duplikuj slajd", "Duplicate the slide", "kopia copy"),
        new("slides", OfficeCommandIds.DeleteSlide, null, "Usuń slajd", "Delete the slide", "remove skasuj"),
        new("slides", OfficeCommandIds.HideSlide, null, "Ukryj slajd w pokazie (lub pokaż)", "Hide the slide in the show (or show it)", "pomiń skip unhide odkryj"),
        new("slides", OfficeCommandIds.ResetSlide, null, "Przywróć układ slajdu", "Reset the slide to its layout", "resetuj"),
        new("slides", OfficeCommandIds.AddSection, null, "Dodaj sekcję", "Add a section"),
        new("slides", OfficeCommandIds.ShowFromStart, "F5", "Pokaz slajdów od początku", "Slide show from the beginning", "prezentuj uruchom start present play"),
        new("slides", OfficeCommandIds.ShowFromHere, "Shift+F5", "Pokaz slajdów od bieżącego slajdu", "Slide show from this slide", "prezentuj uruchom start present play"),
        new("slides", OfficeCommandIds.PresenterView, "Alt+F5", "Pokaz slajdów z widokiem prezentera", "Slide show with presenter view", "notatki prelegent speaker notes"),
        new("slides", OfficeCommandIds.SetUpShow, null, "Przygotuj pokaz slajdów…", "Set up slide show…", "konfiguruj kiosk pętla zakres pióro loop range pen"),
        new("slides", OfficeCommandIds.ShowScreen, null, "Wybierz ekran dla publiczności…", "Choose the audience's screen…", "monitor projektor projector"),
        new("slides", OfficeCommandIds.AlignLeft, "Ctrl+L", "Wyrównaj tekst do lewej", "Align text left"),
        new("slides", OfficeCommandIds.AlignCenter, "Ctrl+E", "Wyśrodkuj tekst", "Center text"),
        new("slides", OfficeCommandIds.AlignRight, "Ctrl+R", "Wyrównaj tekst do prawej", "Align text right"),
        new("slides", OfficeCommandIds.Justify, "Ctrl+J", "Wyjustuj tekst", "Justify text"),
        new("slides", OfficeCommandIds.FontDialog, "Ctrl+T", "Czcionka na slajdzie…", "Font on the slide…"),
        new("slides", OfficeCommandIds.ParagraphDialog, null, "Akapit na slajdzie…", "Paragraph on the slide…", "odstępy wcięcia spacing indent"),
        new("slides", OfficeCommandIds.Indent, "Shift+Alt+Right", "Zwiększ poziom listy", "Increase the list level", "wcięcie indent demote"),
        new("slides", OfficeCommandIds.Outdent, "Shift+Alt+Left", "Zmniejsz poziom listy", "Decrease the list level", "wcięcie outdent promote"),
        new("slides", OfficeCommandIds.Bullets, null, "Punktory", "Bullets", "lista wypunktowanie list"),
        new("slides", OfficeCommandIds.Numbering, null, "Numerowanie", "Numbering", "lista list"),
        new("slides", OfficeCommandIds.ClearFormat, "Ctrl+Space", "Wyczyść formatowanie tekstu", "Clear text formatting", "reset"),
        new("slides", OfficeCommandIds.Superscript, "Ctrl+Shift+=", "Indeks górny na slajdzie", "Superscript on the slide"),
        new("slides", OfficeCommandIds.Subscript, "Ctrl+=", "Indeks dolny na slajdzie", "Subscript on the slide"),
        new("slides", OfficeCommandIds.ChangeCase, "Shift+F3", "Zmień wielkość liter na slajdzie", "Change case on the slide", "wielkie małe litery uppercase lowercase"),
        new("slides", OfficeCommandIds.FitText, null, "Dopasuj tekst do pola", "Fit the text into its box", "za długi nie mieści się shrink overflow autofit"),
        new("slides", OfficeCommandIds.EditShapeText, "F2", "Edytuj tekst obiektu (i z powrotem do obiektu)", "Edit the text of the object (and back to the object)"),
        new("slides", OfficeCommandIds.Group, "Ctrl+G", "Grupuj obiekty", "Group objects"),
        new("slides", OfficeCommandIds.Ungroup, "Ctrl+Shift+G", "Rozgrupuj obiekty", "Ungroup objects"),
        new("slides", OfficeCommandIds.BringForward, "Ctrl+]", "Przesuń do przodu", "Bring forward", "kolejność warstwa order layer"),
        new("slides", OfficeCommandIds.SendBackward, "Ctrl+[", "Przesuń do tyłu", "Send backward", "kolejność warstwa order layer"),
        new("slides", OfficeCommandIds.BringToFront, "Ctrl+Shift+]", "Przesuń na wierzch", "Bring to front", "kolejność warstwa order layer"),
        new("slides", OfficeCommandIds.SendToBack, "Ctrl+Shift+[", "Przesuń na spód", "Send to back", "kolejność warstwa order layer"),
        new("slides", OfficeCommandIds.TextBox, null, "Wstaw pole tekstowe", "Insert a text box"),
        new("slides", OfficeCommandIds.Table, null, "Wstaw tabelę na slajd…", "Insert a table on the slide…"),
        new("slides", OfficeCommandIds.Chart, null, "Wstaw wykres na slajd…", "Insert a chart on the slide…", "diagram"),
        new("slides", OfficeCommandIds.Equation, "Alt+=", "Wstaw równanie na slajd", "Insert an equation on the slide", "wzór formula math"),
        new("slides", OfficeCommandIds.Video, null, "Wstaw film…", "Insert a video…", "wideo mp4 multimedia movie"),
        new("slides", OfficeCommandIds.Audio, null, "Wstaw dźwięk…", "Insert a sound…", "audio mp3 multimedia music"),
        new("slides", OfficeCommandIds.HeaderFooter, null, "Stopka, data i numery slajdów…", "Footer, date and slide numbers…", "nagłówek header"),
        new("slides", OfficeCommandIds.NumbersAfterTitle, null, "Slajd tytułowy bez numeru, następny ma 1", "Title slide without a number, the next one is 1", "numery slajdów slide numbers"),
        new("slides", OfficeCommandIds.SlideSize, null, "Rozmiar slajdów…", "Slide size…", "16:9 4:3 format proporcje"),
        new("slides", OfficeCommandIds.Background, null, "Tło slajdu…", "Slide background…", "kolor obraz color picture"),
        new("slides", OfficeCommandIds.DeckFonts, null, "Czcionki w prezentacji…", "Fonts of the presentation…", "brakujące zamień missing replace"),
        new("slides", OfficeCommandIds.DeckSize, null, "Rozmiar pliku i największe obrazy…", "File size and the biggest pictures…", "zmniejsz kompresuj compress shrink"),
        new("slides", OfficeCommandIds.DeckLanguage, null, "Język pisowni całej prezentacji…", "Spelling language of the whole presentation…", "ortografia proofing"),
        new("slides", OfficeCommandIds.AnimationPane, null, "Okienko animacji", "Animation pane", "efekty kolejność effects order"),
        new("slides", OfficeCommandIds.SelectionPane, "Alt+F10", "Okienko zaznaczenia (lista obiektów)", "Selection pane (list of objects)", "warstwy layers"),
        new("slides", OfficeCommandIds.Guides, "Alt+F9", "Prowadnice", "Guides"),
        new("slides", OfficeCommandIds.Grid, "Shift+F9", "Siatka", "Gridlines"),
        new("slides", OfficeCommandIds.Ruler, "Shift+Alt+F9", "Linijka", "Ruler"),
        new("slides", OfficeCommandIds.Notes, null, "Notatki prelegenta", "Speaker notes", "notes"),
        new("slides", OfficeCommandIds.NormalView, null, "Widok normalny", "Normal view"),
        new("slides", OfficeCommandIds.SlideSorter, null, "Sortowanie slajdów", "Slide sorter", "miniatury thumbnails overview"),
        new("slides", OfficeCommandIds.MasterView, null, "Wzorzec slajdów", "Slide master", "układ layout szablon"),
        new("slides", OfficeCommandIds.FitWindow, null, "Dopasuj slajd do okna", "Fit the slide to the window", "powiększenie zoom"),
    ];

    [ModuleInitializer]
    internal static void RegisterTexts() => Loc.Register(Table.ToDictionary(e => "cmd." + e.Id, e => (e.Pl, e.En)));

    /// <summary>The commands engines are asked for, by kind (tests).</summary>
    internal static IEnumerable<(string Id, string Command, DocumentKind[] Kinds)> All => Table.Select(e => (e.Id, e.Command, e.Kinds));

    /// <summary>
    /// The key belongs by default to a Word / Excel / PowerPoint command that the user gave another shortcut (or none): the view, which knows
    /// the usual keys itself, must leave it alone.
    /// </summary>
    internal static bool IsFreed(DocumentKind kind, KeyChord chord) =>
        Table.Any(e => e.Gesture is not null && e.Kinds.Contains(kind) && KeyChord.Parse(e.Gesture) == chord && Keymap.GestureFor(e.Id) != chord);

    private static OfficeDocumentView? ViewOf(CommandContext c) => AppCommands.WindowOf(c)?.ActiveView as OfficeDocumentView;

    public static void Register()
    {
        foreach (var e in Table)
        {
            var command = e.Command;
            CommandRegistry.Register(new AppCommand
            {
                Id = e.Id, TitleKey = "cmd." + e.Id, CategoryKey = "cmd.cat." + e.Prefix, DefaultGesture = e.Gesture, SearchTerms = e.Search, Kinds = e.Kinds, ShowInPalette = !e.Alt,
                // the ribbon and the show are meant wherever the keyboard is in the window
                Scope = command is OfficeCommandIds.ToggleRibbon or OfficeCommandIds.ShowFromStart or OfficeCommandIds.ShowFromHere or OfficeCommandIds.PresenterView ? CommandScope.Window : CommandScope.Content,
                Execute = c => ViewOf(c)?.Run(command),
                CanExecute = c => ViewOf(c) is { } v && v.CanRun(command),
            });
        }

        void File(string id, string? gesture, string search, Action<CommandContext> run, Func<CommandContext, bool>? can = null, DocumentKind[]? kinds = null) => CommandRegistry.Register(new AppCommand
        {
            Id = id, TitleKey = "cmd." + id, CategoryKey = "cmd.cat.file", DefaultGesture = gesture, SearchTerms = search, Kinds = kinds, Execute = run, CanExecute = can,
        });
        File("office.newWord", null, "word docx dokument document nowy new pismo", c => AppCommands.WindowOf(c)?.NewOfficeTab(DocumentKind.Word, c.Group));
        File("office.newSheet", null, "excel xlsx arkusz spreadsheet skoroszyt workbook nowy new tabela", c => AppCommands.WindowOf(c)?.NewOfficeTab(DocumentKind.Sheet, c.Group));
        File("office.newSlides", null, "powerpoint pptx prezentacja presentation slajdy slides nowy new pokaz deck", c => AppCommands.WindowOf(c)?.NewOfficeTab(DocumentKind.Slides, c.Group));
        File("office.print", "Ctrl+P", "drukuj wydruk printer drukarka", c => MainWindow.Fire(Print(ViewOf(c)!)), c => ViewOf(c)?.Content is { CanPrint: true }, Every);
        File("office.exportPdf", null, "pdf eksport export zapisz save", c => MainWindow.Fire(Print(ViewOf(c)!)), c => ViewOf(c)?.Content is { CanPrint: true }, Every);
        File("office.exportPictures", null, "png obraz slajd image picture export eksport zapisz save", c =>
        {
            // the form at the slide; a pinned window has none and asks with dialogs
            if (ViewOf(c) is not { } v) return;
            if (v.CanRun(OfficeCommandIds.SavePictures)) v.Run(OfficeCommandIds.SavePictures);
            else MainWindow.Fire(ExportPictures(v));
        }, c => ViewOf(c)?.Content is { CanPrint: true }, SlidesOnly);
        File("office.info", null, "metadane właściwości metadata properties autor author hash sha", c => ViewOf(c)?.ToggleInfo(), c => ViewOf(c)?.Document.FilePath is not null && !ViewOf(c)!.IsCompact, Every);
        // (the tab may be a text tab or a card that says why nothing is shown: no view of ours is asked)
        File("office.openAsText", null, "rtf fodt fods fodp źródło kod source raw xml", c => AppCommands.WindowOf(c)?.OpenAsText(c.Document!), c => MainWindow.CanOpenAsText(c.Document), Every);
        File("office.openAsDocument", null, "rtf fodt word dokument document podgląd", c => AppCommands.WindowOf(c)?.OpenAsDocument(c.Document!), c => MainWindow.CanOpenAsDocument(c.Document));
    }

    /// <summary>The slide in front or all of them as PNG; null = the document asks which.</summary>
    internal static async Task ExportPictures(OfficeDocumentView v, bool? all = null)
    {
        var doc = (OfficeDocument)v.Document;
        if (MainWindow.Of(v) is not { } w || w.AskSaveFile(Path.ChangeExtension(doc.Title, ".png"), Loc.T("office.type.Png") + " (*.png)|*.png", 1, doc.FilePath) is not { } picked) return;
        try
        {
            await doc.ExportPicturesAsync(Path.ChangeExtension(picked.Path, ".png"), all);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException or InvalidOperationException)
        {
            Log.Warn($"office: pictures of {doc.Title}: {ex.Message}");
            w.Toasts.Show(Loc.T("save.failed", Path.GetFileName(picked.Path), ex.Message), ToastKind.Error);
        }
    }

    /// <summary>Printing and PDF share one view in the tab: what will come out is seen first.</summary>
    private static async Task Print(OfficeDocumentView v)
    {
        try
        {
            await v.Content!.ShowPrintAsync(v.Document.Title, v.Document.FilePath);
        }
        catch (Exception ex)
        {
            Log.Error("office: print view", ex);
            MainWindow.Of(v)?.Toasts.Show(Loc.T("pdf.printFailed", ex.Message), ToastKind.Error);
        }
    }
}
