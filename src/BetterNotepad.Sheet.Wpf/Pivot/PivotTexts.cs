namespace BetterNotepad.Sheet.Wpf;

/// <summary>Texts of pivot tables, slicers and timelines: key | Polish | English, in the words of Excel.</summary>
public static partial class SheetTexts
{
    private static void Pivots(Action<string, string, string> T)
    {
        foreach (var line in PivotBlock.AsSpan().EnumerateLines())
        {
            if (line.IsWhiteSpace() || line[0] == '#') continue;
            int a = line.IndexOf(" | "), b = line.LastIndexOf(" | ");
            T("pivot." + line[..a].ToString(), line[(a + 3)..b].ToString().Replace("\\n", "\n"), line[(b + 3)..].ToString().Replace("\\n", "\n"));
        }
    }

    private const string PivotBlock = """
        # the pane with the fields
        pane | Pola tabeli przestawnej | PivotTable Fields
        pane.choose | Wybierz pola, które chcesz dodać do raportu: | Choose fields to add to report:
        pane.drag | Przeciągnij pola między obszarami poniżej: | Drag fields between areas below:
        pane.search | Wyszukaj | Search
        pane.none | Brak pól o takiej nazwie | No field has such a name
        pane.tools | Układ listy pól | Layout of the field list
        pane.close | Zamknij listę pól | Close the field list
        pane.defer | Odłóż aktualizację układu | Defer layout update
        pane.update | Aktualizuj | Update
        pane.drop | Upuść pola tutaj | Drop fields here
        pane.stacked | Pola nad obszarami | Fields above areas
        pane.side | Pola obok obszarów | Fields beside areas
        pane.fields | Tylko pola | Fields only
        pane.areas2 | Tylko obszary (2 na 2) | Areas only (2 by 2)
        pane.areas1 | Tylko obszary (1 na 4) | Areas only (1 by 4)
        pane.az | Sortuj od A do Z | Sort A to Z
        pane.source | Sortuj w kolejności źródła danych | Sort in data source order
        pane.stale | Dane źródłowe się zmieniły | The source data has changed
        pane.pending | Zmiany czekają na „Aktualizuj” | Changes are waiting for “Update”
        pane.filter | Filtr pola {0} | Filter of {0}
        pane.list | Lista pól | List of fields
        pane.field.on | {0}, w raporcie: {1} | {0}, in the report: {1}
        pane.keys | Menu: Enter. Przenoszenie: Alt+strzałki. Usuwanie: Delete. | Menu: Enter. Move: Alt+arrows. Remove: Delete.
        area.page | Filtry | Filters
        area.column | Kolumny | Columns
        area.row | Wiersze | Rows
        area.value | Wartości | Values

        # menus of a field
        to.page | Dodaj do filtru raportu | Add to report filter
        to.column | Dodaj do etykiet kolumn | Add to column labels
        to.row | Dodaj do etykiet wierszy | Add to row labels
        to.value | Dodaj do wartości | Add to values
        to.slicer | Dodaj jako fragmentator | Add as slicer
        to.timeline | Dodaj jako oś czasu | Add as timeline
        up | Przenieś w górę | Move up
        down | Przenieś w dół | Move down
        first | Przenieś na początek | Move to beginning
        last | Przenieś na koniec | Move to end
        move.page | Przenieś do filtru raportu | Move to report filter
        move.column | Przenieś do etykiet kolumn | Move to column labels
        move.row | Przenieś do etykiet wierszy | Move to row labels
        move.value | Przenieś do wartości | Move to values
        remove | Usuń pole | Remove field
        fieldSettings | Ustawienia pola… | Field settings…
        valueSettings | Ustawienia pola wartości… | Value field settings…

        refresh | Odśwież | Refresh

        # functions and what values show
        fn.Sum | Suma | Sum
        fn.Count | Liczba | Count
        fn.Average | Średnia | Average
        fn.Max | Maksimum | Max
        fn.Min | Minimum | Min
        fn.Product | Iloczyn | Product
        fn.CountNumbers | Licznik num. | Count numbers
        fn.StdDev | OdchStd | StdDev
        fn.StdDevP | OdchStdp | StdDevp
        fn.Var | Wariancja | Var
        fn.VarP | Wariancja populacji | Varp
        as.Normal | Brak obliczeń | No calculation
        as.PercentOfGrandTotal | % sumy końcowej | % of grand total
        as.PercentOfColumn | % sumy kolumny | % of column total
        as.PercentOfRow | % sumy wiersza | % of row total
        as.PercentOf | % z… | % of…
        as.PercentOfParentRow | % sumy wiersza nadrzędnego | % of parent row total
        as.PercentOfParentColumn | % sumy kolumny nadrzędnej | % of parent column total
        as.PercentOfParent | % sumy elementu nadrzędnego… | % of parent total…
        as.Difference | Różnica… | Difference from…
        as.PercentDifference | % różnicy… | % difference from…
        as.RunningTotal | Suma bieżąca w… | Running total in…
        as.PercentRunningTotal | % sumy bieżącej w… | % running total in…
        as.RankAscending | Porządkuj od najmniejszych do największych… | Rank smallest to largest…
        as.RankDescending | Porządkuj od największych do najmniejszych… | Rank largest to smallest…
        as.Index | Indeks | Index
        base.previous | (poprzedni) | (previous)
        base.next | (następny) | (next)

        # the list behind the arrow of a field
        filter.field | Wybierz pole | Select field
        filter.az | Sortuj od A do Z | Sort A to Z
        filter.za | Sortuj od Z do A | Sort Z to A
        filter.small | Sortuj od najmniejszych do największych | Sort smallest to largest
        filter.large | Sortuj od największych do najmniejszych | Sort largest to smallest
        filter.old | Sortuj od najstarszych do najnowszych | Sort oldest to newest
        filter.new | Sortuj od najnowszych do najstarszych | Sort newest to oldest
        filter.more | Więcej opcji sortowania… | More sort options…
        filter.clear | Wyczyść filtr z „{0}” | Clear filter from “{0}”
        filter.label | Filtry etykiet | Label filters
        filter.value | Filtry wartości | Value filters
        filter.date | Filtry dat | Date filters
        filter.several | Zaznacz wiele elementów | Select multiple items
        filter.all | (Zaznacz wszystko) | (Select all)
        filter.found | (Zaznacz wszystkie wyniki) | (Select all results)
        filter.none | Brak pasujących elementów | No matching items
        filter.more.items | Pokazano pierwsze {0}. Reszta: wyszukaj. | The first {0} are shown. Search for the others.
        op.CaptionEqual | Równa się… | Equals…
        op.CaptionNotEqual | Nie równa się… | Does not equal…
        op.CaptionBeginsWith | Zaczyna się od… | Begins with…
        op.CaptionNotBeginsWith | Nie zaczyna się od… | Does not begin with…
        op.CaptionEndsWith | Kończy się na… | Ends with…
        op.CaptionNotEndsWith | Nie kończy się na… | Does not end with…
        op.CaptionContains | Zawiera… | Contains…
        op.CaptionNotContains | Nie zawiera… | Does not contain…
        op.CaptionGreaterThan | Większe niż… | Greater than…
        op.CaptionGreaterThanOrEqual | Większe niż lub równe… | Greater than or equal to…
        op.CaptionLessThan | Mniejsze niż… | Less than…
        op.CaptionLessThanOrEqual | Mniejsze niż lub równe… | Less than or equal to…
        op.CaptionBetween | Między… | Between…
        op.CaptionNotBetween | Nie między… | Not between…
        op.ValueEqual | Równa się… | Equals…
        op.ValueNotEqual | Nie równa się… | Does not equal…
        op.ValueGreaterThan | Większe niż… | Greater than…
        op.ValueGreaterThanOrEqual | Większe niż lub równe… | Greater than or equal to…
        op.ValueLessThan | Mniejsze niż… | Less than…
        op.ValueLessThanOrEqual | Mniejsze niż lub równe… | Less than or equal to…
        op.ValueBetween | Między… | Between…
        op.ValueNotBetween | Nie między… | Not between…
        op.Count | 10 pierwszych… | Top 10…
        op.DateEqual | Równa się… | Equals…
        op.DateNotEqual | Nie równa się… | Does not equal…
        op.DateOlderThan | Przed… | Before…
        op.DateOlderThanOrEqual | Przed lub równe… | Before or equal to…
        op.DateNewerThan | Po… | After…
        op.DateNewerThanOrEqual | Po lub równe… | After or equal to…
        op.DateBetween | Między… | Between…
        op.DateNotBetween | Nie między… | Not between…
        op.Tomorrow | Jutro | Tomorrow
        op.Today | Dzisiaj | Today
        op.Yesterday | Wczoraj | Yesterday
        op.NextWeek | Następny tydzień | Next week
        op.ThisWeek | Bieżący tydzień | This week
        op.LastWeek | Ubiegły tydzień | Last week
        op.NextMonth | Następny miesiąc | Next month
        op.ThisMonth | Bieżący miesiąc | This month
        op.LastMonth | Ubiegły miesiąc | Last month
        op.NextQuarter | Następny kwartał | Next quarter
        op.ThisQuarter | Bieżący kwartał | This quarter
        op.LastQuarter | Ubiegły kwartał | Last quarter
        op.NextYear | Następny rok | Next year
        op.ThisYear | Bieżący rok | This year
        op.LastYear | Ubiegły rok | Last year
        op.YearToDate | Od początku roku | Year to date
        op.period | Wszystkie daty w okresie | All dates in the period
        op.quarter | Kwartał {0} | Quarter {0}

        # what is said when something does not go
        covers | W zakresie {0} są już dane. Zastąpić je tabelą przestawną? | There is already data in {0}. Replace it with the pivot table?
        notRefreshed | Nie odświeżono: {0} | Not refreshed: {0}
        no.NothingToDo | Nie ma tu nic do zmiany | There is nothing to change here
        no.SourceEmpty | Dane źródłowe nie mają wierszy pod nagłówkiem | The source data has no rows below its header
        no.SourceHeaderMissing | Kolumna źródła nie ma nazwy: wpisz ją w komórce {0} | A column of the source has no name: type one in {0}
        no.SourceGone | Zakres, tabela lub nazwa z danymi źródłowymi już nie istnieje | The range, table or name with the source data is not there any more
        no.SourceOutside | Dane są w innym pliku lub bazie, a program nie nawiązuje połączeń | The data is in another file or a database, and this program opens no connections
        no.DataModel | Tabela korzysta z modelu danych Excela: można ją oglądać, ale nie przeliczyć | The table uses the data model of Excel: it can be looked at, but not calculated
        no.SourceConsolidated | Tabela łączy kilka zakresów: można ją oglądać, ale nie odświeżyć | The table joins several ranges: it can be looked at, but not refreshed
        no.CoversCells | W zakresie {0} są już dane | There is already data in {0}
        no.CoversPivot | Raport zachodziłby na tabelę przestawną „{0}” | The report would overlap the pivot table “{0}”
        no.CoversTable | Raport zachodziłby na tabelę „{0}” | The report would overlap the table “{0}”
        no.CoversMerged | Raport zachodziłby na scalone komórki {0} | The report would overlap merged cells {0}
        no.CoversArray | Raport zachodziłby na formułę tablicową {0} | The report would overlap an array formula {0}
        no.OutOfSheet | Raport nie zmieściłby się w arkuszu | The report would not fit on the sheet
        no.SheetProtected | Ten arkusz jest chroniony i nie pozwala używać tabel przestawnych | This sheet is protected and does not allow pivot tables
        no.NameInvalid | Ta nazwa jest nieprawidłowa | This name is not valid
        no.NameTaken | Nazwa „{0}” jest już zajęta | The name “{0}” is already taken
        no.CannotGroup | Tych elementów nie można zgrupować: zaznacz co najmniej dwa albo pole z samymi liczbami lub datami | These items cannot be grouped: select at least two, or a field with only numbers or dates
        no.GroupLimits | Początek, koniec i krok grupowania nie pasują do siebie | Start, end and step of the groups do not go together
        no.GroupAndCalculatedItem | Grupy i elementy obliczeniowe wykluczają się w całych danych tabeli przestawnej. Przeszkadza pole „{0}” | Groups and calculated items exclude each other in the whole data of a PivotTable. The field in the way is “{0}”
        no.FormulaInvalid | Nie można odczytać formuły lub nie ma w niej znanej nazwy: {0} | The formula cannot be read, or a name in it is not known: {0}
        no.CalculatedFieldOnlyValue | Pole obliczeniowe „{0}” może stać tylko w obszarze Wartości | The calculated field “{0}” can only stand among the values
        no.CalculatedItemPlace | Gdy dane mają elementy obliczeniowe, pole może stać tylko w jednym miejscu: nie dwa razy w wartościach, nie w wartościach i zarazem w innym obszarze, a pole z takimi elementami także nie w filtrach. Dotyczy pola „{0}” | With calculated items in the data a field can stand in one place only: not twice among the values, not among the values and in another area, and a field with such items not in the filters either. This is about the field “{0}”
        no.CalculatedItemFunction | Średnia, odchylenie, wariancja i własne funkcje sum częściowych nie działają razem z elementami obliczeniowymi. Dotyczy pola „{0}” | Averages, deviations, variances and subtotals with functions of their own do not go together with calculated items. This is about the field “{0}”
        no.LastItem | Co najmniej jeden element pola „{0}” musi być widoczny | At least one item of “{0}” has to stay visible
        no.TooManyItems | To pole ma za dużo różnych elementów jak na ten obszar | This field has too many different items for this area
        no.NoRecords | Plik nie zawiera danych tej tabeli: najpierw ją odśwież | The file came without the data of this table: refresh it first
        no.NeedsDataModel | Liczenie różnych wartości wymaga modelu danych Excela | Counting different values needs the data model of Excel
        no.NeedsDates | Oś czasu wymaga pola z samymi datami | A timeline needs a field with only dates
        no.Damaged | Opis tabeli przestawnej w pliku jest uszkodzony; komórki zostają, jakie są | The description of the pivot table in the file is damaged; its cells stay as they are
        no.NoDetails | Ta komórka nie jest wartością raportu, więc nie ma szczegółów | This cell is no value of the report, so there are no details
        no.CellNotEditable | Tej komórki raportu nie można zmienić wpisywaniem: zmień dane źródłowe lub ustawienia pola | This cell of the report cannot be typed into: change the source data or the settings of the field

        # making one
        pick | Zaznacz na arkuszu | Select on the sheet
        create | Tworzenie tabeli przestawnej | Create PivotTable
        create.chart | Tworzenie wykresu przestawnego | Create PivotChart
        create.source | Tabela lub zakres | Table or range
        create.where | Miejsce raportu | Place of the report
        create.new | Nowy arkusz | New worksheet
        create.here | Istniejący arkusz | Existing worksheet
        create.place | Lokalizacja | Location
        create.badSource | Podaj zakres z danymi, nazwę tabeli lub nazwę zakresu | Enter a range with data, or the name of a table or range
        create.badPlace | Podaj komórkę, w której ma się zacząć raport | Enter the cell where the report should begin
        suggest | Polecane tabele przestawne | Recommended PivotTables
        suggest.note | Dane: {0} | Data: {0}
        suggest.none | Do tych danych nie ma gotowych propozycji | There are no ready suggestions for this data
        suggest.blank | Pusta tabela przestawna | Blank PivotTable
        chooseField | Zaznacz co najmniej jedno pole | Choose at least one field
        empty | Aby utworzyć raport, zaznacz pola na liście pól tabeli przestawnej. | To build a report, choose fields from the PivotTable field list.
        noDetails | Pokazywanie szczegółów jest wyłączone w opcjach tabeli | Showing details is switched off in the options of the table

        # settings of a field and of a value
        subtotals | Sumy częściowe | Subtotals
        field.source | Pole źródłowe: {0} | Source field: {0}
        field.name | Nazwa niestandardowa | Custom name
        field.page1 | Sumy częściowe i filtry | Subtotals & filters
        field.page2 | Układ i drukowanie | Layout & print
        field.automatic | Automatyczne | Automatic
        field.none | Brak | None
        field.custom | Niestandardowe | Custom
        field.functions | Funkcje | Functions
        field.form | Etykiety elementów | Item labels
        form.Compact | Forma kompaktowa | Compact form
        form.Outline | Forma konspektu | Outline form
        form.Tabular | Forma tabelaryczna | Tabular form
        value.page1 | Podsumowanie | Summarize
        value.page2 | Pokazywanie wartości | Show values
        value.page3 | Format liczby | Number format
        value.by | Podsumuj wartości według | Summarize value field by
        value.as | Pokaż wartości jako | Show values as
        value.field | Pole bazowe | Base field
        value.item | Element bazowy | Base item
        sort.title | Sortowanie: {0} | Sort: {0}
        sort.manual | Ręcznie (można przeciągać elementy) | Manual (items can be dragged)
        sort.up | Rosnąco | Ascending
        sort.down | Malejąco | Descending
        sort.by | Według | By
        sort.note | Kolejność utrzymuje się także po odświeżeniu. | The order is kept when the report is refreshed.

        # conditions
        cond.title.label | Filtr etykiet: {0} | Label filter: {0}
        cond.title.value | Filtr wartości: {0} | Value filter: {0}
        cond.title.date | Filtr dat: {0} | Date filter: {0}
        cond.show | Pokaż elementy, dla których | Show items for which
        cond.label | Etykieta | Label
        cond.value | Porównanie | Comparison
        cond.date | Data | Date
        cond.with | Wartość | Value
        cond.and | i | and
        cond.stars | ? zastępuje jeden znak, * dowolnie wiele znaków. | ? stands for one character, * for any number of them.
        cond.bad.label | Podaj tekst | Enter a text
        cond.bad.value | Podaj liczbę | Enter a number
        cond.bad.date | Podaj datę | Enter a date
        top.title | Filtr 10 pierwszych: {0} | Top 10 filter: {0}
        top.show | Pokaż | Show
        top.top | Górne | Top
        top.bottom | Dolne | Bottom
        top.count | Ile | How many
        top.unit | Jednostka | Unit
        top.items | Elementy | Items
        top.percent | Procent | Percent
        top.sum | Suma | Sum
        top.by | Według | By
        top.bad | Procent nie może być większy niż 100 | The percentage cannot be greater than 100

        # groups
        group | Grupowanie | Grouping
        group.start | Początek | Starting at
        group.end | Koniec | Ending at
        group.step | Co ile | By
        group.by | Według | By
        group.days | Liczba dni | Number of days
        group.daysNote | Liczba dni działa, gdy zaznaczone są same dni. | The number of days counts when only days are checked.
        group.auto | Niezmienione granice dopasowują się do danych przy odświeżaniu. | Limits that are left as they are follow the data at every refresh.
        group.badDays | Podaj liczbę dni od 1 do 32767 | Enter a number of days from 1 to 32767
        group.none | Zaznacz co najmniej jedną jednostkę | Choose at least one unit
        unit.Seconds | Sekundy | Seconds
        unit.Minutes | Minuty | Minutes
        unit.Hours | Godziny | Hours
        unit.Days | Dni | Days
        unit.Months | Miesiące | Months
        unit.Quarters | Kwartały | Quarters
        unit.Years | Lata | Years

        # calculated fields and items
        calc.field | Pole obliczeniowe | Calculated field
        calc.item | Element obliczeniowy w polu „{0}” | Calculated item in “{0}”
        calc.new | (nowe) | (new)
        calc.which | Pokaż | Show
        calc.name | Pole{0} | Field{0}
        calc.nameLabel | Nazwa | Name
        calc.formula | Formuła | Formula
        calc.names | Wstaw nazwę | Insert a name
        calc.note | Nazwę wstawia dwukrotne kliknięcie lub spacja. Przykład: =Kwota*0,23 | Double-click or press Space to insert a name. Example: =Amount*0.23
        calc.delete | Usuń | Delete

        # the whole table
        name | Nazwa | Name
        options | Opcje tabeli przestawnej | PivotTable options
        options.layout | Układ i format | Layout & format
        options.totals | Sumy i filtry | Totals & filters
        options.show | Wyświetlanie | Display
        options.print | Drukowanie | Printing
        options.data | Dane | Data
        options.alt | Tekst alternatywny | Alt text
        set.newItems | Uwzględniaj nowe elementy w filtrze ręcznym | Include new items in manual filter
        set.onTop | Sumy częściowe u góry każdej grupy | Subtotals at the top of each group
        set.repeat | Powtarzaj etykiety elementów | Repeat item labels
        set.blank | Pusty wiersz po każdej etykiecie | Blank line after each item label
        set.empty | Pokaż elementy bez danych | Show items with no data
        set.pageBreak | Podział strony po każdym elemencie (druk) | Page break after each item (print)
        set.merge | Scal i wyśrodkuj komórki z etykietami | Merge and center cells with labels
        set.indent | Wcięcie etykiet (znaki) | Indent of labels (characters)
        set.pageOrder | Pola filtrów | Filter fields
        set.down | W dół, potem w poprzek | Down, then over
        set.over | W poprzek, potem w dół | Over, then down
        set.pageWrap | Pól filtrów w kolumnie (0 = wszystkie) | Filter fields per column (0 = all)
        set.showErrors | Dla błędów pokaż tekst: | For error values show:
        set.errorText | Zamiast błędu | Instead of an error
        set.showEmpty | Dla pustych komórek pokaż tekst: | For empty cells show:
        set.emptyText | W pustej komórce | In an empty cell
        set.fit | Dopasuj szerokości kolumn przy zmianach | Autofit column widths on update
        set.keepFormats | Zachowaj formatowanie komórek przy zmianach | Preserve cell formatting on update
        set.rowTotals | Sumy końcowe wierszy | Grand totals for rows
        set.columnTotals | Sumy końcowe kolumn | Grand totals for columns
        set.severalFilters | Zezwalaj na wiele filtrów w polu | Allow multiple filters per field
        set.customLists | Używaj list niestandardowych do sortowania | Use custom lists when sorting
        set.buttons | Pokaż przyciski rozwijania i zwijania | Show expand/collapse buttons
        set.headers | Pokaż podpisy pól i strzałki filtrów | Display field captions and filter drop-downs
        set.classic | Klasyczny układ tabeli przestawnej | Classic PivotTable layout
        set.valuesRow | Pokaż wiersz „Wartości” | Show the Values row
        set.emptyRows | Pokaż wiersze bez danych | Show items with no data on rows
        set.emptyColumns | Pokaż kolumny bez danych | Show items with no data on columns
        set.sortFields | Lista pól od A do Z | Field list from A to Z
        set.printButtons | Drukuj przyciski rozwijania i zwijania | Print expand/collapse buttons
        set.repeatOnPages | Powtarzaj etykiety wierszy na każdej stronie | Repeat row labels on each printed page
        set.printTitles | Ustaw tytuły wydruku | Set print titles
        set.saveData | Zapisuj dane źródłowe w pliku | Save source data with file
        set.details | Pokazuj szczegóły po dwukrotnym kliknięciu | Enable show details
        set.refreshOnOpen | Odświeżaj przy otwieraniu pliku | Refresh data when opening the file
        set.missing | Usunięte elementy na listach | Deleted items kept in lists
        set.missing.auto | Automatycznie | Automatic
        set.missing.none | Brak | None
        set.missing.all | Wszystkie | All
        set.altTitle | Tytuł | Title
        set.altText | Opis | Description
        source | Zmiana źródła danych | Change data source
        source.note | Raport zostanie przeliczony na nowych danych; pola o tych samych nazwach zostają na miejscu. | The report is computed from the new data; fields with the same names stay in place.
        move | Przenoszenie tabeli przestawnej | Move PivotTable
        pages | Strony filtru raportu | Report filter pages
        pages.note | Dla każdego elementu wybranego filtru powstanie osobny arkusz z kopią raportu. | Every item of the chosen filter gets a sheet of its own with a copy of the report.
        detail | Pokaż szczegóły | Show detail
        detail.note | Wybierz pole ze szczegółami do pokazania. | Choose the field with the detail to show.

        # context menu
        numberFormat | Format liczby… | Number format…
        sort | Sortuj | Sort
        filterMenu | Filtr | Filter
        keep | Zachowaj tylko zaznaczone elementy | Keep only selected items
        hide | Ukryj zaznaczone elementy | Hide selected items
        filter.labelMore | Filtry etykiet… | Label filters…
        filter.dateMore | Filtry dat… | Date filters…
        filter.valueMore | Filtry wartości… | Value filters…
        subtotalOf | Suma częściowa „{0}” | Subtotal “{0}”
        expandMenu | Rozwiń/zwiń | Expand/collapse
        expand | Rozwiń | Expand
        collapse | Zwiń | Collapse
        expandAll | Rozwiń całe pole | Expand entire field
        collapseAll | Zwiń całe pole | Collapse entire field
        summarize | Podsumuj wartości według | Summarize values by
        showAs | Pokaż wartości jako | Show values as
        moreOptions | Więcej opcji… | More options…
        details | Pokaż szczegóły | Show details
        group.do | Grupuj… | Group…
        ungroup.do | Rozgrupuj | Ungroup
        moveMenu | Przenieś | Move
        item.first | Przenieś „{0}” na początek | Move “{0}” to beginning
        item.up | Przenieś „{0}” w górę | Move “{0}” up
        item.down | Przenieś „{0}” w dół | Move “{0}” down
        item.last | Przenieś „{0}” na koniec | Move “{0}” to end
        item.toRows | Przenieś pole „{0}” do wierszy | Move “{0}” to rows
        item.toColumns | Przenieś pole „{0}” do kolumn | Move “{0}” to columns
        removeNamed | Usuń „{0}” | Remove “{0}”
        options.do | Opcje tabeli przestawnej… | PivotTable options…
        pane.show | Pokaż listę pól | Show field list
        pane.hide | Ukryj listę pól | Hide field list

        # slicers and timelines
        slicer | Fragmentator | Slicer
        timeline | Oś czasu | Timeline
        insertSlicer | Wstawianie fragmentatorów | Insert slicers
        insertTimeline | Wstawianie osi czasu | Insert timelines
        slicer.on | zaznaczony | selected
        slicer.off | niezaznaczony | not selected
        slicer.all | wszystko zaznaczone | everything selected
        slicer.clear | Wyczyść filtr | Clear filter
        slicer.several | Zaznaczanie wielu elementów | Multi-select
        slicer.settings | Ustawienia fragmentatora | Slicer settings
        slicer.settings.do | Ustawienia fragmentatora… | Slicer settings…
        slicer.caption | Podpis | Caption
        slicer.showCaption | Pokaż nagłówek | Display header
        slicer.cross | Elementy bez danych | Items with no data
        slicer.cross.top | Oznaczone, na końcu | Marked, shown last
        slicer.cross.mark | Oznaczone, w swojej kolejności | Marked, in their order
        slicer.cross.none | Bez oznaczenia | Not marked
        slicer.missing | Pokaż elementy usunięte ze źródła danych | Show items deleted from the data source
        connections | Połączenia raportu | Report connections
        connections.do | Połączenia raportu… | Report connections…
        connections.note | Ten filtr przestawia zaznaczone tabele przestawne. | This filter changes the checked pivot tables.
        connections.none | Ta tabela nie ma jeszcze fragmentatorów ani osi czasu | This table has no slicers or timelines yet
        filterConnections | Połączenia filtrów | Filter connections
        timeline.all | Wszystkie okresy | All periods
        timeline.years | Lata | Years
        timeline.quarters | Kwartały | Quarters
        timeline.months | Miesiące | Months
        timeline.days | Dni | Days
        timeline.quarter | K{0} | Q{0}
        """;
}
