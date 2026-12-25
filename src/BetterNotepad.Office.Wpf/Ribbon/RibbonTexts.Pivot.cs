namespace BetterNotepad.Office.Wpf.Ribbon;

public static partial class RibbonTexts
{
    /// <summary>Pivot tables, slicers, timelines.</summary>
    private const string SheetPivot = """
        sheet.tab.pivot | Analiza tabeli przestawnej | PivotTable Analyze
        sheet.tab.pivotdesign | Projektowanie | Design
        sheet.tab.slicer | Fragmentator | Slicer
        sheet.tab.timeline | Oś czasu | Timeline

        sheet.pivot.new | Tabela przestawna | PivotTable
        sheet.pivot.new.tip | Podsumowuje dane: sumy, liczby i średnie według wybranych pól. | Sums up data: sums, counts and averages by the fields you choose.
        sheet.pivot.recommended | Polecane tabele przestawne | Recommended PivotTables
        sheet.pivot.recommended.tip | Gotowe zestawienia dobrane do zaznaczonych danych. | Ready summaries that suit the selected data.
        sheet.pivot.chart | Wykres przestawny | PivotChart
        sheet.pivot.chart.tip | Wykres, który zmienia się razem z tabelą przestawną. | A chart that changes together with the pivot table.
        sheet.group.filters | Filtry | Filters
        sheet.pivot.slicer | Wstaw fragmentator | Insert Slicer
        sheet.pivot.slicer.tip | Przyciski na arkuszu, które filtrują tabelę przestawną jednym kliknięciem. | Buttons on the sheet that filter the pivot table with one click.
        sheet.pivot.timeline | Wstaw oś czasu | Insert Timeline
        sheet.pivot.timeline.tip | Pasek z datami: przeciągnij, aby wybrać lata, kwartały, miesiące lub dni. | A band of dates: drag to choose years, quarters, months or days.

        sheet.group.pivot.table | Tabela przestawna | PivotTable
        sheet.pivot.name | Nazwa tabeli przestawnej | PivotTable name
        sheet.pivot.options | Opcje | Options
        sheet.pivot.pages | Pokaż strony filtru raportu… | Show report filter pages…
        sheet.group.pivot.field | Aktywne pole | Active field
        sheet.pivot.field | Aktywne pole | Active field
        sheet.pivot.field.tip | Nazwa pola aktywnej komórki. Wpisz inną, aby ją zmienić w raporcie. | The name of the field of the active cell. Type another one to change it in the report.
        sheet.pivot.field.settings | Ustawienia pola | Field settings
        sheet.pivot.expand | Rozwiń pole | Expand field
        sheet.pivot.collapse | Zwiń pole | Collapse field
        sheet.group.pivot.group | Grupuj | Group
        sheet.pivot.group | Grupuj zaznaczenie | Group selection
        sheet.pivot.group.tip | Zaznaczone elementy w grupę; liczby w przedziały, daty w miesiące, kwartały i lata. | Selected items into a group; numbers into ranges, dates into months, quarters and years.
        sheet.pivot.ungroup | Rozgrupuj | Ungroup
        sheet.group.pivot.filter | Filtr | Filter
        sheet.pivot.connections | Połączenia filtrów | Filter connections
        sheet.group.pivot.data | Dane | Data
        sheet.pivot.refresh | Odśwież | Refresh
        sheet.pivot.refresh.tip | Czyta dane źródłowe jeszcze raz. | Reads the source data again.
        sheet.pivot.refresh.all | Odśwież wszystko | Refresh all
        sheet.pivot.source | Zmień źródło danych | Change data source
        sheet.group.pivot.actions | Akcje | Actions
        sheet.pivot.clear | Wyczyść | Clear
        sheet.pivot.clear.filters | Wyczyść filtry | Clear filters
        sheet.pivot.clear.all | Wyczyść wszystko | Clear all
        sheet.pivot.delete | Usuń tabelę przestawną | Delete the pivot table
        sheet.pivot.select | Zaznacz | Select
        pivot.select.all | Cała tabela przestawna | Entire PivotTable
        pivot.select.labels | Etykiety | Labels
        pivot.select.values | Wartości | Values
        pivot.select.item | Aktywny element | Active item
        sheet.pivot.move | Przenieś tabelę przestawną | Move PivotTable
        sheet.group.pivot.calc | Obliczenia | Calculations
        sheet.pivot.calc | Pola i elementy | Fields & items
        sheet.pivot.calc.field | Pole obliczeniowe… | Calculated field…
        sheet.pivot.calc.item | Element obliczeniowy… | Calculated item…
        sheet.group.pivot.tools | Narzędzia | Tools
        sheet.group.pivot.show | Pokazywanie | Show
        sheet.pivot.list | Lista pól | Field list
        sheet.pivot.buttons | Przyciski +/- | +/- buttons
        sheet.pivot.headers | Nagłówki pól | Field headers
        sheet.pivot.chartbuttons | Przyciski pól wykresu | Chart field buttons

        sheet.group.pivot.layout | Układ | Layout
        sheet.pivot.subtotals | Sumy częściowe | Subtotals
        pivot.subtotals.none | Nie pokazuj sum częściowych | Do not show subtotals
        pivot.subtotals.bottom | Pokaż wszystkie sumy częściowe u dołu grupy | Show all subtotals at bottom of group
        pivot.subtotals.top | Pokaż wszystkie sumy częściowe u góry grupy | Show all subtotals at top of group
        sheet.pivot.totals | Sumy końcowe | Grand totals
        pivot.totals.none | Wyłącz dla wierszy i kolumn | Off for rows and columns
        pivot.totals.both | Włącz dla wierszy i kolumn | On for rows and columns
        pivot.totals.rows | Włącz tylko dla wierszy | On for rows only
        pivot.totals.columns | Włącz tylko dla kolumn | On for columns only
        sheet.pivot.form | Układ raportu | Report layout
        pivot.form.compact | Pokaż w formie kompaktowej | Show in compact form
        pivot.form.outline | Pokaż w formie konspektu | Show in outline form
        pivot.form.tabular | Pokaż w formie tabelarycznej | Show in tabular form
        sheet.pivot.repeat | Powtórz wszystkie etykiety elementów | Repeat all item labels
        sheet.pivot.norepeat | Nie powtarzaj etykiet elementów | Do not repeat item labels
        sheet.pivot.blank | Puste wiersze | Blank rows
        sheet.pivot.blank.add | Wstaw pusty wiersz po każdym elemencie | Insert blank line after each item
        sheet.pivot.blank.remove | Usuń pusty wiersz po każdym elemencie | Remove blank line after each item
        sheet.group.pivot.styleoptions | Opcje stylu | Style options
        sheet.pivot.rowheads | Nagłówki wierszy | Row headers
        sheet.pivot.columnheads | Nagłówki kolumn | Column headers
        sheet.pivot.rowbands | Wiersze naprzemienne | Banded rows
        sheet.pivot.columnbands | Kolumny naprzemienne | Banded columns
        sheet.group.pivot.styles | Style tabeli przestawnej | PivotTable styles
        sheet.pivot.style | Style tabeli przestawnej | PivotTable styles
        sheet.pivot.style.clear | Wyczyść styl | Clear the style

        sheet.group.slicer | Fragmentator | Slicer
        sheet.slicer.caption | Podpis fragmentatora | Slicer caption
        sheet.slicer.settings | Ustawienia fragmentatora | Slicer settings
        sheet.slicer.connections | Połączenia raportu | Report connections
        sheet.slicer.connections.tip | Wybiera tabele przestawne, które ten filtr przestawia razem. | Chooses the pivot tables this filter changes together.
        sheet.group.slicer.styles | Style | Styles
        sheet.slicer.style | Style fragmentatora | Slicer styles
        sheet.group.slicer.buttons | Przyciski | Buttons
        sheet.slicer.columns | Kolumny | Columns
        sheet.slicer.height | Wysokość przycisku | Button height
        sheet.slicer.multi | Zaznaczanie wielu | Multi-select
        sheet.group.timeline | Oś czasu | Timeline
        sheet.timeline.caption | Podpis osi czasu | Timeline caption
        sheet.timeline.style | Style osi czasu | Timeline styles
        sheet.group.timeline.show | Pokazywanie | Show
        sheet.timeline.level | Jednostka czasu | Time unit
        timeline.level.years | Lata | Years
        timeline.level.quarters | Kwartały | Quarters
        timeline.level.months | Miesiące | Months
        timeline.level.days | Dni | Days
        sheet.timeline.header | Nagłówek | Header
        sheet.timeline.label | Etykieta zaznaczenia | Selection label
        sheet.timeline.scroll | Pasek przewijania | Scrollbar
        sheet.timeline.levels | Poziom czasu | Time level
        """;
}
