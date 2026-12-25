namespace BetterNotepad.Office.Wpf.Ribbon;

public static partial class RibbonTexts
{
    /// <summary>What reads the same in Word: "word.equation.fraction" is also the text of "slides.equation.fraction".</summary>
    private static readonly (string From, string To)[] Same = [("word.equation.", "slides.equation."), ("word.group.equation.", "slides.group.equation.")];

    /// <summary>key | Polish | English. The names are those of PowerPoint where it has the same thing.</summary>
    private const string Slides = """
        slides.undo | Cofnij | Undo
        slides.redo | Ponów | Redo
        slides.tab.home | Narzędzia główne | Home
        slides.tab.insert | Wstawianie | Insert
        slides.tab.design | Projektowanie | Design
        slides.tab.transitions | Przejścia | Transitions
        slides.tab.animations | Animacje | Animations
        slides.tab.show | Pokaz slajdów | Slide Show
        slides.tab.review | Recenzja | Review
        slides.tab.view | Widok | View
        slides.tab.master | Wzorzec slajdów | Slide Master
        slides.tab.shape | Format kształtu | Shape Format
        slides.tab.picture | Format obrazu | Picture Format
        slides.tab.table | Tabela | Table
        slides.tab.chart | Wykres | Chart
        slides.tab.equation | Równanie | Equation
        slides.tab.media | Multimedia | Media

        # home: clipboard, slides
        slides.group.clipboard | Schowek | Clipboard
        slides.group.slides | Slajdy | Slides
        slides.group.font | Czcionka | Font
        slides.group.paragraph | Akapit | Paragraph
        slides.group.drawing | Rysowanie | Drawing
        slides.group.editing | Edytowanie | Editing
        slides.group.export | Wydruk | Print
        slides.paste | Wklej | Paste
        slides.paste.tip | Wkleja zawartość schowka; slajdy i obiekty zachowują swój wygląd. Strzałka: inne sposoby wklejania. | Pastes the clipboard; slides and objects keep their look. Arrow: other ways to paste.
        slides.paste.theme | Użyj motywu docelowego | Use destination theme
        slides.paste.keep | Zachowaj formatowanie źródłowe | Keep source formatting
        slides.paste.picture | Obraz | Picture
        slides.paste.text | Zachowaj tylko tekst | Keep text only
        slides.cut | Wytnij | Cut
        slides.copy | Kopiuj | Copy
        slides.duplicate | Duplikuj | Duplicate
        slides.painter | Malarz formatów | Format painter
        slides.painter.tip | Przenosi wygląd zaznaczenia na inny tekst lub obiekt. Dwukrotne kliknięcie: wiele razy, aż do Esc. | Carries the look of the selection to other text or another object. Double-click: as often as you like, until Esc.
        slides.new | Nowy slajd | New slide
        slides.new.tip | Dodaje slajd za bieżącym, w tym samym układzie. Strzałka: wybór układu. | Adds a slide after the current one with the same layout. Arrow: choose a layout.
        slides.slide.duplicate | Duplikuj zaznaczone slajdy | Duplicate selected slides
        slides.layout | Układ | Layout
        slides.layout.tip | Zmienia rozmieszczenie tytułu i treści na zaznaczonych slajdach. | Changes where title and content stand on the selected slides.
        slides.layout.reset | Resetuj | Reset
        slides.layout.reset.tip | Przywraca polom położenie, rozmiar i formatowanie z układu slajdu. | Gives the placeholders back the position, size and formatting of the slide's layout.
        slides.section | Sekcja | Section
        slides.section.tip | Dzieli długą prezentację na nazwane części. | Divides a long presentation into named parts.
        slides.section.add | Dodaj sekcję | Add section
        slides.section.rename | Zmień nazwę sekcji | Rename section
        slides.section.remove | Usuń sekcję | Remove section
        slides.section.remove.all | Usuń wszystkie sekcje | Remove all sections
        slides.section.collapse | Zwiń wszystkie | Collapse all
        slides.section.expand | Rozwiń wszystkie | Expand all

        # home: font
        slides.font | Czcionka | Font
        slides.font.size | Rozmiar czcionki | Font size
        slides.font.grow | Zwiększ rozmiar czcionki | Increase font size
        slides.font.shrink | Zmniejsz rozmiar czcionki | Decrease font size
        slides.font.dialog | Czcionka… | Font…
        slides.format.clear | Wyczyść formatowanie | Clear formatting
        slides.format.clear.tip | Tekst wraca do wyglądu, który daje mu układ slajdu. | The text goes back to the look the slide's layout gives it.
        slides.bold | Pogrubienie | Bold
        slides.italic | Kursywa | Italic
        slides.underline | Podkreślenie | Underline
        slides.shadow | Cień tekstu | Text shadow
        slides.strike | Przekreślenie | Strikethrough
        slides.spacing.chars | Odstępy między znakami | Character spacing
        charspace.tighter | Bardzo ciasno | Very tight
        charspace.tight | Ciasno | Tight
        charspace.normal | Normalnie | Normal
        charspace.loose | Luźno | Loose
        charspace.looser | Bardzo luźno | Very loose
        slides.case | Zmień wielkość liter | Change case
        slides.highlight | Kolor wyróżnienia tekstu | Text highlight color
        slides.font.color | Kolor czcionki | Font color

        # home: paragraph
        slides.bullets | Punktory | Bullets
        bullet.box | Kwadrat z cieniem | Shadowed square
        bullet.diamonds | Cztery romby | Four diamonds
        slides.numbering | Numeracja | Numbering
        slides.list.dialog | Punktory i numeracja… | Bullets and numbering…
        slides.outdent | Zmniejsz poziom listy | Decrease list level
        slides.indent | Zwiększ poziom listy | Increase list level
        slides.spacing | Interlinia | Line spacing
        slides.paragraph.dialog | Akapit… | Paragraph…
        slides.align.left | Wyrównaj do lewej | Align left
        slides.align.center | Wyśrodkowany | Center
        slides.align.right | Wyrównaj do prawej | Align right
        slides.align.justify | Wyjustuj | Justify
        slides.columns | Kolumny | Columns
        slides.columns.tip | Dzieli tekst w polu na kolumny. | Splits the text of a box into columns.
        slides.textbox.format | Opcje pola tekstowego… | Text box options…
        slides.direction | Kierunek tekstu | Text direction
        slides.direction.tip | Obraca tekst w polu albo ustawia litery jedna pod drugą. | Turns the text in its box or puts the letters below each other.
        textdir.horz | Poziomo | Horizontal
        textdir.vert | Obróć cały tekst o 90° | Rotate all text 90°
        textdir.vert270 | Obróć cały tekst o 270° | Rotate all text 270°
        textdir.stacked | Litery jedna pod drugą | Stacked
        slides.valign | Wyrównaj tekst | Align text
        slides.valign.tip | Wybiera, czy tekst stoi u góry, na środku czy u dołu pola. | Chooses whether the text stands at the top, middle or bottom of its box.
        slides.valign.top | Do góry | Top
        slides.valign.middle | Do środka | Middle
        slides.valign.bottom | Do dołu | Bottom
        slides.fit | Dopasuj tekst | Fit text
        slides.fit.tip | Zmniejsza tekst tak, aby zmieścił się w polu. Program nigdy nie robi tego sam podczas pisania. | Makes the text small enough for its box. The program never does this by itself while you type.
        slides.fit.all | Dopasuj na wszystkich slajdach | Fit on all slides
        slides.heading.autofit | Gdy tekst się nie mieści | When text does not fit
        autofit.text.none | Zostaw bez zmian | Leave it as it is
        autofit.text.shrink | Zmniejsz tekst | Shrink the text
        autofit.text.resize | Powiększ kształt | Enlarge the shape

        # home: drawing, editing
        slides.shape | Kształty | Shapes
        slides.arrange | Rozmieść | Arrange
        slides.arrange.tip | Kolejność, grupowanie, wyrównanie i obrót obiektów. | Order, grouping, alignment and rotation of objects.
        slides.heading.order | Uporządkuj obiekty | Order objects
        slides.heading.group | Grupuj obiekty | Group objects
        slides.heading.position | Rozmieść obiekty | Position objects
        slides.style | Szybkie style | Quick styles
        slides.style.tip | Gotowe połączenia wypełnienia, konturu i cienia w kolorach motywu. | Ready combinations of fill, outline and shadow in the colors of the theme.
        slides.find | Znajdź | Find
        slides.replace | Zamień | Replace
        slides.select | Zaznacz | Select
        slides.select.all | Zaznacz wszystko | Select all
        slides.select.objects | Zaznacz obiekty | Select objects
        slides.selection | Okienko zaznaczenia | Selection pane
        slides.selection.tip | Lista obiektów slajdu: zaznaczanie, ukrywanie i kolejność. | The objects of the slide as a list: select, hide, reorder.

        # printing and files
        slides.export | Drukuj i zapisz | Print and save
        slides.export.tip | Druk slajdów, materiałów i notatek; zapis do PDF i obrazów. | Prints slides, handouts and notes; saves as PDF and pictures.
        slides.heading.print | Drukuj | Print
        slides.heading.export | Zapisz kopię | Save a copy
        print.slides | Slajdy na całą stronę | Full page slides
        print.handouts | Materiały informacyjne | Handouts
        print.notes | Strony notatek | Notes pages
        print.outline | Konspekt | Outline
        handout.handout1 | 1 slajd | 1 slide
        handout.handout2 | 2 slajdy | 2 slides
        handout.handout3 | 3 slajdy | 3 slides
        handout.handout4 | 4 slajdy | 4 slides
        handout.handout6 | 6 slajdów | 6 slides
        handout.handout9 | 9 slajdów | 9 slides
        slides.export.pdf | Dokument PDF… | PDF document…
        slides.export.png | Ten slajd jako obraz PNG… | This slide as a PNG picture…
        slides.export.png.all | Wszystkie slajdy jako obrazy PNG… | All slides as PNG pictures…

        # insert
        slides.group.tables | Tabele | Tables
        slides.group.images | Obrazy | Images
        slides.group.illustrations | Ilustracje | Illustrations
        slides.group.links | Linki | Links
        slides.group.comments | Komentarze | Comments
        slides.group.text | Tekst | Text
        slides.group.symbols | Symbole | Symbols
        slides.group.media | Multimedia | Media
        slides.table | Tabela | Table
        slides.table.dialog | Wstaw tabelę… | Insert table…
        slides.picture | Obrazy | Pictures
        slides.picture.tip | Wstawia obraz z pliku: cały i w swoich proporcjach. | Inserts a picture from a file: whole and in its own proportions.
        picture.file | Z pliku… | From a file…
        slides.picture.paste | Ze schowka | From the clipboard
        slides.chart | Wykres | Chart
        slides.link | Link | Link
        slides.link.tip | Prowadzi do strony internetowej albo do innego slajdu. | Leads to a web page or to another slide.
        slides.comment.new | Nowy komentarz | New comment
        slides.textbox | Pole tekstowe | Text box
        slides.textbox.tip | Kliknij slajd albo przeciągnij po nim, a potem pisz. | Click the slide or drag across it, then type.
        slides.headerfooter | Nagłówek i stopka | Header and footer
        slides.headerfooter.tip | Data, numer i tekst stopki na slajdach, notatkach i materiałach. | Date, number and footer text on slides, notes and handouts.
        slides.wordart | WordArt | WordArt
        slides.wordart.tip | Wstawia pole z ozdobnym tekstem. | Inserts a box with decorative text.
        slides.date | Data i godzina | Date and time
        slides.number | Numer slajdu | Slide number
        slides.number.show | Numery na wszystkich slajdach | Numbers on all slides
        slides.number.skiptitle | Slajd tytułowy bez numeru, następny ma 1 | Title slide without number, next one is 1
        slides.number.insert | Wstaw numer w tekście | Insert the number into the text
        slides.number.first | Numeruj od… | Start numbering at…
        slides.equation | Równanie | Equation
        equation.insert | Wstaw nowe równanie | Insert new equation
        slides.symbol | Symbol | Symbol
        slides.video | Wideo | Video
        slides.video.tip | Wstawia film z pliku; film zawsze zostaje w prezentacji. | Inserts a video from a file; it always stays inside the presentation.
        slides.audio | Dźwięk | Audio
        slides.audio.tip | Wstawia dźwięk z pliku; dźwięk zawsze zostaje w prezentacji. | Inserts a sound from a file; it always stays inside the presentation.

        # design
        slides.group.themes | Motywy | Themes
        slides.group.variants | Warianty | Variants
        slides.group.customize | Dostosowywanie | Customize
        slides.theme | Motywy | Themes
        slides.theme.file | Motyw z pliku… | Theme from a file…
        slides.theme.file.tip | Bierze kolory, czcionki i tła z motywu (.thmx), szablonu albo innej prezentacji. | Takes colors, fonts and fills from a theme (.thmx), a template or another presentation.
        slides.variant | Warianty | Variants
        slides.colors | Kolory | Colors
        slides.colors.tip | Zmienia zestaw kolorów w całej prezentacji. | Changes the set of colors of the whole presentation.
        slides.themefonts | Czcionki | Fonts
        slides.themefonts.tip | Zmienia czcionkę nagłówków i tekstu w całej prezentacji. | Changes the heading and body font of the whole presentation.
        slides.background | Style tła | Background styles
        background | Styl | Style
        slides.background.hide | Ukryj grafikę tła | Hide background graphics
        slides.background.reset | Resetuj tło slajdu | Reset slide background
        slides.background.dialog | Formatuj tło | Format background
        slides.size | Rozmiar slajdu | Slide size
        slides.size.dialog | Niestandardowy rozmiar slajdu… | Custom slide size…
        slidesize.4:3 | Standardowy (4:3) | Standard (4:3)
        slidesize.16:9 | Panoramiczny (16:9) | Widescreen (16:9)

        # transitions
        slides.group.preview | Podgląd | Preview
        slides.group.transition | Przejście do tego slajdu | Transition to this slide
        slides.group.timing | Chronometraż | Timing
        slides.transition.preview | Podgląd | Preview
        slides.transition | Przejścia | Transitions
        slides.transition.options | Opcje efektu | Effect options
        slides.transition.duration | Czas trwania | Duration
        slides.transition.all | Zastosuj do wszystkich | Apply to all
        slides.transition.all.tip | Daje wszystkim slajdom przejście i czasy tego slajdu. | Gives all slides the transition and times of this one.
        slides.caption.advance | Przełącz slajd | Advance slide
        slides.advance.click | Przy kliknięciu myszą | On mouse click
        slides.advance.after | Po | After
        slides.advance.after.tip | Slajd zmieni się sam po tym czasie. Zero wyłącza. | The slide changes by itself after this time. Zero turns it off.
        transition.heading.subtle | Subtelne | Subtle
        transition.heading.exciting | Wyraziste | Exciting
        transition.none | Brak | None
        transition.fade | Zanikanie | Fade
        transition.push | Wypychanie | Push
        transition.wipe | Ścieranie | Wipe
        transition.split | Podział | Split
        transition.reveal | Odsłanianie | Reveal
        transition.cut | Wycinanie | Cut
        transition.randomBars | Losowe pasy | Random bars
        transition.shape | Kształt | Shape
        transition.uncover | Odkrywanie | Uncover
        transition.cover | Zakrywanie | Cover
        transition.flash | Mignięcie | Flash
        transition.dissolve | Rozpraszanie | Dissolve
        transition.checkerboard | Szachownica | Checkerboard
        transition.blinds | Żaluzja | Blinds
        transition.clock | Zegar | Clock
        transition.comb | Zazębianie | Comb
        transition.zoom | Powiększenie | Zoom
        transition.random | Losowe | Random

        # animations
        slides.group.animation | Animacja | Animation
        slides.group.animation.more | Animacja zaawansowana | Advanced animation
        slides.anim.preview | Podgląd | Preview
        slides.anim.preview.auto | Autopodgląd | AutoPreview
        slides.anim | Style animacji | Animation styles
        slides.anim.options | Opcje efektu | Effect options
        slides.anim.more | Dodaj animację | Add animation
        slides.anim.more.tip | Dodaje obiektowi kolejną animację, a dotychczasowe zostają. | Gives the object one more animation and keeps those it has.
        slides.anim.pane | Okienko animacji | Animation pane
        slides.anim.painter | Malarz animacji | Animation painter
        slides.anim.painter.tip | Przenosi animacje zaznaczonego obiektu na inny. | Carries the animations of the selected object to another one.
        slides.anim.start | Rozpocznij | Start
        animstart.click | Przy kliknięciu | On click
        animstart.with | Z poprzednim | With previous
        animstart.after | Po poprzednim | After previous
        slides.anim.duration | Czas trwania | Duration
        slides.anim.delay | Opóźnienie | Delay
        slides.caption.order | Zmień kolejność animacji | Reorder animation
        slides.anim.earlier | Przesuń do tyłu | Move earlier
        slides.anim.later | Przesuń do przodu | Move later
        anim.heading.none | Brak | None
        anim.heading.in | Wejście | Entrance
        anim.heading.emph | Wyróżnienie | Emphasis
        anim.heading.out | Wyjście | Exit
        anim.none | Brak | None
        anim.in.appear | Pojawienie się | Appear
        anim.in.fade | Zanikanie | Fade
        anim.in.fly | Przylot | Fly in
        anim.in.float | Przypłynięcie | Float in
        anim.in.split | Podział | Split
        anim.in.wipe | Ścieranie | Wipe
        anim.in.shape | Kształt | Shape
        anim.in.wheel | Koło | Wheel
        anim.in.randomBars | Losowe pasy | Random bars
        anim.in.turn | Wzrost i obrót | Grow and turn
        anim.in.zoom | Powiększenie | Zoom
        anim.in.swivel | Kręcenie | Swivel
        anim.in.bounce | Podskok | Bounce
        anim.emph.pulse | Impuls | Pulse
        anim.emph.teeter | Huśtawka | Teeter
        anim.emph.spin | Obrót | Spin
        anim.emph.size | Skalowanie | Grow/shrink
        anim.emph.desaturate | Odbarwienie | Desaturate
        anim.emph.darken | Ściemnianie | Darken
        anim.emph.lighten | Rozjaśnienie | Lighten
        anim.emph.transparency | Przezroczystość | Transparency
        anim.emph.fillColor | Wypełnienie | Fill color
        anim.emph.lineColor | Kolor linii | Line color
        anim.emph.fontColor | Kolor czcionki | Font color
        anim.out.appear | Znikanie | Disappear
        anim.out.fade | Zanikanie | Fade
        anim.out.fly | Wylot | Fly out
        anim.out.float | Odpłynięcie | Float out
        anim.out.split | Podział | Split
        anim.out.wipe | Ścieranie | Wipe
        anim.out.shape | Kształt | Shape
        anim.out.wheel | Koło | Wheel
        anim.out.randomBars | Losowe pasy | Random bars
        anim.out.turn | Zanik i obrót | Shrink and turn
        anim.out.zoom | Powiększenie | Zoom
        anim.out.swivel | Kręcenie | Swivel
        anim.out.bounce | Podskok | Bounce
        anim.option.clockwise | W prawo | Clockwise
        anim.option.counterclockwise | W lewo | Counterclockwise
        sequence.heading | Sekwencja tekstu | Text sequence
        sequence.one | Jako jeden obiekt | As one object
        sequence.all | Wszystkie jednocześnie | All at once
        sequence.paragraph | Według akapitu | By paragraph
        option.smooth | Płynnie | Smoothly
        option.black | Przez kolor czarny | Through black
        option.direct | Wprost | Directly
        option.left | Od lewej | From left
        option.right | Od prawej | From right
        option.top | Od góry | From top
        option.bottom | Od dołu | From bottom
        option.topLeft | Od lewego górnego rogu | From top left
        option.topRight | Od prawego górnego rogu | From top right
        option.bottomLeft | Od lewego dolnego rogu | From bottom left
        option.bottomRight | Od prawego dolnego rogu | From bottom right
        option.to.left | W lewo | To left
        option.to.right | W prawo | To right
        option.to.top | Do góry | To top
        option.to.bottom | Do dołu | To bottom
        option.to.topLeft | Do lewego górnego rogu | To top left
        option.to.topRight | Do prawego górnego rogu | To top right
        option.to.bottomLeft | Do lewego dolnego rogu | To bottom left
        option.to.bottomRight | Do prawego dolnego rogu | To bottom right
        option.black.left | Przez czerń, od lewej | Through black from left
        option.black.right | Przez czerń, od prawej | Through black from right
        option.up | W górę | Float up
        option.down | W dół | Float down
        option.vertical | Pionowo | Vertical
        option.horizontal | Poziomo | Horizontal
        option.vertical.out | Pionowo na zewnątrz | Vertical out
        option.vertical.in | Pionowo do środka | Vertical in
        option.horizontal.out | Poziomo na zewnątrz | Horizontal out
        option.horizontal.in | Poziomo do środka | Horizontal in
        option.in | Do środka | In
        option.out | Na zewnątrz | Out
        option.circle | Koło | Circle
        option.box | Prostokąt | Box
        option.diamond | Romb | Diamond
        option.plus | Plus | Plus
        option.clockwise | W prawo | Clockwise
        option.counterclockwise | W lewo | Counterclockwise
        option.wedge | Klin | Wedge
        option.spokes1 | 1 szprycha | 1 spoke
        option.spokes2 | 2 szprychy | 2 spokes
        option.spokes3 | 3 szprychy | 3 spokes
        option.spokes4 | 4 szprychy | 4 spokes
        option.spokes8 | 8 szprych | 8 spokes
        option.object | Środek obiektu | Object center
        option.slide | Środek slajdu | Slide center
        option.quarter | Ćwierć obrotu | Quarter spin
        option.half | Pół obrotu | Half spin
        option.full | Pełny obrót | Full spin
        option.twice | Dwa obroty | Two spins
        option.25 | 25% | 25%
        option.50 | 50% | 50%
        option.75 | 75% | 75%
        option.100 | 100% | 100%
        option.150 | 150% | 150%
        option.400 | 400% | 400%

        # slide show
        slides.group.start | Rozpoczynanie pokazu slajdów | Start slide show
        slides.group.setup | Przygotowywanie | Set up
        slides.group.monitors | Monitory | Monitors
        slides.show.start | Od początku | From beginning
        slides.show.current | Od bieżącego slajdu | From current slide
        slides.slide.hide | Ukryj slajd | Hide slide
        slides.slide.hide.tip | Slajd zostaje w pliku, ale pokaz go pomija. | The slide stays in the file but the show skips it.
        slides.show.check | Sprawdź multimedia | Check media
        slides.show.check.tip | Pokazuje przed pokazem, które filmy i dźwięki się nie odtworzą. | Tells you before the show which videos and sounds will not play.
        slides.show.setup | Przygotuj pokaz slajdów… | Set up slide show…
        slides.show.setup.tip | Rodzaj pokazu, zakres slajdów, pętla, kolor pióra. | Show type, range of slides, loop, pen color.
        slides.show.timings | Użyj chronometrażu | Use timings
        slides.show.timings.tip | Slajdy z ustawionym czasem zmieniają się same. | Slides with a time set change by themselves.
        slides.show.loop | W pętli do naciśnięcia Esc | Loop until Esc
        slides.show.screen | Ekran publiczności | Audience's screen
        slides.show.screen.tip | Na tym ekranie pojawią się slajdy. Program zapamięta wybór. | The slides appear on this screen. The choice is remembered.
        slides.show.presenter | Użyj widoku prezentera | Use presenter view
        slides.show.presenter.tip | Na drugim ekranie widzisz notatki, następny slajd i zegar. | On the other screen you see your notes, the next slide and a clock.

        # review
        slides.group.proofing | Sprawdzanie | Proofing
        slides.group.presentation | Prezentacja | Presentation
        slides.spelling | Pisownia | Spelling
        slides.language | Język | Language
        slides.language.tip | Jeden język sprawdzania pisowni dla całej prezentacji, także dla wklejanego tekstu. | One spelling language for the whole presentation, for pasted text as well.
        slides.language.all | Cała prezentacja | Whole presentation
        slides.language.selection | Tylko zaznaczony tekst | Selected text only
        slides.fonts | Czcionki prezentacji | Presentation fonts
        slides.fonts.tip | Pokazuje brakujące i rzadkie czcionki; zamienia je w całej prezentacji. | Lists missing and uncommon fonts and replaces them in the whole presentation.
        slides.filesize | Rozmiar pliku | File size
        slides.filesize.tip | Pokazuje największe obrazy i proponuje ich zmniejszenie. | Shows the biggest pictures and offers to shrink them.
        slides.comment.delete | Usuń | Delete
        slides.comment.delete.slide | Usuń komentarze na tym slajdzie | Delete comments on this slide
        slides.comment.delete.all | Usuń wszystkie komentarze | Delete all comments
        slides.comment.prev | Poprzedni | Previous
        slides.comment.next | Następny | Next
        slides.comment.show | Pokaż komentarze | Show comments

        # view
        slides.group.views | Widoki prezentacji | Presentation views
        slides.group.masters | Widoki wzorców | Master views
        slides.group.show | Pokazywanie | Show
        slides.group.zoom | Powiększenie | Zoom
        slides.view.normal | Normalny | Normal
        slides.view.sorter | Sortowanie slajdów | Slide sorter
        slides.view.sorter.tip | Miniatury wszystkich slajdów: łatwo zmienić ich kolejność. | Thumbnails of all slides, easy to put in another order.
        slides.view.master | Wzorzec slajdów | Slide master
        slides.view.master.tip | Zmienia wygląd wszystkich slajdów naraz: czcionki, tło, logo. | Changes the look of all slides at once: fonts, background, logo.
        slides.view.ruler | Linijka | Ruler
        slides.view.grid | Linie siatki | Gridlines
        slides.view.guides | Prowadnice | Guides
        slides.view.snap | Przyciąganie | Snapping
        slides.view.snap.tip | Obiekty przyciągają się do siebie nawzajem i do środka slajdu. Alt podczas przeciągania wyłącza to na chwilę. | Objects snap to each other and to the middle of the slide. Alt while dragging turns it off for the moment.
        slides.view.smalltext | Oznaczaj za mały tekst | Mark too small text
        slides.view.smalltext.tip | Dyskretny znak przy tekście, którego ostatnie rzędy nie przeczytają. | A quiet mark at text the back rows cannot read.
        slides.view.notes | Notatki | Notes
        slides.grid.dialog | Ustawienia siatki… | Grid settings…
        slides.zoom | Powiększ | Zoom
        slides.zoom.fit | Dopasuj do okna | Fit to window

        # slide master
        slides.group.master.edit | Edytowanie wzorca | Edit master
        slides.group.master.layout | Układ wzorca | Master layout
        slides.group.master.theme | Edytowanie motywu | Edit theme
        slides.group.background | Tło | Background
        slides.group.master.close | Zamykanie | Close
        slides.master.layout.add | Wstaw układ | Insert layout
        slides.master.delete | Usuń | Delete
        slides.master.rename | Zmień nazwę | Rename
        slides.master.placeholder | Wstaw symbol zastępczy | Insert placeholder
        slides.master.placeholder.tip | Dodaje do układu pole, które slajd wypełni treścią. | Adds a box to the layout that a slide fills with content.
        placeholder.content | Zawartość | Content
        placeholder.text | Tekst | Text
        placeholder.picture | Obraz | Picture
        placeholder.chart | Wykres | Chart
        placeholder.table | Tabela | Table
        placeholder.media | Multimedia | Media
        slides.master.title | Tytuł | Title
        slides.master.footers | Stopki | Footers
        slides.master.theme | Motywy | Themes
        slides.master.close | Zamknij widok wzorca | Close master view

        # shape
        slides.group.shape.insert | Wstawianie kształtów | Insert shapes
        slides.group.shape.styles | Style kształtów | Shape styles
        slides.group.wordart | Style WordArt | WordArt styles
        slides.group.alt | Opis | Description
        slides.group.arrange | Rozmieszczanie | Arrange
        slides.group.object.size | Rozmiar | Size
        slides.group.object.look | Wygląd | Look
        slides.shape.edit | Zmień kształt | Change shape
        slides.shape.edit.tip | Zmienia kształt; tekst, kolory i rozmiar zostają. | Changes the shape; text, colors and size stay.
        slides.shape.style | Style kształtów | Shape styles
        shapestyle.1 | Kolorowy kontur | Colored outline
        shapestyle.2 | Kolorowe wypełnienie | Colored fill
        shapestyle.3 | Jasny kontur, kolorowe wypełnienie | Light outline, colored fill
        shapestyle.4 | Subtelny efekt | Subtle effect
        shapestyle.5 | Umiarkowany efekt | Moderate effect
        shapestyle.6 | Intensywny efekt | Intense effect
        slides.object.fill | Wypełnienie | Fill
        color.nofill | Brak wypełnienia | No fill
        slides.object.fill.picture | Obraz… | Picture…
        slides.object.fill.gradients | Gradient | Gradient
        slides.object.fill.patterns | Deseń | Pattern
        gradient.heading.light | Jasne odmiany | Light variations
        gradient.heading.dark | Ciemne odmiany | Dark variations
        gradient.down | Z góry na dół | Top to bottom
        gradient.right | Z lewej do prawej | Left to right
        gradient.corner | Od rogu | From the corner
        gradient.center | Od środka | From the center
        pattern | Deseń | Pattern
        slides.object.outline | Kontur | Outline
        outline.ends | Strzałki | Arrows
        ends.none | Bez strzałek | No arrows
        ends.end | Strzałka na końcu | Arrow at the end
        ends.start | Strzałka na początku | Arrow at the start
        ends.both | Strzałki na obu końcach | Arrows at both ends
        ends.stealth | Ostra strzałka | Sharp arrow
        ends.open | Otwarta strzałka | Open arrow
        ends.oval | Kółka na końcach | Dots at the ends
        ends.diamond | Romby na końcach | Diamonds at the ends
        slides.object.effects | Efekty | Effects
        effect.shadow | Cień | Shadow
        effect.reflection | Odbicie | Reflection
        effect.glow | Poświata | Glow
        effect.soft | Wygładzone krawędzie | Soft edges
        effect.none.shadow | Brak cienia | No shadow
        effect.none.reflection | Brak odbicia | No reflection
        effect.none.glow | Brak poświaty | No glow
        effect.none.soft | Bez wygładzania | No soft edges
        shadow.bottomRight | W prawo i w dół | Bottom right
        shadow.bottom | W dół | Bottom
        shadow.bottomLeft | W lewo i w dół | Bottom left
        shadow.right | W prawo | Right
        shadow.center | Dookoła | All round
        shadow.left | W lewo | Left
        shadow.topRight | W prawo i w górę | Top right
        shadow.top | W górę | Top
        shadow.topLeft | W lewo i w górę | Top left
        reflection.tight | Krótkie odbicie | Short reflection
        reflection.half | Połowa odbicia | Half reflection
        reflection.full | Pełne odbicie | Full reflection
        soft.1 | 1 pkt | 1 pt
        soft.2.5 | 2,5 pkt | 2.5 pt
        soft.5 | 5 pkt | 5 pt
        soft.10 | 10 pkt | 10 pt
        soft.25 | 25 pkt | 25 pt
        soft.50 | 50 pkt | 50 pt
        slides.wordart.styles | Style WordArt | WordArt styles
        slides.wordart.clear | Wyczyść tekst WordArt | Clear WordArt
        wordart.solid | Wypełnienie z cieniem | Fill with shadow
        wordart.outline | Białe z konturem | White with outline
        wordart.gradient | Gradient | Gradient
        wordart.classic | WordArt | WordArt
        wordart.heading.theme | Kolory motywu | Theme colors
        wordart.heading.classic | Klasyczne style WordArt | Classic WordArt styles
        slides.wordart.fill | Wypełnienie tekstu | Text fill
        slides.wordart.outline | Kontury tekstu | Text outline
        slides.wordart.effects | Efekty tekstowe | Text effects
        slides.object.alt | Tekst alternatywny | Alt text
        slides.object.alt.tip | Opis dla osób, które korzystają z czytnika ekranu. | A description for people who use a screen reader.

        # arrange, size
        slides.object.front | Przesuń do przodu | Bring forward
        slides.object.front.all | Przesuń na wierzch | Bring to front
        slides.object.back | Przesuń do tyłu | Send backward
        slides.object.back.all | Przesuń na spód | Send to back
        slides.object.align | Wyrównaj | Align
        objalign.left | Wyrównaj do lewej | Align left
        objalign.center | Wyrównaj do środka w poziomie | Align center
        objalign.right | Wyrównaj do prawej | Align right
        objalign.top | Wyrównaj do góry | Align top
        objalign.middle | Wyrównaj do środka w pionie | Align middle
        objalign.bottom | Wyrównaj do dołu | Align bottom
        distribute.h | Rozłóż w poziomie | Distribute horizontally
        distribute.v | Rozłóż w pionie | Distribute vertically
        alignto.slide | Wyrównaj względem slajdu | Align to slide
        alignto.selection | Wyrównaj zaznaczone obiekty | Align selected objects
        slides.object.group | Grupuj | Group
        slides.object.group.make | Grupuj | Group
        slides.object.group.split | Rozgrupuj | Ungroup
        slides.object.group.again | Grupuj ponownie | Regroup
        slides.object.rotate | Obróć | Rotate
        slides.object.rotate.right | Obróć w prawo o 90° | Rotate right 90°
        slides.object.rotate.left | Obróć w lewo o 90° | Rotate left 90°
        slides.object.flip.v | Przerzuć w pionie | Flip vertical
        slides.object.flip.h | Przerzuć w poziomie | Flip horizontal
        slides.object.format | Rozmiar i położenie… | Size and position…
        slides.object.height | Wysokość | Height
        slides.object.width | Szerokość | Width
        slides.object.lock | Zachowaj proporcje | Keep proportions

        # picture
        slides.group.picture.adjust | Dopasowywanie | Adjust
        slides.group.picture.styles | Style obrazu | Picture styles
        slides.picture.edit | Edytuj obraz | Edit picture
        slides.picture.edit.tip | Otwiera edytor obrazów: strzałki, tekst, rozmycie, kadrowanie. | Opens the picture editor: arrows, text, blur, crop.
        slides.picture.corrections | Korekcje | Corrections
        slides.picture.brightness | Jasność | Brightness
        slides.picture.contrast | Kontrast | Contrast
        brightness.-40 | Jasność −40% | Brightness −40%
        brightness.-20 | Jasność −20% | Brightness −20%
        brightness.0 | Jasność bez zmian | Brightness unchanged
        brightness.20 | Jasność +20% | Brightness +20%
        brightness.40 | Jasność +40% | Brightness +40%
        contrast.-40 | Kontrast −40% | Contrast −40%
        contrast.-20 | Kontrast −20% | Contrast −20%
        contrast.0 | Kontrast bez zmian | Contrast unchanged
        contrast.20 | Kontrast +20% | Contrast +20%
        contrast.40 | Kontrast +40% | Contrast +40%
        slides.picture.color | Kolor | Color
        recolor.none | Bez zmian | No recolor
        recolor.grayscale | Skala szarości | Grayscale
        recolor.washout | Znak wodny | Washout
        recolor.blackwhite | Czarno-białe | Black and white
        slides.picture.opacity | Przezroczystość | Transparency
        opacity.0 | 0% | 0%
        opacity.15 | 15% | 15%
        opacity.30 | 30% | 30%
        opacity.50 | 50% | 50%
        opacity.65 | 65% | 65%
        opacity.80 | 80% | 80%
        slides.picture.replace | Zmień obraz | Change picture
        slides.picture.replace.tip | Wstawia inny obraz w to samo miejsce, z tymi samymi efektami. | Puts another picture in the same place with the same effects.
        slides.picture.replace.paste | Ze schowka | From the clipboard
        slides.picture.compress | Kompresuj obrazy | Compress pictures
        slides.picture.compress.tip | Zmniejsza plik: usuwa przycięte części i zbędne piksele. Najpierw pokazuje, ile to da. | Makes the file smaller by removing cropped parts and spare pixels. Shows the gain first.
        slides.picture.reset | Resetuj obraz | Reset picture
        slides.picture.style | Style obrazów | Picture styles
        slides.picture.style.clear | Bez stylu | No style
        picturestyle.frame.white | Biała ramka z cieniem | White frame with shadow
        picturestyle.frame.black | Gruba czarna ramka | Thick black frame
        picturestyle.frame.thin | Cienka ramka | Thin frame
        picturestyle.shadow | Prostokąt z cieniem | Rectangle with shadow
        picturestyle.rounded | Zaokrąglone rogi | Rounded corners
        picturestyle.rounded.reflection | Zaokrąglone rogi z odbiciem | Rounded corners with reflection
        picturestyle.snip | Ścięte rogi, biała ramka | Snipped corners, white frame
        picturestyle.round2 | Dwa zaokrąglone rogi, biała ramka | Two round corners, white frame
        picturestyle.oval | Owal | Oval
        picturestyle.oval.black | Owal z czarną ramką | Oval with black frame
        picturestyle.soft | Prostokąt z miękką krawędzią | Rectangle with soft edges
        picturestyle.oval.soft | Owal z miękką krawędzią | Oval with soft edges
        slides.picture.crop | Przytnij | Crop
        slides.picture.crop.shape | Przytnij do kształtu | Crop to shape
        slides.picture.crop.ratio | Współczynnik proporcji | Aspect ratio
        slides.picture.crop.fill | Wypełnij | Fill
        slides.picture.crop.fit | Dopasuj | Fit
        cropratio.1:1 | Kwadrat 1:1 | Square 1:1
        cropratio.4:3 | Poziomo 4:3 | Landscape 4:3
        cropratio.3:2 | Poziomo 3:2 | Landscape 3:2
        cropratio.16:9 | Poziomo 16:9 | Landscape 16:9
        cropratio.3:4 | Pionowo 3:4 | Portrait 3:4
        cropratio.2:3 | Pionowo 2:3 | Portrait 2:3
        cropratio.9:16 | Pionowo 9:16 | Portrait 9:16

        # table
        slides.group.table.options | Opcje stylu tabeli | Table style options
        slides.group.table.styles | Style tabeli | Table styles
        slides.group.table.rows | Wiersze i kolumny | Rows and columns
        slides.group.table.merge | Scalanie | Merge
        slides.group.table.size | Rozmiar komórki | Cell size
        slides.group.table.align | Wyrównanie | Alignment
        slides.table.header | Wiersz nagłówka | Header row
        slides.table.total | Wiersz sumy | Total row
        slides.table.banded | Wiersze naprzemienne | Banded rows
        slides.table.first | Pierwsza kolumna | First column
        slides.table.last | Ostatnia kolumna | Last column
        slides.table.bandedcols | Kolumny naprzemienne | Banded columns
        slides.table.style | Style tabeli | Table styles
        slides.table.style.clear | Wyczyść tabelę | Clear table
        slidetable.heading.themed | Najlepsze dopasowanie do motywu | Best match for the theme
        slidetable.heading.light | Jasne | Light
        slidetable.heading.medium | Pośrednie | Medium
        slidetable.heading.dark | Ciemne | Dark
        slidetable.none | Bez stylu, bez siatki | No style, no grid
        slidetable.grid | Bez stylu, siatka tabeli | No style, table grid
        slidetable.themed1 | Styl z motywem 1 | Themed style 1
        slidetable.themed2 | Styl z motywem 2 | Themed style 2
        slidetable.light1 | Styl jasny 1 | Light style 1
        slidetable.light2 | Styl jasny 2 | Light style 2
        slidetable.light3 | Styl jasny 3 | Light style 3
        slidetable.medium1 | Styl pośredni 1 | Medium style 1
        slidetable.medium2 | Styl pośredni 2 | Medium style 2
        slidetable.medium3 | Styl pośredni 3 | Medium style 3
        slidetable.medium4 | Styl pośredni 4 | Medium style 4
        slidetable.dark1 | Styl ciemny 1 | Dark style 1
        slidetable.dark2 | Styl ciemny 2 | Dark style 2
        slides.table.shading | Cieniowanie | Shading
        slides.table.borders | Obramowania | Borders
        slides.table.delete | Usuń | Delete
        slides.table.delete.columns | Usuń kolumny | Delete columns
        slides.table.delete.rows | Usuń wiersze | Delete rows
        slides.table.delete.table | Usuń tabelę | Delete table
        slides.table.row.above | Wstaw powyżej | Insert above
        slides.table.row.below | Wstaw poniżej | Insert below
        slides.table.col.left | Wstaw z lewej | Insert left
        slides.table.col.right | Wstaw z prawej | Insert right
        slides.table.merge | Scal komórki | Merge cells
        slides.table.split | Podziel komórki | Split cells
        slides.table.height | Wysokość | Height
        slides.table.width | Szerokość | Width
        slides.table.distribute.rows | Rozłóż wiersze | Distribute rows
        slides.table.distribute.cols | Rozłóż kolumny | Distribute columns
        slides.table.margins | Marginesy komórki | Cell margins
        cellmargin.normal | Normalne | Normal
        cellmargin.none | Brak | None
        cellmargin.narrow | Wąskie | Narrow
        cellmargin.wide | Szerokie | Wide

        # chart
        slides.group.chart.type | Typ | Type
        slides.group.chart.data | Dane | Data
        slides.group.chart.parts | Elementy wykresu | Chart elements
        slides.chart.type | Zmień typ wykresu | Change chart type
        slides.chart.data | Edytuj dane | Edit data
        slides.chart.switch | Przełącz wiersz/kolumnę | Switch row/column
        slides.chart.switch.tip | Zamienia dane obu osi: to, co było na osi X, przechodzi na oś Y i odwrotnie. | Swaps the data of both axes: what was on the X axis goes to the Y axis and the other way round.
        slides.chart.title | Tytuł wykresu | Chart title
        slides.chart.legend | Legenda | Legend
        slides.chart.labels | Etykiety danych | Data labels
        slides.chart.grid | Linie siatki | Gridlines
        slides.chart.axes | Osie | Axes

        # media
        slides.group.media.options | Opcje odtwarzania | Playback options
        slides.media.play | Odtwórz | Play
        slides.media.volume | Głośność | Volume
        volume.low | Niska | Low
        volume.medium | Średnia | Medium
        volume.high | Wysoka | High
        volume.mute | Wycisz | Mute
        slides.media.start | Rozpocznij | Start
        mediastart.sequence | W kolejności kliknięć | In click sequence
        mediastart.auto | Automatycznie | Automatically
        mediastart.click | Po kliknięciu obiektu | When clicked on
        slides.media.loop | W pętli do zatrzymania | Loop until stopped
        slides.media.across | Odtwórz na wielu slajdach | Play across slides
        slides.media.fullscreen | Odtwórz na pełnym ekranie | Play full screen
        slides.media.hide | Ukryj podczas pokazu | Hide during show

        # color sets, under the names Office gives them
        colorset.office | Pakiet Office | Office
        colorset.office2013 | Office 2013–2022 | Office 2013–2022
        colorset.grayscale | Skala szarości | Grayscale
        colorset.bluewarm | Niebieski ciepły | Blue warm
        colorset.blue | Niebieski | Blue
        colorset.blue2 | Niebieski II | Blue II
        colorset.bluegreen | Niebieskozielony | Blue green
        colorset.green | Zielony | Green
        colorset.greenyellow | Zielonożółty | Green yellow
        colorset.yellow | Żółty | Yellow
        colorset.yelloworange | Żółtopomarańczowy | Yellow orange
        colorset.orange | Pomarańczowy | Orange
        colorset.orangered | Pomarańczowoczerwony | Orange red
        colorset.red | Czerwony | Red
        colorset.redviolet | Czerwonofioletowy | Red violet
        colorset.violet | Fioletowy | Violet
        colorset.violet2 | Fioletowy II | Violet II

        # shapes the other programs do not offer
        shape.group.rectangles | Prostokąty | Rectangles
        shape.group.blockarrows | Strzałki blokowe | Block arrows
        shape.group.equation | Kształty równań | Equation shapes
        shape.group.flowchart | Schemat blokowy | Flowchart
        shape.group.stars | Gwiazdy i transparenty | Stars and banners
        shape.group.callouts | Objaśnienia | Callouts
        shape.group.more | Inne kształty | More shapes
        shape.group.actions | Przyciski akcji | Action buttons
        shape.textBox | Pole tekstowe | Text box
        shape.lineArrow | Linia ze strzałką | Line with arrow
        shape.lineArrows | Linia z dwiema strzałkami | Line with two arrows
        shape.elbow | Łącznik łamany | Elbow connector
        shape.elbowArrow | Łącznik łamany ze strzałką | Elbow connector with arrow
        shape.elbowArrows | Łącznik łamany z dwiema strzałkami | Elbow connector with two arrows
        shape.curve | Łącznik zakrzywiony | Curved connector
        shape.curveArrow | Łącznik zakrzywiony ze strzałką | Curved connector with arrow
        shape.curveArrows | Łącznik zakrzywiony z dwiema strzałkami | Curved connector with two arrows
        shape.snip1Rect | Prostokąt z jednym ściętym rogiem | Rectangle with one snipped corner
        shape.snip2SameRect | Prostokąt ze ściętymi górnymi rogami | Rectangle with snipped top corners
        shape.snip2DiagRect | Prostokąt ze ściętymi rogami po przekątnej | Rectangle with snipped diagonal corners
        shape.snipRoundRect | Prostokąt z rogiem ściętym i zaokrąglonym | Rectangle with a snipped and a round corner
        shape.round1Rect | Prostokąt z jednym zaokrąglonym rogiem | Rectangle with one round corner
        shape.round2SameRect | Prostokąt z zaokrąglonymi górnymi rogami | Rectangle with round top corners
        shape.round2DiagRect | Prostokąt z rogami zaokrąglonymi po przekątnej | Rectangle with round diagonal corners
        shape.heptagon | Siedmiokąt | Heptagon
        shape.decagon | Dziesięciokąt | Decagon
        shape.dodecagon | Dwunastokąt | Dodecagon
        shape.pie | Wycinek koła | Partial circle
        shape.chord | Odcinek koła | Chord
        shape.teardrop | Łza | Teardrop
        shape.frame | Ramka | Frame
        shape.halfFrame | Połowa ramki | Half frame
        shape.corner | Kształt L | L-shape
        shape.diagStripe | Pasek ukośny | Diagonal stripe
        shape.plaque | Plakietka | Plaque
        shape.cube | Sześcian | Cube
        shape.bevel | Skos | Bevel
        shape.noSmoking | Symbol zakazu | “Not allowed” symbol
        shape.blockArc | Łuk blokowy | Block arc
        shape.foldedCorner | Zagięty narożnik | Folded corner
        shape.smileyFace | Uśmiechnięta buźka | Smiley face
        shape.lightningBolt | Błyskawica | Lightning bolt
        shape.sun | Słońce | Sun
        shape.moon | Księżyc | Moon
        shape.arc | Łuk | Arc
        shape.leftBracket | Lewy nawias kwadratowy | Left bracket
        shape.rightBracket | Prawy nawias kwadratowy | Right bracket
        shape.leftBrace | Lewy nawias klamrowy | Left brace
        shape.rightBrace | Prawy nawias klamrowy | Right brace
        shape.upDownArrow | Strzałka w górę i w dół | Up-down arrow
        shape.quadArrow | Strzałka w cztery strony | Four-way arrow
        shape.leftRightUpArrow | Strzałka w trzy strony | Three-way arrow
        shape.bentArrow | Strzałka wygięta | Bent arrow
        shape.uturnArrow | Strzałka zawracająca | U-turn arrow
        shape.leftUpArrow | Strzałka w lewo i w górę | Left-up arrow
        shape.bentUpArrow | Strzałka wygięta w górę | Bent-up arrow
        shape.curvedRightArrow | Strzałka zakrzywiona w prawo | Curved right arrow
        shape.curvedLeftArrow | Strzałka zakrzywiona w lewo | Curved left arrow
        shape.curvedUpArrow | Strzałka zakrzywiona w górę | Curved up arrow
        shape.curvedDownArrow | Strzałka zakrzywiona w dół | Curved down arrow
        shape.stripedRightArrow | Strzałka prążkowana w prawo | Striped right arrow
        shape.notchedRightArrow | Strzałka karbowana w prawo | Notched right arrow
        shape.rightArrowCallout | Objaśnienie ze strzałką w prawo | Right arrow callout
        shape.leftArrowCallout | Objaśnienie ze strzałką w lewo | Left arrow callout
        shape.upArrowCallout | Objaśnienie ze strzałką w górę | Up arrow callout
        shape.downArrowCallout | Objaśnienie ze strzałką w dół | Down arrow callout
        shape.leftRightArrowCallout | Objaśnienie ze strzałkami na boki | Left-right arrow callout
        shape.upDownArrowCallout | Objaśnienie ze strzałkami w górę i w dół | Up-down arrow callout
        shape.quadArrowCallout | Objaśnienie ze strzałkami w cztery strony | Four-way arrow callout
        shape.circularArrow | Strzałka kolista | Circular arrow
        shape.leftCircularArrow | Strzałka kolista w lewo | Left circular arrow
        shape.leftRightCircularArrow | Strzałka kolista w obie strony | Left-right circular arrow
        shape.swooshArrow | Strzałka rozpędzona | Swoosh arrow
        shape.mathPlus | Znak plus | Plus sign
        shape.mathMinus | Znak minus | Minus sign
        shape.mathMultiply | Znak mnożenia | Multiplication sign
        shape.mathDivide | Znak dzielenia | Division sign
        shape.mathEqual | Znak równości | Equals sign
        shape.mathNotEqual | Znak nierówności | Not-equal sign
        shape.flowChartProcess | Schemat: proces | Flowchart: process
        shape.flowChartAlternateProcess | Schemat: proces alternatywny | Flowchart: alternate process
        shape.flowChartInputOutput | Schemat: dane | Flowchart: data
        shape.flowChartPredefinedProcess | Schemat: proces uprzednio zdefiniowany | Flowchart: predefined process
        shape.flowChartInternalStorage | Schemat: pamięć wewnętrzna | Flowchart: internal storage
        shape.flowChartMultidocument | Schemat: wiele dokumentów | Flowchart: multidocument
        shape.flowChartPreparation | Schemat: przygotowanie | Flowchart: preparation
        shape.flowChartManualInput | Schemat: ręczne wprowadzanie danych | Flowchart: manual input
        shape.flowChartManualOperation | Schemat: operacja ręczna | Flowchart: manual operation
        shape.flowChartConnector | Schemat: łącznik | Flowchart: connector
        shape.flowChartOffpageConnector | Schemat: łącznik międzystronicowy | Flowchart: off-page connector
        shape.flowChartPunchedCard | Schemat: karta | Flowchart: card
        shape.flowChartPunchedTape | Schemat: taśma dziurkowana | Flowchart: punched tape
        shape.flowChartSummingJunction | Schemat: sumowanie | Flowchart: summing junction
        shape.flowChartOr | Schemat: lub | Flowchart: or
        shape.flowChartCollate | Schemat: zestawienie | Flowchart: collate
        shape.flowChartSort | Schemat: sortowanie | Flowchart: sort
        shape.flowChartExtract | Schemat: wyodrębnianie | Flowchart: extract
        shape.flowChartMerge | Schemat: scalanie | Flowchart: merge
        shape.flowChartOnlineStorage | Schemat: dane przechowywane | Flowchart: stored data
        shape.flowChartOfflineStorage | Schemat: pamięć zewnętrzna | Flowchart: offline storage
        shape.flowChartDelay | Schemat: opóźnienie | Flowchart: delay
        shape.flowChartMagneticTape | Schemat: pamięć sekwencyjna | Flowchart: sequential access storage
        shape.flowChartMagneticDisk | Schemat: dysk magnetyczny | Flowchart: magnetic disk
        shape.flowChartMagneticDrum | Schemat: pamięć bezpośrednia | Flowchart: direct access storage
        shape.flowChartDisplay | Schemat: ekran | Flowchart: display
        shape.irregularSeal1 | Eksplozja 1 | Explosion 1
        shape.irregularSeal2 | Eksplozja 2 | Explosion 2
        shape.star6 | Gwiazda sześcioramienna | 6-point star
        shape.star7 | Gwiazda siedmioramienna | 7-point star
        shape.star8 | Gwiazda ośmioramienna | 8-point star
        shape.star10 | Gwiazda dziesięcioramienna | 10-point star
        shape.star12 | Gwiazda dwunastoramienna | 12-point star
        shape.star16 | Gwiazda szesnastoramienna | 16-point star
        shape.star24 | Gwiazda 24-ramienna | 24-point star
        shape.star32 | Gwiazda 32-ramienna | 32-point star
        shape.ribbon2 | Wstęga w górę | Ribbon tilted up
        shape.ribbon | Wstęga w dół | Ribbon tilted down
        shape.ellipseRibbon2 | Wstęga zakrzywiona w górę | Ribbon curved up
        shape.ellipseRibbon | Wstęga zakrzywiona w dół | Ribbon curved down
        shape.leftRightRibbon | Wstęga ze strzałkami | Ribbon with arrows
        shape.verticalScroll | Zwój pionowy | Vertical scroll
        shape.horizontalScroll | Zwój poziomy | Horizontal scroll
        shape.wave | Fala | Wave
        shape.doubleWave | Podwójna fala | Double wave
        shape.cloudCallout | Dymek myśli | Thought bubble
        shape.borderCallout1 | Objaśnienie z linią 1 | Line callout 1
        shape.borderCallout2 | Objaśnienie z linią 2 | Line callout 2
        shape.borderCallout3 | Objaśnienie z linią 3 | Line callout 3
        shape.accentCallout1 | Objaśnienie z linią 1 i kreską akcentu | Line callout 1 with accent bar
        shape.accentCallout2 | Objaśnienie z linią 2 i kreską akcentu | Line callout 2 with accent bar
        shape.accentCallout3 | Objaśnienie z linią 3 i kreską akcentu | Line callout 3 with accent bar
        shape.callout1 | Objaśnienie z linią 1, bez obramowania | Line callout 1 without border
        shape.callout2 | Objaśnienie z linią 2, bez obramowania | Line callout 2 without border
        shape.callout3 | Objaśnienie z linią 3, bez obramowania | Line callout 3 without border
        shape.accentBorderCallout1 | Objaśnienie z linią 1, obramowaniem i kreską | Line callout 1 with border and accent bar
        shape.accentBorderCallout2 | Objaśnienie z linią 2, obramowaniem i kreską | Line callout 2 with border and accent bar
        shape.accentBorderCallout3 | Objaśnienie z linią 3, obramowaniem i kreską | Line callout 3 with border and accent bar
        shape.gear6 | Koło zębate, 6 zębów | Gear with 6 teeth
        shape.gear9 | Koło zębate, 9 zębów | Gear with 9 teeth
        shape.funnel | Lejek | Funnel
        shape.pieWedge | Ćwiartka koła | Quarter circle
        shape.nonIsoscelesTrapezoid | Trapez nierównoramienny | Irregular trapezoid
        shape.cornerTabs | Trójkąty w rogach | Triangles in the corners
        shape.squareTabs | Kwadraty w rogach | Squares in the corners
        shape.plaqueTabs | Ćwiartki w rogach | Quarter circles in the corners
        shape.chartPlus | Kwadrat z plusem | Square with a plus
        shape.chartStar | Kwadrat z gwiazdką | Square with an asterisk
        shape.chartX | Kwadrat z krzyżykiem | Square with a cross
        shape.actionButtonBackPrevious | Przycisk: poprzedni slajd | Button: previous slide
        shape.actionButtonForwardNext | Przycisk: następny slajd | Button: next slide
        shape.actionButtonBeginning | Przycisk: pierwszy slajd | Button: first slide
        shape.actionButtonEnd | Przycisk: ostatni slajd | Button: last slide
        shape.actionButtonHome | Przycisk: strona główna | Button: home
        shape.actionButtonInformation | Przycisk: informacje | Button: information
        shape.actionButtonReturn | Przycisk: powrót | Button: return
        shape.actionButtonMovie | Przycisk: film | Button: video
        shape.actionButtonDocument | Przycisk: dokument | Button: document
        shape.actionButtonSound | Przycisk: dźwięk | Button: sound
        shape.actionButtonHelp | Przycisk: pomoc | Button: help
        shape.actionButtonBlank | Przycisk pusty | Button: blank
        """;
}
