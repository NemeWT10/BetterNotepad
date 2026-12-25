# Invented text and pictures shared by the document and workbook generators.

$script:Sentences = @(
    'Zespół zakończył pierwszy etap prac zgodnie z przyjętym harmonogramem i przedstawił wyniki na spotkaniu.',
    'Pomiary wykonano w trzech niezależnych seriach, a odchylenie standardowe nie przekroczyło dwóch procent.',
    'W dalszej części opracowania omówiono najważniejsze założenia oraz ograniczenia zastosowanej metody.',
    'Gęsta zabudowa śródmieścia utrudnia prowadzenie robót, dlatego część dostaw zaplanowano na godziny nocne.',
    'Użytkownicy najczęściej zgłaszali potrzebę szybszego wyszukiwania oraz czytelniejszego układu formularzy.',
    'Każda zmiana w dokumentacji powinna zostać opisana, datowana i zatwierdzona przez osobę odpowiedzialną.',
    'Wstępna analiza wskazuje, że koszty utrzymania można obniżyć bez pogorszenia jakości obsługi.',
    'Źródłem rozbieżności okazała się różnica między jednostkami przyjętymi w dwóch arkuszach obliczeniowych.',
    'Po uwzględnieniu poprawek model zachowuje się stabilnie również dla skrajnych wartości parametrów.',
    'Na żółtej kartce przypiętej do tablicy ktoś dopisał: „pamiętać o przeglądzie przed świętami”.',
    'Magazyn centralny przyjmuje towar od poniedziałku do piątku w godzinach od siódmej do piętnastej.',
    'Rozwiązanie sprawdziło się w praktyce, choć wymagało kilku drobnych korekt w konfiguracji czujników.',
    'Łączna powierzchnia użytkowa budynku wynosi 2 480 m², z czego ponad połowę zajmują biura.',
    'Sprzedaż w czwartym kwartale wzrosła o 12,5% w porównaniu z analogicznym okresem ubiegłego roku.',
    'Wnioski z przeglądu zostaną przekazane wszystkim działom najpóźniej do końca przyszłego tygodnia.',
    'Nie wszystkie czynniki udało się zmierzyć bezpośrednio, więc część z nich oszacowano na podstawie literatury.',
    'Próbki przechowywano w temperaturze pokojowej, z dala od źródeł ciepła i bezpośredniego światła.',
    'Harmonogram przewiduje dwutygodniowy bufor na wypadek opóźnień po stronie podwykonawców.',
    'Według ankiety większość mieszkańców popiera budowę nowej ścieżki rowerowej wzdłuż rzeki.',
    'Aktualizacja oprogramowania skróciła czas uruchamiania z czternastu do niespełna czterech sekund.'
)

# Deterministic paragraph: the same seed always gives the same text.
function Get-Text([int]$Seed, [int]$Count = 4) {
    $n = $script:Sentences.Count
    (0..($Count - 1) | ForEach-Object { $script:Sentences[($Seed * 7 + $_ * 3 + [int][Math]::Floor($_ / $n)) % $n] }) -join ' '
}

Add-Type -AssemblyName System.Drawing

# A picture with a gradient, a few shapes and its own name written on it.
function New-TestImage([string]$Path, [int]$Width = 600, [int]$Height = 400, [string]$Label = 'Obraz testowy', [string]$From = '#2D6A8F', [string]$To = '#F2B441') {
    $bmp = New-Object Drawing.Bitmap $Width, $Height
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'
    $rect = New-Object Drawing.Rectangle 0, 0, $Width, $Height
    $brush = New-Object Drawing.Drawing2D.LinearGradientBrush($rect, [Drawing.ColorTranslator]::FromHtml($From), [Drawing.ColorTranslator]::FromHtml($To), 35.0)
    $g.FillRectangle($brush, $rect)
    $white = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(150, 255, 255, 255))
    $g.FillEllipse($white, [int]($Width * 0.6), [int]($Height * 0.12), [int]($Height * 0.4), [int]($Height * 0.4))
    $g.FillRectangle($white, [int]($Width * 0.08), [int]($Height * 0.62), [int]($Width * 0.45), [int]($Height * 0.2))
    $pen = New-Object Drawing.Pen ([Drawing.Color]::Black), 6
    $g.DrawRectangle($pen, 3, 3, $Width - 6, $Height - 6)
    $font = New-Object Drawing.Font 'Segoe UI', ([float]($Height / 12))
    $g.DrawString($Label, $font, [Drawing.Brushes]::Black, [float]($Width * 0.09), [float]($Height * 0.66))
    $g.Dispose()
    $format = if ($Path -match '\.jpe?g$') { [Drawing.Imaging.ImageFormat]::Jpeg } else { [Drawing.Imaging.ImageFormat]::Png }
    $bmp.Save($Path, $format)
    $bmp.Dispose()
}
