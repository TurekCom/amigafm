# Amiga FM 0.6.0

Uruchom **AmigaFM-Setup-0.6.0.exe** albo naciśnij **F11** w Amiga FM. Nie musisz odinstalowywać poprzedniej wersji.

## Zaznaczanie i odczyt przez NVDA

- **Shift+Home** i **Shift+End** zaznaczają zakres od bieżącej pozycji do początku lub końca listy. NVDA potwierdza liczbę elementów.
- **Alt+Góra** i **Alt+Dół** przenoszą fokus między zaznaczeniami. Bez zaznaczeń Alt+Góra otwiera folder nadrzędny. **Backspace** robi to również przy zaznaczonych plikach.
- **Tab** i **Shift+Tab** przełączają panele. **Strzałka w prawo** otwiera wybór aplikacji dla pliku. Poprawiono też obsługę **Ctrl+Shift+0** dla ulubionych.
- **Strzałka w lewo** podaje szczegóły pliku lub folderu, w tym czas nagrań, liczbę dokumentów, znaków i wyrazów. **NVDA+End** odczytuje pasek stanu.
- W ustawieniach (**Ctrl+przecinek**) na nowej karcie **Odczyt** można wybrać pola i ustawić ich kolejność. Spacja włącza lub wyłącza pole, a Alt+Góra i Alt+Dół je przesuwają.

## Podgląd F3 i edycja tagów

- **Ctrl+E** w odtwarzaczu lokalnego MP3 lub FLAC otwiera edytor tytułu, wykonawcy i albumu. Enter zapisuje, Escape anuluje. Osobny przycisk usuwa wszystkie tagi wraz z okładką po potwierdzeniu. Program sprawdza zgodność dźwięku przed zastąpieniem pliku. **Nie pozostawia kopii zapasowej.**
- **Ctrl+Shift+E**, **Ctrl+Shift+R** i **Ctrl+Shift+T** podają czas od początku, czas do końca i długość nagrania. Domyślnie usłyszysz same wartości. **NVDA+End** podaje stan odtwarzania i dostępne parametry nagrania.
- W EPUB można przechodzić po artykułach i nagłówkach. Na karcie **Audio** można osobno włączyć zapamiętywanie miejsca w lokalnych nagraniach oraz tekstach i książkach. Dla tekstu zapisywana jest pozycja kursora, dla dokumentu wysokość przewinięcia, nie wirtualny kursor NVDA.

## Historia i operacje na plikach

- **Ctrl+Shift+H** łączy wyniki indeksu Windows z dostępnymi folderami Google Drive, iCloud Drive, OneDrive i Dropbox. Lista zawiera do 200 plików. Domyślnie pomija katalogi robocze i pamięci podręczne narzędzi programistycznych. W dużej chmurze otwórz interesujący folder w panelu przed użyciem skrótu.
- Program szybciej zlicza pliki przed transferem i wcześniej reaguje na anulowanie listowania. Po chwilowej blokadzie ponawia usuwanie pustego folderu tymczasowego. Po potwierdzeniu przeniesienia do Kosza zwalnia podgląd danego nagrania.
- Przy konflikcie nazw program podaje daty i rozmiary obu wersji. W tym samym obszarze synchronizacji Windows może przenieść plik bez pobierania jego treści. Jeśli nie uda się przenieść poprzedniej wersji do Kosza, zostanie ona obok nowej.

## Aktualizacje multimediów

**Ctrl+F11** sprawdza i pobiera w tle biblioteki BASS oraz FFmpeg i FFprobe. Automatyczne sprawdzanie przy starcie jest domyślnie włączone. Po udanym sprawdzeniu kolejne nastąpi najwcześniej za dobę. Możesz je wyłączyć na karcie **Audio**.

Nowe wersje trafiają do profilu użytkownika. Aby z nich skorzystać, uruchom program ponownie. W trybie administratora program korzysta z narzędzi instalatora i nie aktualizuje ich w profilu. **F11** nadal służy do aktualizacji całej aplikacji.

Instalator zawiera [FFmpeg i FFprobe 9.1](https://github.com/GyanD/codexffmpeg/releases/tag/9.1) ([źródła](https://github.com/FFmpeg/FFmpeg/commit/74e4393595)) oraz [Pandoc 3.14](https://github.com/jgm/pandoc/releases/tag/3.14) ([źródła](https://github.com/jgm/pandoc/archive/refs/tags/3.14.tar.gz)).

Dziękujemy @michalkasperczak za [#11](https://github.com/TurekCom/amigafm/pull/11), [#12](https://github.com/TurekCom/amigafm/pull/12), [#13](https://github.com/TurekCom/amigafm/pull/13), [#14](https://github.com/TurekCom/amigafm/pull/14), [#15](https://github.com/TurekCom/amigafm/pull/15), [#16](https://github.com/TurekCom/amigafm/pull/16) i [#17](https://github.com/TurekCom/amigafm/pull/17).
