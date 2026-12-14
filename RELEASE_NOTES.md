# Amiga FM 0.5.0

## Automatyczne odświeżanie paneli

Gdy inny program zapisze, zmieni lub usunie plik w otwartym folderze lokalnym, Amiga FM odświeży listę w tle. Zachowa filtr, zaznaczenia i fokus na bieżącym pliku. Jeśli ten plik zniknie, wybierze sąsiednią pozycję. Gdy zmieni się numer wiersza, NVDA może ponownie odczytać bieżący element.

Funkcja jest domyślnie włączona. Aby ją wyłączyć, naciśnij **Ctrl+przecinek** i otwórz kartę **Operacje plikowe**. Zasoby sieciowe, archiwa i wyniki wyszukiwania nadal odświeżasz ręcznie przez **Ctrl+R** lub **F12**.

## Wycinanie fragmentów audio

W odtwarzaczu **F3** ustaw początek klawiszem **I**, koniec klawiszem **O** i naciśnij **Ctrl+X**. Po potwierdzeniu program wytnie fragment z lokalnego nagrania. Oryginał zachowa obok z dopiskiem „przed edycją”. Jeśli plik jest zablokowany, może zapisać osobną kopię „po edycji”. **Ctrl+S** nadal zapisuje tylko zaznaczony fragment.

Wycinanie wymaga jednej ścieżki audio bez filmu i rozdziałów. Program ponownie koduje dźwięk, więc w formatach stratnych jakość może się zmienić. Niektóre metadane mogą nie zostać zachowane.

## Chmury i przenoszenie plików

- Opcje przechowywania offline i zwalniania miejsca pojawiają się na początku menu chmury, jeśli oferuje je klient usługi. Użyj **Shift+F10** lub **Ctrl+Shift+I** (iCloud Drive), **Ctrl+Shift+O** (OneDrive), **Ctrl+Shift+P** (Dropbox), **Ctrl+Shift+G** (Dysk Google).
- Przy kopiowaniu lub przenoszeniu na dysk bez obsługi strumieni NTFS program może zapytać o pominięcie oznaczenia pobrania z Internetu. Domyślne **Anuluj** pozostawia źródło bez zmian. Po pominięciu oznaczenia Windows może nie ostrzec przed otwarciem pliku, a przeniesienia nie można cofnąć w Amiga FM. Inne dodatkowe strumienie pozostają chronione.

## Instalacja i aktualizacja

Uruchom **AmigaFM-Setup-0.5.0.exe** albo naciśnij **F11** w Amiga FM. Nie musisz odinstalowywać poprzedniej wersji. Instalator aktualizuje również FFmpeg, FFprobe i Pandoca, bez zmieniania systemowego PATH.

Narzędzia: [FFmpeg i FFprobe 9.1](https://github.com/GyanD/codexffmpeg/releases/tag/9.1) ([źródła](https://github.com/FFmpeg/FFmpeg/commit/74e4393595)) oraz [Pandoc 3.14](https://github.com/jgm/pandoc/releases/tag/3.14) ([źródła](https://github.com/jgm/pandoc/archive/refs/tags/3.14.tar.gz)).

Dziękujemy @michalkasperczak za PR-y [#7](https://github.com/TurekCom/amigafm/pull/7), [#8](https://github.com/TurekCom/amigafm/pull/8), [#9](https://github.com/TurekCom/amigafm/pull/9) i [#10](https://github.com/TurekCom/amigafm/pull/10) oraz @HubertMeyer za zgłoszenie [#6](https://github.com/TurekCom/amigafm/issues/6).
