# Amiga FM 0.6.2

Naciśnij **F11** w Amiga FM albo uruchom **AmigaFM-Setup-0.6.2.exe**. Nie musisz odinstalowywać poprzedniej wersji. Po aktualizacji w tle otwórz program ponownie.

## Zmiana nazwy i odczyt przez NVDA

- **F2** otwiera pole z pełną nazwą pliku lub folderu. Kursor jest na początku, więc możesz dopisać tekst przed nazwą. Powrót do pola zachowuje pozycję kursora. **Ctrl+A** zaznacza całą nazwę wraz z rozszerzeniem.
- W odtwarzaczu audio **F3** naciśnij **NVDA+End**, aby odczytać pasek stanu. Najpierw usłyszysz bitrate, jeśli jest znany, potem czas i stan odtwarzania. Pasek działa też po wyłączeniu automatycznych komunikatów.
- Po powrocie do okna potwierdzenia fokus wraca do wybranego przycisku. Ponowna próba zamknięcia programu podczas operacji nie otwiera kolejnego pytania.

## Foldery w chmurze

- Gdy to możliwe, program przygotowuje nowy folder poza obszarem synchronizacji. Jeśli Windows blokuje zmianę nazwy lub katalog tymczasowy jest na innym dysku, Amiga FM zapisuje pliki bezpośrednio w nowym folderze.
- Po przerwaniu zapisu bezpośredniego w folderze docelowym może pozostać część plików. Sprawdź zawartość przed ponowieniem operacji. Dla tej metody nie ma automatycznego cofania całego folderu.
- Przy przenoszeniu między rozpoznanymi lokalnymi folderami różnych chmur lub kont program porównuje kopię z oryginałem przed usunięciem źródła. **Porównanie nie potwierdza synchronizacji z serwerem.** Jeśli chcesz najpierw sprawdzić pliki na drugim urządzeniu, użyj **F5** zamiast **F6**.

## Aktualizacje

Weryfikacja pobranego instalatora odbywa się w tle, bez blokowania okna programu.

Instalator zawiera [FFmpeg i FFprobe 9.1](https://github.com/GyanD/codexffmpeg/releases/tag/9.1) ([źródła](https://github.com/FFmpeg/FFmpeg/commit/74e4393595)) oraz [Pandoc 3.14](https://github.com/jgm/pandoc/releases/tag/3.14) ([źródła](https://github.com/jgm/pandoc/archive/refs/tags/3.14.tar.gz)).

Dziękujemy @michalkasperczak za [PR #19](https://github.com/TurekCom/amigafm/pull/19) i [PR #20](https://github.com/TurekCom/amigafm/pull/20).
