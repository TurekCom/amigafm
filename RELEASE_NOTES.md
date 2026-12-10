# Amiga FM 0.2.0

## Co się zmieniło

- **Klawiatura i NVDA.** `F1` otwiera przeszukiwalną listę skrótów. `Ctrl+Shift+K` otwiera paletę: wpisz nazwę czynności, wybierz ją strzałką i naciśnij Enter. W oknach operacji czytnik podaje nazwy źródła i celu przed potwierdzeniem.
- **Pliki i Kosz.** `Delete` lub `F8` przenosi lokalne pliki do Kosza Windows, jeśli jest dostępny. `Shift+Delete` lub `Shift+F8` usuwa je trwale. `Ctrl+Z` cofa obsługiwane operacje z bieżącej sesji, m.in. lokalną zmianę nazwy, kopiowanie, przeniesienie lub usunięcie do Kosza. Trwałego usunięcia nie można w ten sposób cofnąć.
- **Ulubione i filtrowanie.** `Ctrl+D` lub `Ctrl+T` otwiera Ulubione, a `Alt+Shift+F` pozwala wybrać szybki filtr panelu. Można też skopiować lub przenieść dane do folderu synchronizowanego przez zainstalowanego klienta chmury.
- **Podgląd `F3`.** Otwórz nagranie w odtwarzaczu albo przeczytaj dokument bez opuszczania menedżera. Podgląd obsługuje m.in. tekst, Markdown, HTML, DOCX, EPUB i PDF. `Shift+F3` na liście włącza lub wyłącza odsłuch nagrań przy przemieszczaniu się po plikach.
- **Archiwa.** `Alt+F5` otwiera okno pakowania wskazanych plików. `Alt+F9` wypakowuje archiwum lub jego wybrane elementy do lokalnego folderu w drugim panelu. Przed wypakowaniem możesz sprawdzić źródło i cel.
- **Aktualizacje.** Od tej wersji `F11` sprawdza dostępność nowszego wydania. Przed zaproponowaniem uruchomienia instalatora program sprawdza pobrany rozmiar oraz sumę SHA-256.

Zmiany wniósł [michalkasperczak w PR #3](https://github.com/TurekCom/amigafm/pull/3). Pełny wykaz znajduje się w `CHANGELOG.md`, a wszystkie skróty w pomocy `F1`.

## Instalacja

Na 64-bitowym Windows 10 lub nowszym uruchom **AmigaFM-Setup-0.2.0.exe**. Nie trzeba odinstalowywać poprzedniej wersji ani instalować Rusta. Instalator domyślnie aktualizuje aplikację w `Program Files`, nie zastępuje ustawień użytkownika i tworzy skróty na pulpicie oraz w menu Start. Windows poprosi o zgodę administratora.

NVDA jest opcjonalny. Do operacji na archiwach potrzebny jest osobno zainstalowany 7-Zip. Widok czytania dokumentów HTML, Markdown, DOCX i EPUB wymaga Microsoft Edge WebView2 Runtime.
