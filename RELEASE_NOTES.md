# Amiga FM 0.4.0

## Wyszukiwanie i obsługa klawiaturą

- **Ctrl+F** pokazuje wyniki w aktywnym panelu. Możesz przeszukiwać też podfoldery. Kolejne **Ctrl+F** pozwala zmienić parametry, a **Escape** wraca do poprzedniego widoku i pozycji kursora.
- Zaznaczaj wyniki spacją, kopiuj przez **F5**, przenoś przez **F6** lub usuń przez **Delete**. **Shift+F3** włącza automatyczny odsłuch multimediów.
- Po kopiowaniu, przenoszeniu i wypakowaniu fokus zostaje w panelu źródłowym. **Tab** przechodzi do celu. Przy konflikcie nazw możesz wybrać „Wykonaj dla wszystkich”.
- NVDA rozróżnia etykiety paneli i pól filtrowania. W Ulubionych wpisanie początku nazwy otwiera folder, jeśli pasuje tylko jeden wpis.

## Ustawienia i dokumenty

- W menu **Opcje** można zapisać i wczytać kopię ustawień. Po wczytaniu uruchom program ponownie. Poprzedni profil pozostaje w pliku `settings.before-restore.json`.
- **Alt+Shift+K** umożliwia m.in. konwersję HTML i TXT do DOCX i EPUB, konwersję między DOCX i EPUB oraz zapis z obu tych formatów do TXT. Instalator zawiera [Pandoc 3.14](https://github.com/jgm/pandoc/releases/tag/3.14) ([kod źródłowy](https://github.com/jgm/pandoc/archive/refs/tags/3.14.tar.gz)).
- Poprawiono obsługę Kosza Windows. Z menu **Plik** uruchomisz Amiga FM jako administrator, a z menu kontekstowego wybrany program EXE lub instalator MSI. Windows poprosi o zgodę, gdy jest wymagana.

## Partycje dysków

- **Partycje dysków, także ukryte.** Wybierz partycję z listy lokalizacji lub przez `Alt+F1` / `Alt+F2`. Pliki pojawiają się w wybranym panelu. `Tab` i `Shift+Tab` przenoszą fokus między panelami bez zmiany katalogu ani utraty zaznaczenia.
- **Obsługa ext4.** Czytnik otwiera też katalogi indeksowane z sumami kontrolnymi. `Ctrl+C` kopiuje ze wskazania lub zaznaczenia. Na zgodnej, niezamontowanej partycji ext4 `Ctrl+V` i `F7` mogą dodawać nowe elementy bez sterownika. Tryb jest testowy, wymaga potwierdzenia i nie nadpisuje ani nie usuwa istniejących danych.
- **Opcjonalny Ext4Windows z WinFsp (Windows x64).** Zaznacz go w instalatorze, jeśli chcesz montować ext4 jako dysk Windows. Po zamontowaniu do zapisu wybierz przydzieloną literę w Amiga FM. To umożliwia również zmianę nazw, przenoszenie i usuwanie plików. Amiga FM nie montuje partycji automatycznie.

## Instalacja

Uruchom **AmigaFM-Setup-0.4.0.exe** lub użyj **F11** w Amiga FM. Instalator domyślnie aktualizuje Amiga FM w Program Files, zachowuje ustawienia i tworzy skróty w menu Start oraz na pulpicie. Nie trzeba odinstalowywać poprzedniej wersji.

Opcja sterownika jest domyślnie odznaczona. Po jej wybraniu instalator sprawdza sumę SHA-256 pakietu Ext4Windows przed uruchomieniem. **Przed zapisem na partycji Linuksa zrób kopię zapasową i całkowicie wyłącz Linuksa, bez hibernacji.**

Dziękujemy @michalkasperczak za poprawki w [PR #4](https://github.com/TurekCom/amigafm/pull/4) i [PR #5](https://github.com/TurekCom/amigafm/pull/5).
