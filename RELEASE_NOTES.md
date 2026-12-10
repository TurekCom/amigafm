# Amiga FM 0.3.0

- **Partycje dysków, także ukryte.** Wybierz partycję z listy lokalizacji lub przez `Alt+F1` / `Alt+F2`. Pliki pojawiają się w wybranym panelu. `Tab` i `Shift+Tab` przenoszą fokus między panelami bez zmiany katalogu ani utraty zaznaczenia.
- **Obsługa ext4.** Czytnik otwiera też katalogi indeksowane z sumami kontrolnymi. `Ctrl+C` kopiuje ze wskazania lub zaznaczenia. Na zgodnej, niezamontowanej partycji ext4 `Ctrl+V` i `F7` mogą dodawać nowe elementy bez sterownika. Tryb jest testowy, wymaga potwierdzenia i nie nadpisuje ani nie usuwa istniejących danych.
- **Opcjonalny Ext4Windows z WinFsp (Windows x64).** Zaznacz go w instalatorze, jeśli chcesz montować ext4 jako dysk Windows. Po zamontowaniu do zapisu wybierz przydzieloną literę w Amiga FM. To umożliwia również zmianę nazw, przenoszenie i usuwanie plików. Amiga FM nie montuje partycji automatycznie.

## Instalacja

Uruchom **AmigaFM-Setup-0.3.0.exe**. Instalator domyślnie aktualizuje Amiga FM w Program Files, zachowuje ustawienia i tworzy skróty w menu Start oraz na pulpicie. Nie trzeba odinstalowywać poprzedniej wersji.

Opcja sterownika jest domyślnie odznaczona. Po jej wybraniu instalator sprawdza sumę SHA-256 pakietu Ext4Windows przed uruchomieniem. **Przed zapisem na partycji Linuksa zrób kopię zapasową i całkowicie wyłącz Linuksa, bez hibernacji.**
