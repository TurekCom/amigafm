# Amiga FM 0.1.3

## Co się zmieniło

- **Sortowanie.** W menu Widok wybierz nazwę, datę utworzenia, datę modyfikacji, typ albo rozmiar, a następnie „Rosnąco” lub „Malejąco”. Opcja „Wyświetlaj katalogi na początku listy plików” działa niezależnie od kierunku. Program zapamiętuje oba wybory.
- **Duże katalogi i wyszukiwanie.** Zmiana sortowania nie wymaga ponownego pobrania gotowej listy. Wyszukiwanie sprawdza nazwę przed wczytaniem szczegółów pliku i przerywa pracę po wyjściu z wyników.
- **Klawiatura i terminal.** Lewy `Alt` lub `F10` otwiera menu główne. `Shift+F10` lub `Ctrl+M` otwiera tylko menu kontekstowe. „Otwórz w terminalu” uruchamia PowerShell dla lokalnego katalogu lub udziału Windows, a dla SFTP sesję SSH, jeśli serwer udostępnia powłokę.
- **Podgląd multimediów.** Przy włączonym `F3` zmiana pliku zatrzymuje też proces potomny odtwarzacza. Po przejściu na plik niemultimedialny odtwarzanie milknie.
- **Transfery i NVDA.** Postęp jest aktualizowany podczas przesyłania danych. Przy kopiowaniu między serwerami pobranie i wysłanie to dwie połowy tej samej operacji. NVDA zgłasza pełne procenty, a po zakończeniu odczytuje wynik albo błąd bez czekania na zaległe komunikaty.

## Instalacja

Pobierz i uruchom **AmigaFM-Setup-0.1.3.exe** (Windows 10 lub nowszy, 64-bit). Nie odinstalowuj poprzedniej wersji: instalator aktualizuje ją w miejscu, zachowuje ustawienia użytkownika i tworzy skróty na pulpicie oraz w menu Start. Windows może poprosić o zgodę administratora.

NVDA jest opcjonalny. Do obsługi archiwów potrzebny jest osobno zainstalowany 7-Zip, a do terminala SFTP klient OpenSSH.
