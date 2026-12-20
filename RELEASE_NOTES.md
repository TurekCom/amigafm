# Amiga FM 0.6.1

Uruchom **AmigaFM-Setup-0.6.1.exe** albo naciśnij **F11** w Amiga FM. Nie musisz odinstalowywać poprzedniej wersji.

**Przy przejściu z 0.6.0** aktualizator może jeszcze poprosić o osobne uruchomienie instalatora. Nowy sposób aktualizacji przez F11 działa od wersji 0.6.1.

## Aktualizacja w tle

- Po wybraniu **Pobierz i zainstaluj** program sprawdzi pakiet, zapisze kopię ustawień i zamknie się po uruchomieniu instalatora. Windows może poprosić o zgodę administratora.
- Instalator poczeka do 15 sekund na zamknięcie programu. Nie wymusi zamknięcia innych aplikacji ani restartu Windows. **Po instalacji otwórz Amiga FM ponownie.**
- Instalator blokuje drugą równoczesną instalację. Aktualizacja w tle pomija opcjonalny sterownik Ext4Windows. Nadal można go wybrać przy instalacji ręcznej.
- **Escape** anuluje pobieranie. Po odmowie zgody Windows lub błędzie zapisu kopii ustawień można ponowić próbę bez ponownego pobierania.
- Przy otwartych dokumentach WebDAV program nadal wyświetli ostrzeżenie. Zapisz i zamknij dokumenty, a jeśli trwa synchronizacja, poczekaj na jej zakończenie.

Instalator zawiera [FFmpeg i FFprobe 9.1](https://github.com/GyanD/codexffmpeg/releases/tag/9.1) ([źródła](https://github.com/FFmpeg/FFmpeg/commit/74e4393595)) oraz [Pandoc 3.14](https://github.com/jgm/pandoc/releases/tag/3.14) ([źródła](https://github.com/jgm/pandoc/archive/refs/tags/3.14.tar.gz)).

Dziękujemy @michalkasperczak za [PR #18](https://github.com/TurekCom/amigafm/pull/18).
