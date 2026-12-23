# Amiga FM 0.6.4

Naciśnij **F11** w Amiga FM albo uruchom **AmigaFM-Setup-0.6.4.exe**. Nie musisz odinstalowywać poprzedniej wersji. Po aktualizacji w tle otwórz program ponownie.

## Plik → Pobierz z linku

- Otwórz folder docelowy i zatwierdź adres HTTP lub HTTPS. Jeśli w schowku jest link, pojawi się w polu edycji. Gdy serwer wymaga logowania HTTP Basic, program zapyta o użytkownika i hasło. Do logowania używaj HTTPS.
- Radio internetowe i strumienie, m.in. HLS, RTSP i RTP, otwierają się w osobnym odtwarzaczu. Możesz go zminimalizować lub wyciszyć bez przerywania nagrania.
- Wybierz czas nagrywania w sekundach albo w formacie **gg:mm:ss**. Wartość **0** oznacza brak limitu. Dla stacji przekazujących tytuły ICY możesz włączyć podział nagrania na utwory. **F1** odczytuje stan odtwarzacza.

## Plik → Pobierz multimedia

- Wklej adres strony lub playlisty obsługiwanej przez [yt-dlp](https://github.com/yt-dlp/yt-dlp). Możesz też wpisać frazę, aby przeszukać YouTube, albo **scsearch:** i frazę dla SoundCloud. Wyniki pojawią się w aktywnym panelu.
- **F3** otwiera podgląd dźwięku, a **Shift+F3** przełącza automatyczny odsłuch. Zaznacz pozycje **spacją** lub **Ctrl+A**. **F5** pobiera je do drugiego panelu. Bez zaznaczenia pobiera wskazaną pozycję. **Escape** wraca do poprzedniego folderu.
- Przy pojedynczej transmisji oznaczonej „na żywo” **Enter** otwiera odtwarzacz, a **F5** od razu rozpoczyna nagrywanie w drugim panelu. Do nagrywania wybierz folder na dysku lokalnym lub mapowanym. Dostępność nagrań i wykrywanie transmisji zależą od serwisu.

## Aktualizacja narzędzi

**Ctrl+F11** sprawdza teraz również yt-dlp. Jeśli go brakuje, Amiga FM pobierze własną kopię przy pierwszym użyciu i sprawdzi jej sumę SHA-256. Uruchom program bez uprawnień administratora. Niektóre serwisy mogą wymagać Deno lub Node.js.

Uszkodzoną kopię BASS albo FFmpeg można ponownie pobrać bez czekania na nowszą wersję. Dziękujemy @michalkasperczak za [PR #22](https://github.com/TurekCom/amigafm/pull/22).

Instalator zawiera [FFmpeg i FFprobe 9.1](https://github.com/GyanD/codexffmpeg/releases/tag/9.1) ([źródła](https://github.com/FFmpeg/FFmpeg/commit/74e4393595)) oraz [Pandoc 3.14](https://github.com/jgm/pandoc/releases/tag/3.14) ([źródła](https://github.com/jgm/pandoc/archive/refs/tags/3.14.tar.gz)).

[Instrukcja pobierania i nagrywania](https://github.com/TurekCom/amigafm/blob/v0.6.4/readme.md#pobieranie-i-odtwarzanie-strumieni)
