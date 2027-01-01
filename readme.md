# Amiga FM

### Konwersja dokumentów Word, OpenDocument i RTF

Alt+Shift+K – wybierz pliki i wspólny format wynikowy. Wybór działa w panelach i w wynikach wyszukiwania.

Dokumenty DOC, ODT i RTF do 16 MiB możesz zapisać jako HTML, Markdown lub TXT, a z odpowiednimi składnikami także jako PDF, DOCX lub EPUB. Do odczytu ODT i RTF jest potrzebny Pandoc. Do konwersji starego DOC wystarczy filtr LibreOffice lub konwerter programu Microsoft Word.

Word 97–2003 (DOC) – format wynikowy dla pozostałych dokumentów, w tym HTML, EPUB i PDF. Wymaga programu Pandoc oraz LibreOffice w standardowej lokalizacji lub w folderze programu w tools/LibreOffice. Konwersja korzysta z osobnego profilu, bez okna i bez otwierania oryginału w pakiecie biurowym. Przy braku składników lista pomija ten format. Układ, złożone style i ilustracje mogą się zmienić. Przy konwersji PDF wynik zależy od tekstu i rozpoznawania skanów.

### Tekst, kodowanie i wzory

F3 – otwórz podgląd tekstu lub dokumentu.

F4 – otwórz istniejący plik w przypisanym edytorze. Zasady zapisu określa edytor.

Shift+F4 – utwórz pusty plik tekstowy. Przy włączonym otwieraniu po utworzeniu program przekazuje go edytorowi.

Alt+Shift+K – otwórz konwersję plików. Po wybraniu TXT lub Markdown jako formatu docelowego przejdź klawiszem Tab do ustawień kodowania i końców wierszy.

Program rozpoznaje UTF-8 i oznaczenia BOM dla UTF-8 oraz UTF-16. W starszych tekstach porównuje Windows-1250, ISO-8859-2, DOS Latin 2 (CP852) i Mazovię (CP667). W krótkich lub wielojęzycznych dokumentach rozpoznanie może być niejednoznaczne. Przed konwersją sprawdź kilka słów z polskimi literami. Dla HTML program odczytuje także deklarację kodowania w nagłówku.

Domyślnie wynik tekstowy używa UTF-8 bez BOM i układu konwertera. Do wyboru są również UTF-8 z BOM, UTF-16 LE lub BE z BOM oraz wymienione cztery dawne kodowania. Jeżeli nie da się zachować wszystkich znaków, wybierz UTF-8. Nie powstanie uszkodzona kopia. Końce wierszy można zmienić na CRLF dla Windows, LF dla Linuksa i współczesnego macOS lub CR dla klasycznego Maca.

W podglądzie Markdown prosty nagłówek metadanych zawierający tytuł lub autorów jest oddzielony od tekstu. Wzory między znakami dolara mają zapis MathML. Sposób czytania zależy od obsługi matematyki w czytniku ekranu. W kopii TXT pozostaje zapis TeX.

Wznowienie czytania lokalnego tekstu w zwykłym podglądzie może odnaleźć miejsce po zmianach w pliku. Przy włączonym zapamiętywaniu pozycji ustawienia przechowują krótki fragment tekstu wokół kursora. Dotyczy to tekstu do 8 MiB w UTF-8. Gdy po zmianie nie ma jednoznacznego dopasowania, czytanie zaczyna się od początku. Podgląd przeglądarkowy pamięta przewinięcie niezmienionego dokumentu.

Przy konwersji PDF do TXT możesz zaznaczyć pomijanie powtarzających się nagłówków i stopek oraz scalanie podzielonych słów. Opcja jest domyślnie wyłączona. Przed użyciem wyniku sprawdź podział stron i wyrazy z łącznikami. Na stronach z dużym obrazem i samą numeracją program próbuje użyć dostępnego w Windows rozpoznawania tekstu.

### Przenoszenie plików w folderach synchronizowanych

- Ctrl+X – wytnij zaznaczone pliki do schowka.
- Ctrl+V – wklej je do otwartego folderu.

W oknie „Konflikt nazw” przy wklejaniu lokalnych plików możesz porównać rozmiary i daty zmian obu wersji. Ta sama wielkość nie gwarantuje identycznej treści.

- Zachowaj obie wersje – przenieś plik pod wolną nazwą z numerem, na przykład „Utwór (2).m4a”.
- Zastąp – przenieś wskazany plik pod dotychczasową nazwę. Przy przenoszeniu między folderami w tym samym obszarze synchronizacji Windows Amiga może zmienić położenie bez kopiowania całej treści. Poprzednia wersja pliku w chmurze trafi do Kosza, jeśli pozwoli na to usługa. W przeciwnym razie obok pliku pozostanie kopia z dopiskiem „poprzednia wersja”. Amiga poda jej ścieżkę.
- Pomiń – pozostaw obie wersje i przejdź do następnej pozycji.
- Anuluj – przerwij operację. Wcześniej przeniesione pliki pozostaną na miejscu.
- Wykonaj dla wszystkich – wybierz wspólną odpowiedź. Program ponowi pytanie, gdy zmieni się sposób zabezpieczenia poprzedniej wersji w chmurze.

Jeśli plik jest chwilowo zajęty, Amiga ponowi próbę. Jeżeli po błędzie pliki w chmurze nadal są na swoich miejscach, przy przenoszeniu wielu plików możesz pominąć tę pozycję i kontynuować. Przy wycinaniu pominięte pliki pozostają w schowku. Wklej ponownie, gdy blokada ustąpi.

- Ctrl+Z – cofnij operację tylko wtedy, gdy jest dostępna w menu Edycja. Samo zachowanie poprzedniej wersji w chmurze lub w Koszu nie zapewnia cofnięcia całej grupy.

Zmiany dotyczą plików synchronizowanych przez Windows. Dostęp do plików tylko online zależy od dostawcy. Nie wyłączaj synchronizacji w trakcie operacji.

### Kolejność informacji o folderze

- Ctrl+przecinek – otwórz ustawienia. Na karcie „Odczyt” wybierz „Szczegóły folderu na żądanie”.
- Tab – przechodź między polami. Ich kolejność odpowiada kolejności odczytu.
- Spacja – włącz lub wyłącz wskazane pole.
- Alt+Góra – przenieś pole wcześniej.
- Alt+Dół – przenieś pole później.
- Enter – zapisz wybór, gdy fokus jest na polu wyboru.
- Escape – anuluj zmiany.
- Strzałka w lewo – sprawdź wynik na folderze w panelu.

Aby usłyszeć „6 znaków, 2 wyrazy, 2 pliki”, ustaw najpierw liczbę znaków, następnie liczbę wyrazów i liczbę plików. Wyłącz pozostałe pola. Jeśli potrzebujesz tylko długości tekstu i liczby plików, wyłącz też liczbę wyrazów. Możesz osobno wybrać liczbę dokumentów, w których udało się policzyć tekst. Wcześniejsze ustawienie całego bloku zachowuje miejsce w kolejności po aktualizacji.

W folderze mieszanym liczba plików i rozmiar obejmują wszystkie znalezione pliki w folderze oraz podfolderach zgodnie z widocznością plików ukrytych. Czas dotyczy obsługiwanych nagrań. Znaki ze spacjami i wyrazy pochodzą z dostępnych lokalnie tekstów, dokumentów DOCX i książek EPUB. Zdjęcia i nagrania nie zwiększają liczby dokumentów. Ta sama zawartość wskazana przez dowiązania twarde jest liczona raz przy analizie tekstu. Folder nie uruchamia OCR ani programu Word. Pominięte dokumenty, na przykład PDF, DOC, RTF i ODT, są zgłaszane oddzielnie. Obowiązuje limit 2000 prób odczytu dokumentów i 128 MiB danych wejściowych.

Dla znanych plików dostępnych tylko online Amiga korzysta z informacji o pliku i pomija analizę treści. Nie wchodzi do folderów oznaczonych jako dostępne tylko online ani do punktów ponownej analizy systemu Windows. Gdy nie da się ustalić pełnej sumy, usłyszysz ostrzeżenie. Dostawca chmury może potrzebować sieci do wyświetlenia samej listy plików.

## Zaznaczenie w panelach plików

Operacje grupowe obejmują widoczne zaznaczenie. Kiedy nie ma zaznaczenia, działają na wskazanej pozycji. Jeśli wszystkie zaznaczone pozycje są ukryte przez filtr, najpierw zmień filtr lub usuń zaznaczenie. W pytaniu o dwie lub trzy pozycje sprawdź ich nazwy. Po pełnym wykonaniu operacji grupowej usłyszysz liczbę elementów.

- Shift+Home – zaznacz od bieżącej pozycji do początku widocznej listy.
- Shift+End – zaznacz od bieżącej pozycji do końca widocznej listy.
- F5 – kopiuj zaznaczenie do drugiego panelu.
- F6 – przenieś zaznaczenie do drugiego panelu.
- Delete – przenieś zaznaczenie do Kosza Windows, jeśli jest dostępny.
- F8 – przenieś zaznaczenie do Kosza Windows.
- Shift+Delete – usuń trwale z pominięciem Kosza.
- Shift+F8 – usuń trwale z pominięciem Kosza.
- Escape – anuluj pytanie i zachowaj zaznaczenie.
- F2 – zmień nazwę wskazanej pozycji. Jeśli pominiesz rozszerzenie pliku, Amiga domyślnie zachowa dotychczasowe.
- F3 – otwórz podgląd wskazanego pliku.

Zaznaczanie do początku i końca znajdziesz także w menu zaznaczania, pomocy i palecie poleceń. Przy zmianie kierunku zakres skraca się do pozycji, od której zaczęto, a następnie rośnie w drugą stronę. Osobno zaznaczone pliki pozostają zaznaczone. W listach ostatnich, odłożonych i zmienionych plików działają te same skróty zaznaczania, a dostępne operacje zależą od listy.

Potwierdzenia zależą od ustawień operacji plikowych. W oknie zarządzania ulubionymi usunięcie wpisu pozostawia plik na dysku. W archiwum usuwanie dotyczy wpisów archiwum.

## Kopiowanie i przenoszenie zaznaczenia

W panelu plików zaznacz elementy, a potem skopiuj je albo wytnij. Po udanym zapisaniu plików w schowku usłyszysz liczbę elementów. Możesz przejść do innego folderu bez utraty zawartości schowka.

- Shift+strzałka w dół – zaznacz zakres od bieżącego elementu w dół.
- Shift+strzałka w górę – zaznacz zakres w górę. Wracając do początku zakresu, cofasz ostatnie zaznaczenia.
- Ctrl+C – skopiuj zaznaczenie do schowka.
- Ctrl+X – wytnij zaznaczenie do schowka. Pliki pozostaną na miejscu do chwili wklejenia.
- Ctrl+V – wklej do folderu w aktywnym panelu. Program podaje liczbę wklejonych lub przeniesionych elementów.

Jeśli niczego nie zaznaczysz, operacja dotyczy pozycji pod kursorem. Przy aktywnym filtrze operacja obejmuje widoczne zaznaczenie. Kiedy wszystkie zaznaczone pozycje są ukryte, najpierw zmień filtr. Po częściowym przeniesieniu możesz wkleić pozostałe pliki ponownie.

Gdy schowek jest chwilowo zajęty, program krótko ponawia próbę. Jeżeli w tym czasie zawartość schowka się zmieni, sprawdź ją przed ponownym wklejeniem.

Amiga FM to lekki, natywny menedżer plików dla Windows napisany w Rust. Interfejs jest inspirowany klasycznym Amiga Workbench: czarne tło, żółte etykiety i zaznaczenie w negatywie. Program jest projektowany z myślą o obsłudze przez NVDA.

## Najważniejsze funkcje

- Dwa panele plików z obsługą klawiatury.
- W menu Widok można sortować rosnąco lub malejąco według nazwy, daty utworzenia, daty modyfikacji, typu albo rozmiaru. Opcja „Wyświetlaj katalogi na początku listy plików” działa niezależnie od kierunku. Program zapamiętuje te ustawienia. Brakujące daty i rozmiary trafiają na koniec swojej grupy.
- Gdy Windows chwilowo blokuje usunięcie pustego folderu roboczego `.amigafm-transfer-…tmp`, Amiga FM ponawia próbę w tle do 20 razy. Po zakończeniu operacji nie usuwaj ręcznie takich folderów bez sprawdzenia zawartości. Mogą zawierać dane potrzebne do odzyskania.
- Kopiowanie, przenoszenie i wklejanie kończą się bez automatycznych procentów ani raportu. Przy dłuższym transferze strzałki w oknie operacji odczytują szczegóły, a `Escape` anuluje operację.
- Przy kopiowaniu lub przenoszeniu (F5, F6, także do ulubionego folderu) na dysk bez obsługi dodatkowych danych Windows program pyta osobno o każdy plik z oznaczeniem pobrania z Internetu. Domyślne „Anuluj” oraz Esc zachowują źródło. „Kontynuuj bez oznaczenia” pozwala zapisać treść po sprawdzeniu kopii. Windows może wtedy nie ostrzec przed otwarciem. Takiego przeniesienia nie można cofnąć przez Ctrl+Z. Inne dodatkowe dane nadal blokują operację.
- Przy przygotowaniu kopiowania i przenoszenia folderów Amiga FM pobiera rozmiary zwykłych plików z listy katalogu. Po zmianie folderu sprawdza przerwanie poprzedniego odczytu przed pobraniem kolejnej pozycji.
- F5, F6 i Alt+F9 odświeżają panel docelowy, a fokus pozostaje w panelu źródłowym. Po przeniesieniu wskazanej pozycji kursor przechodzi do następnej widocznej pozycji lub do poprzedniej, jeśli kolejnej brakuje. Aby przejść do celu, naciśnij `Tab`.
- Przy kopiowaniu i przenoszeniu licznik plików i folderów uwzględnia pozycje zapisane w miejscu docelowym. Po błędzie lub anulowaniu wynik podaje zapisane pozycje, a elementy pominięte pokazuje osobno. NVDA odczytuje to podsumowanie. Jeśli wynik zawiera błąd, „Zamknij” przywraca fokus w panelu.
- „Otwórz w terminalu” w menu kontekstowym katalogu uruchamia PowerShell dla lokalnych dysków i udziałów Windows lub interaktywną sesję SSH dla SFTP. SSH może poprosić o zalogowanie i wymaga obsługi powłoki po stronie serwera.
- Dostępność przez natywne kontrolki Win32 i komunikaty NVDA Controller Client.
- Szybki filtr podaje samą nazwę. Oddzielna opcja w ustawieniach Dostępność włącza odczyt liczby elementów po otwarciu lub odświeżeniu folderu.
- `Ctrl+U` – przejdź do folderu profilu Windows.
- `Ctrl+Shift+U` – otwórz Dokumenty. `Ctrl+Shift+J` – otwórz Pobrane. Obie ścieżki pochodzą z ustawień Windows.
- `Ctrl+O` – otwórz OneDrive. `Ctrl+Shift+O` – polecenia OneDrive dla zaznaczenia.
- `Ctrl+G` – otwórz Google Drive. `Ctrl+Shift+G` – polecenia Google Drive dla zaznaczenia.
- `Ctrl+I` – otwórz iCloud Drive. `Ctrl+Shift+I` – polecenia iCloud Drive dla zaznaczenia.
- `Ctrl+P` – otwórz Dropbox. `Ctrl+Shift+P` – polecenia Dropbox dla zaznaczenia.

Przy jednej lokalizacji polecenie przechodzi od razu do folderu w aktywnym panelu. Przy kilku lokalizacjach Amiga FM pokazuje listę pełnych ścieżek. Wybierz folder strzałkami, otwórz Enterem lub wróć przez Escape. Aplikacja korzysta z lokalnych folderów zgłoszonych do Windows. Jeśli klient chmury nie zgłasza używanego folderu, wybierz **Nawigacja → Przypisz folder chmury** i wpisz jego pełną ścieżkę. Puste pole usuwa ręczne przypisanie.

- **Menu kontekstowe → Kopiuj do chmury** lub **Przenieś do chmury** – wybierz iCloud Drive, Google Drive, Dropbox albo OneDrive, zależnie od dostępnych folderów. Podfolder otwiera Enter. **Kopiuj tutaj** albo **Przenieś tutaj** rozpoczyna transfer bez dodatkowego pytania. Escape anuluje wybór. Przy przenoszeniu synchronizację wykonuje klient chmury. Te same polecenia są w palecie `Ctrl+Shift+K`.
- **Shift+F10 → nazwa usługi – polecenia chmury…** lub bezpośrednio Ctrl+Shift+I (iCloud Drive), Ctrl+Shift+O (OneDrive), Ctrl+Shift+P (Dropbox), Ctrl+Shift+G (Google Drive). Dla zaznaczenia najpierw pojawiają się rozpoznane polecenia Eksploratora, np. „Zawsze zachowuj na tym urządzeniu” i „Zwolnij miejsce”. Strzałkami wybierz czynność, Enter ją wykona. Escape zamyka menu. Pozostałe polecenia dostawcy mogą być w podmenu „Więcej poleceń”. Gdy brakuje tych czynności, otwiera się menu dostawcy albo pełne klasyczne menu Windows. Jeżeli wybierzesz innego dostawcę, komunikat poda nazwę chmury wymaganej przez skrót. **Pokaż zaznaczenie w Eksploratorze** jest osobnym poleceniem w głównym menu kontekstowym, menu Plik i w palecie. Przenosi zaznaczenie do Eksploratora, gdzie dostępne jest także nowe menu Windows 11.
- **Dysk Google** pokazuje opcje „Element dostępny w trybie offline” i „Tylko online” bez wchodzenia w kolejne podmenu. **Dropbox** może pokazać „Ustaw jako tylko online”, „Udostępnij offline”, historię wersji pliku lub zarządzanie dostępem do folderu. Stan zaznaczenia pochodzi z menu Eksploratora. **Ctrl+Shift+F10** otwiera pełne klasyczne menu Windows.
- `Alt+Shift+L` – skopiuj łącze jednego pliku lub folderu. Skrót wykonuje jednoznaczne polecenie klienta chmury, np. „Kopiuj link do schowka” w Google Drive lub „Kopiuj łącze do Dropbox”. Gdy klient oferuje kilka pasujących opcji albo samą akcję udostępniania, wybierz pozycję w otwartym menu. Jeśli nie ma skróconej listy poleceń, Amiga otwiera menu dostawcy. Polecenie jest dostępne w menu kontekstowym i palecie jako **Udostępnianie i łącza chmurowe…**.
- Google Drive można otwierać także przez jego dyski wirtualne. Po przejściu do chmury przez Ctrl+G, Ctrl+I, Ctrl+O lub Ctrl+P Amiga podaje nazwę dostawcy i pierwszą pozycję. Gdy klient ma kilka dostępnych lokalizacji, najpierw otwiera się lista wyboru.

Amiga FM kopiuje pliki do lokalnego folderu i pyta o konflikty nazw. Synchronizację z kontem wykonuje klient dostawcy.

Po otwarciu menu poleceń chmury lub łączy NVDA odczytuje pierwszą dostępną pozycję. Strzałki zmieniają wybór, a Escape zamyka menu i wraca do pliku.
- `Ctrl+Shift+strzałka w lewo` – odczytaj dostępne daty modyfikacji i utworzenia. Aby słyszeć datę wraz z każdą nazwą, w menu Widok włącz „Pokaż datę modyfikacji” lub „Pokaż datę utworzenia”.
- Strzałka w lewo – sprawdź szczegóły pliku lub folderu. Dla lokalnego folderu możesz odczytać łączny czas nagrań i liczbę znaków w artykułach. [Wybór i kolejność pól](#odczyt-szczegółów).
- `Alt+Shift+K` – konwertuj zaznaczone pliki albo plik pod kursorem. Dostępne są TXT na HTML, HTML na TXT lub Markdown, Markdown na HTML lub TXT oraz DOCX i EPUB na HTML. Możesz zapisać obok źródeł lub w folderze drugiego panelu.
- Nagrania WAV, MP3, OGG, FLAC, M4A, M4B, AAC, Opus, OGA, AIFF, AIFC, WMA, MPEG Audio (MP1, MP2, MPA i MPGA), Matroska Audio (MKA), ALAC, CAF, APE, WavPack (WV), AC-3, E-AC-3, AMR, AU i DSF można konwertować do WAV, MP3, Ogg Vorbis lub FLAC. Z plików MP4, MOV, MKV, WebM, TS, M2TS, MPE, MPEG i MPG można zapisać pierwszą ścieżkę dźwiękową. W obsługiwanych plikach Amiga sprawdza format nagrania na podstawie zawartości. Instalator dostarcza FFmpeg i FFprobe. Format wybiera się w panelu, na liście wyników albo w odtwarzaczu F3. Przy dłuższej konwersji strzałki odczytują postęp na żądanie. Escape anuluje operację.
- Przy wyborze playlisty M3U, M3U8 lub PLS konwerter prosi o wskazanie pliku z nagraniem.
- W oknie konwersji strzałki zmieniają format lub miejsce zapisu. F4 rozwija pole. Enter na rozwiniętej liście zachowuje wskazaną pozycję, a Escape przywraca poprzednią. Po zwinięciu pola Enter uruchamia konwersję, a Escape zamyka okno.
- W odtwarzaczu F3 możesz zapisać osobną kopię fragmentu nagrania z folderu Windows, archiwum lub serwera, jeśli odtwarzacz może się po nim przemieszczać. `I` i `O` ustawiają granice, `Shift+I` i `Shift+O` prowadzą do nich, a `Ctrl+S` otwiera wybór formatu i zapis. `Ctrl+Shift+K` otwiera paletę odtwarzacza z odtwarzaniem, przewijaniem, konwersją i dostępnymi czynnościami fragmentu. Samo menu fragmentu otwiera przycisk „Fragment…”. Dla strumienia o znanym rozmiarze wybierz „Przygotuj nagranie do zaznaczania”. `Ctrl+F1` objaśnia skróty fragmentu, a `F1` otwiera pomoc odtwarzacza.
- W F3 ustaw początek klawiszem I i koniec klawiszem O. Ctrl+X wycina ten odcinek z lokalnego nagrania WAV, MP3, FLAC, OGG, OGA, Opus, M4A, AIFF, AIF lub WMA. Wybierz „Tak, wytnij fragment”. Domyślnie zaznaczone jest „Nie, pozostaw plik”. Escape anuluje. Polecenie jest dostępne również w menu Fragment i w palecie Ctrl+Shift+K. Ctrl+S nadal zapisuje sam zaznaczony odcinek.
- Po zakończeniu skrócone nagranie zachowuje nazwę. Obok zostaje oryginał z dopiskiem „przed edycją”. Jeśli oryginał jest tylko do odczytu lub inny program blokuje jego zmianę, w zapisywalnym folderze powstaje osobny plik „po edycji”. Kolejne kopie są numerowane. Nie usuwaj kopii przed odsłuchaniem wyniku.
- Amiga ponownie koduje dźwięk. W formatach stratnych jakość może się zmienić. Niektóre metadane mogą nie przejść do wyniku. Pliki z filmem, wieloma ścieżkami dźwiękowymi lub rozdziałami nie podlegają wycinaniu. Dla archiwów i serwerów użyj Ctrl+S. Po zmianie oryginału granice zostają wyczyszczone. Odtwarzanie wraca w pobliże miejsca cięcia, jeśli przed operacją trwało.
- Statyczne obrazy PNG, JPEG, WebP i BMP można konwertować w panelu i na listach plików. PNG i WebP zachowują przezroczystość. Przy zapisie do JPEG i BMP przezroczyste miejsca wypełnia białe tło. Amiga stosuje zapisaną orientację obrazu i zapisuje osobny plik wynikowy.
- `Alt+Shift+K` na PDF – zapisz tekst jako TXT, HTML lub Markdown. Amiga odczytuje dostępną strukturę dokumentu i używa lokalnego OCR Windows na stronach bez warstwy tekstowej.
- `Ctrl+T` lub przycisk „Pokaż tekst PDF” w podglądzie F3 – otwórz tekst do czytania. `Ctrl+Shift+K` wyświetla polecenia podglądu PDF. W ustawieniach Dostępności opcja „Otwieraj tekst PDF automatycznie po naciśnięciu F3” od razu uruchamia odczyt tekstu, w tym OCR stron bez tekstu. Escape wraca z tekstu do widoku PDF, potem do panelu.
- `Alt+Shift+K` – zapisz TXT, HTML, Markdown lub PDF jako dokument Word (DOCX) albo książkę EPUB. Przy dostępnym Pandocu można też zapisać DOCX jako EPUB i EPUB jako DOCX. Dostępne są również konwersje DOCX i EPUB do zwykłego TXT. Konwersja PDF wykorzystuje odczytany tekst, dostępną strukturę i odsyłacze oraz OCR stron bez tekstu. Dla Markdown zachowuje również przypisy i osadza lokalne obrazy PNG i JPEG z folderu dokumentu i jego podfolderów. Pozostałe obrazy pozostawiają tekst alternatywny. W oknie konwersji Amiga podaje, gdy Pandoc jest niedostępny.
- Operacje na plikach: kopiowanie, przenoszenie, usuwanie, zmiana nazwy, tworzenie katalogów.
- Schowek Windows: `Ctrl+C`, `Ctrl+X`, `Ctrl+V` między Amiga FM i innymi aplikacjami.
- `Ctrl+B` – odłóż wskazany plik lub widoczne zaznaczenie z panelu, wyników wyszukiwania albo historii. `Ctrl+Shift+B` – otwórz „Odłożone pliki”. Lista przechowuje raz każdą ścieżkę i odtwarza się po ponownym uruchomieniu. Po przeniesieniu między folderami Windows albo zmianie nazwy w Amidze wpis śledzi nową ścieżkę. Ctrl+Z przywraca ścieżkę podczas cofania operacji.
- Główne menu kontekstowe zaczyna się od operacji na pliku, w tym zmiany nazwy, kopiowania, przenoszenia i tworzenia. Pokazuje tylko polecenia dostępne dla wskazanej pozycji. „Ulubione” otwierają listę, a `Ctrl+Shift+D` dodaje lub usuwa pozycję pod kursorem. „Dodaj zaznaczone do ulubionych” pojawia się przy zaznaczeniu kilku pozycji.
- Na liście ulubionych `Ctrl+Shift+lewy Alt+cyfra` przypisuje wskazany wpis, odczytuje potwierdzenie i pozostawia fokus na tym wpisie. `Delete` usuwa wpis z Ulubionych, zawsze odczytuje potwierdzenie i wybiera sąsiedni wpis. `Alt+Shift+C` kopiuje ścieżkę wskazanego pliku lub folderu dostępnego dla Windows. `Enter` lub `Ctrl+Shift+cyfra` przechodzi do ulubionej lokalizacji.
- W „Odłożonych plikach” `Spacja` zaznacza wpis, `Ctrl+C` kopiuje pliki do schowka, a `Ctrl+Shift+C` kopiuje je do wybranego folderu. `Delete` usuwa wpisy z listy i pozostawia pliki na dysku. `Ctrl+Enter` przechodzi do folderu wskazanego pliku. Pomoc `F1` i paleta `Ctrl+Shift+K` pokazują polecenia bieżącej listy.
- Zasoby sieciowe: SFTP, SMB, FTP, FTPS, WebDAV, NFS oraz HTTP/HTTPS tylko do odczytu. FTPS korzysta z jawnego trybu `AUTH TLS` na porcie 21, chyba że podasz inny port. Certyfikat i nazwa serwera muszą przejść weryfikację. Po zalogowaniu FTP i FTPS zgłaszają błąd, gdy gniazdo przestaje odpowiadać przez 30 sekund. Przed przyjęciem kopii po wysłaniu jej rozmiar jest sprawdzany na serwerze.
- Przy konflikcie nazw przez SFTP z sudo F6 pozwala zastąpić plik, połączyć foldery, pominąć lub anulować. Między systemami plików program przygotowuje pełną kopię przed potwierdzeniem zapisu i usunięciem źródła. F2 odmawia zmiany na zajętą nazwę. Przy przerwaniu operacji wynik może podać ścieżkę roboczą na serwerze.
- Przy przenoszeniu między dyskiem a serwerem oraz między dwoma połączeniami sieciowymi Amiga FM porównuje stan źródła sprzed kopiowania z tym po zapisie na celu. Obejmuje to źródła lokalne i zdalne, również w trybie sudo. Po wykryciu zmiany albo błędu sprawdzenia program pomija usuwanie źródła. Kopię można znaleźć w panelu docelowym. Dla źródła sieciowego dokładność porównania zależy od metadanych zwróconych przez serwer.
- Przy przenoszeniu folderu między woluminami przez sudo sprawdzana jest także zawartość podfolderów. Ta weryfikacja korzysta z poleceń `find` i `od` po stronie serwera.
- Przy pobieraniu folderu przez SFTP z sudo program zachowuje pełne nazwy, w tym początkowe spacje. Uszkodzone dowiązanie symboliczne lub nazwa, której Windows nie może zapisać, przerywa operację z komunikatem. Źródło pozostaje na serwerze.
- F6 zatrzymuje przenoszenie między lokalizacjami, jeśli źródło na serwerze zawiera rozpoznane dowiązanie symboliczne. W obrębie tego samego serwera SFTP F6 może przenieść samo dowiązanie. Usuwanie przez SFTP usuwa dowiązanie i pozostawia jego cel. F5 może skopiować treść pliku wskazywanego przez dowiązanie SFTP. Kopiowanie drzewa zatrzymuje się na dowiązaniu do folderu i podaje jego nazwę.
- Przeglądanie, tworzenie i wypakowywanie archiwów wymaga dostępnego `7z.exe`. Przy braku programu Enter na archiwum pozostawia dotychczasową listę. Z archiwum tylko do odczytu można wypakować pliki, a Delete informuje o braku możliwości usunięcia.
- Shift+Enter otwiera listę aplikacji dla typu pliku. Cyfry od 1 do 9 od razu wykonują ponumerowany wybór. W Ustawieniach na karcie Dostępność opcja „Potwierdzaj wybór cyfrą klawiszem Enter” zmienia cyfrę w samo wskazanie. Tab lub strzałki przechodzą między opcjami, Enter zatwierdza, a Escape anuluje. Na liście wpisz początek nazwy lub inicjały, aby wskazać aplikację. Alt+S lub Shift+Tab przechodzi do pola szukania. Kolejne pytanie wymaga osobnego naciśnięcia. Przycisk z podkreśloną literą można też uruchomić przez Alt i tę literę.
- Ctrl+X wycina pliki, a Ctrl+Shift+V pozwala wybrać folder dla plików ze schowka. Gdy schowek nie zawiera plików, ten skrót wybiera folder do przeniesienia wskazania z panelu. Grupa kopiowania, przenoszenia i transferów do chmury jest w menu Plik i w menu kontekstowym. Po częściowym wklejeniu plików wyciętych w Eksploratorze lub Amiga FM można ponowić wklejenie pozostałych pozycji. Alt+Shift+C kopiuje pełną ścieżkę jako tekst.
- Przy `Ctrl+C` lub `Ctrl+X` na serwerze `Escape` przerywa oczekiwanie podczas sprawdzania źródła. Pobrana kopia zachowuje poprawną nazwę Windows. Poza Amiga FM pliki wycięte z serwera wklejają się jako kopie. Nowsza zawartość schowka pozostaje dostępna, jeśli skopiowano ją podczas przygotowania.
- Delete i F8 przenoszą pliki i foldery do Kosza Windows, jeśli jest dostępny. Oba skróty korzystają ze wspólnej opcji „Potwierdzaj przenoszenie plików do Kosza Windows”. Na tej samej karcie Operacje plikowe jest osobna, domyślnie włączona opcja „Potwierdzaj trwałe usuwanie plików” dla Shift+Delete i Shift+F8.
- Przy zwykłym wysyłaniu na serwer plik lub folder najpierw trafia pod nazwę roboczą. Nazwa docelowa pojawia się po pełnym zapisie. Po zerwaniu połączenia wynik może podać ścieżkę pozostałej pozycji roboczej. Ponowne przesłanie przerwanego pliku zaczyna się od początku.
- Przy wysyłaniu na WebDAV Amiga FM porównuje rozmiar pliku roboczego z rozmiarem źródła przed zapisaniem pod nazwą docelową. Gdy serwer zapisał mniej danych albo nadal przetwarza operację, wynik podaje przyczynę, a program zachowuje źródło.
- F6 z serwera – jeśli kopia jest już w folderze docelowym, a serwer nie potwierdzi usunięcia źródła, wynik informuje o zachowanej kopii. Sprawdź oba foldery przed ponowieniem. WebDAV zgłasza osobno oczekiwanie na usunięcie i częściowe usunięcie.
- Przy przenoszeniu folderu między lokalizacjami Amiga FM sprawdza jego zawartość jeszcze raz pod tymczasową nazwą na serwerze źródłowym. Jeśli wykryje zmianę, zachowuje dane i próbuje przywrócić pierwotną nazwę. Gdy nazwa jest już zajęta, wynik wskazuje ścieżkę roboczą.
- Lista WebDAV pokazuje właściwe nazwy plików i folderów, w tym polskie litery, spacje i dosłowny znak procentu. Ta sama nazwa jest używana przy kopiowaniu z serwera i zmianie nazwy.
- Ctrl+Z po F2 lub F6 na WebDAV – w bieżącej sesji przywraca poprzednią ścieżkę pliku po zmianie nazwy lub przeniesieniu na wolną ścieżkę w obrębie tego samego serwera. Dostępność zależy od potwierdzenia niezmienionej wersji przez serwer. Jeśli poprzednią ścieżkę zajęto albo plik zmienił się po operacji, cofanie zatrzymuje się i zachowuje istniejące dane.
- Podgląd tekstu, HTML, Markdown, DOCX lub odtwarzacz pod `F3`. `Shift+F3` włącza lub wyłącza automatyczny odsłuch w panelu i na liście wyników wyszukiwania. Strzałki zmieniają nagranie; przejście na katalog, inny typ pliku lub poza listę wyników zatrzymuje dźwięk.
- `Plik → Uruchom Amiga FM w trybie administratora` otwiera drugie okno za zgodą Windows (UAC). Aby uruchomić tylko wybrany program EXE lub instalator MSI, wybierz `Uruchom jako administrator` z jego menu kontekstowego. Podniesienie uprawnień Windows nie nadaje uprawnień na serwerach sieciowych.
- `Ctrl+H` otwiera wspólną historię ostatnio otwieranych plików dostępnych dla Windows.
- Podgląd multimediów strumieniuje z HTTP/HTTPS, FTP/FTPS i WebDAV, jeśli zasób nie wymaga hasła.
- Wyszukiwanie lokalne i rekurencyjne z wyrażeniami regularnymi.
- Przy wyszukiwaniu rekurencyjnym każdy wynik podaje folder względem miejsca rozpoczęcia wyszukiwania. NVDA odczytuje to przy przechodzeniu po liście, także przy powtarzających się nazwach.
- Lista lokalizacji zaczyna się od dysków. Pod nimi znajdują się zasoby sieciowe oraz „Ulubione pliki i foldery”, które otwierają tę samą listę co `Ctrl+D`.
- Obsługa archiwów i obrazów przez 7-Zip: otwieranie, wypakowywanie, dodawanie plików, usuwanie z archiwum.
- Tworzenie archiwów: `7z`, `zip`, `tar`, `tar.gz`, `tar.bz2`, `tar.xz`, `gzip`, `bzip2`, `xz`, `wim`.
  - W formularzu `Alt+R` wskazuje format, `Alt+N` przechodzi do nazwy, `Alt+U` potwierdza ustawienia, a `Alt+A` anuluje. Na rozwiniętej liście pierwsze `Escape` zwija listę i zachowuje poprzednią wartość.
  - GZIP, BZIP2 i XZ kompresują pojedynczy plik. Jeśli wybierzesz jeden z tych formatów dla folderu albo kilku plików, formularz zachowa nazwę i wróci do wyboru formatu.
- Odczyt wielu formatów, między innymi `rar`, `zipx`, `jar`, `apk`, `cab`, `iso`, `vhd`, `vhdx`, `vdi`, `vmdk`, `qcow2`, `dmg`, `squashfs`, `wim`, `swm`, `deb`, `rpm`.
- Tworzenie i sprawdzanie sum kontrolnych SHA-256.

## Synchronizacja folderów

Otwórz dwa różne foldery na dyskach lokalnych w lewym i prawym panelu. Jeden nie może być wewnątrz drugiego. Wyjdź z wyszukiwania, wyczyść filtry i poczekaj na wczytanie obu list. Polecenie jest dostępne także przy pustym folderze. Obejmuje całą zawartość obu katalogów, również elementy ukryte i puste podfoldery. Zaznaczenie nie ogranicza zakresu.

Ctrl+S – udostępnij wskazany plik w Windows.

Ctrl+Shift+S – otwórz „Synchronizuj foldery” z dowolnego panelu.

Ctrl+Shift+K – wyszukaj „Synchronizuj foldery” w palecie poleceń panelu.

Ctrl+F1 – włącz lub wyłącz objaśnianie skrótów panelu.

To samo polecenie znajdziesz w menu Plik i menu kontekstowym panelu. Skrót można zmienić w ustawieniach klawiatury.

### Jak porównać i uzgodnić foldery

1. W dwóch pustych folderach próbnych umieść po jednym pliku o różnych nazwach. Na początek użyj wyłącznie kopii testowych.
2. Otwórz „Synchronizuj foldery”. Fokus jest na liście „Kierunek”. Domyślnie wybrano „Dwustronnie”. W polu „Foldery obu paneli” sprawdź, który folder jest lewy, a który prawy.
3. Pozostaw usuwanie wyłączone. Wybierz „Porównaj”. Odczyt może potrwać, bo Amiga sprawdza treść plików. Samo porównanie nie zapisuje zmian w folderach ani w historii.
4. Przeczytaj podsumowanie, wiersze planu i szczegóły. Oba pliki powinny mieć przeciwne kierunki kopiowania. Przy dużej liczbie różnic dostępne są przyciski zmiany strony. Wykonanie obejmuje wszystkie strony planu. Aby wyłączyć z niego operację, wybierz „Pomiń pozycję” lub „Pomiń cały folder” na wierszu tworzenia albo usuwania folderu. Pominięcie pliku zabezpiecza przed usunięciem także jego folder. Wybierz „Uwzględnij ponownie”, aby przywrócić propozycję.
5. Wybierz „Wykonaj plan…”. W pytaniu o potwierdzenie domyślnie zaznaczone jest „Nie”. Po wybraniu „Tak” Amiga ponownie sprawdza stan folderów i dostępne miejsce.
6. Po zapisie Amiga sprawdzi zawartość obu folderów względem planu. Przy nieoczekiwanej zmianie wstrzyma zapis historii. Odczytaj wynik. Wybierz „Porównaj ponownie”. Po uzgodnieniu plików lista różnic powinna być pusta, a podsumowanie poda liczbę zgodnych pozycji.

Strzałka w górę – przejdź do poprzedniego kierunku lub wiersza.

Strzałka w dół – przejdź do następnego kierunku lub wiersza.

Tab – przejdź do kolejnej dostępnej kontrolki.

Shift+Tab – wróć do poprzedniej kontrolki.

Spacja – przełącz pole wyboru albo uruchom przycisk.

Enter – na liście planu przejdź do szczegółów pozycji.

F1 – otwórz pomoc w oknie synchronizacji.

Escape – zatrzymaj porównanie lub dalsze wykonywanie planu. W oknie potwierdzenia anuluj wykonanie. W bezczynnym oknie wróć do aktywnego panelu.

### Wybór kierunku i usuwanie

Dwustronnie – nowe pliki trafiają na drugą stronę. Gdy po poprzednim uzgodnieniu zmienisz tylko jedną kopię, to ona stanie się źródłem. Bez usuwania Amiga odtworzy brakującą niezmienioną kopię. Zaznaczenie „Przenoś usunięcia od ostatniej synchronizacji” pozwala usunąć pozostałą niezmienioną wersję, jeżeli była już wspólna.

Z lewego do prawego – lewy panel jest źródłem. Aktualizacja uzupełnia prawy folder i zachowuje pozycje występujące wyłącznie w nim.

Z prawego do lewego – źródłem jest prawy panel. Aktualizowany jest lewy folder.

Lustro – w trybie jednokierunkowym zaznacz opcję usuwania nadmiarowych pozycji w celu, jeśli potrzebujesz kopii jeden do jednego. Nawet przy pierwszym porównaniu w planie mogą się wtedy znaleźć usunięcia. Puste źródło może oznaczać usunięcie całej zawartości celu. Zawsze sprawdź liczbę usunięć i oba foldery. Zmiana kierunku wyłącza usuwanie.

### Konflikty, odzyskiwanie i ponowienie

Różne wersje bez historii lub niezależne zmiany wymagają decyzji. Wybierz wiersz „Konflikt, pomiń”, odczytaj rozmiary i daty, a następnie wybierz przycisk z kierunkiem. W trybie jednostronnym dostępna jest tylko decyzja zgodna z wybranym źródłem. „Pomiń konflikt” wycofuje wybór dla tej pozycji. Nierozstrzygnięte pozycje pozostają na miejscu. Przy pierwszym porównaniu identycznych plików można wybrać „Zapisz zgodny stan…”, aby ustalić punkt odniesienia do kolejnego przebiegu.

Zastąpienia i usunięcia – poprzednie wersje pozostają w oddzielnym katalogu dla danego przebiegu. Odczytaj jego ścieżkę w wyniku albo wybierz „Otwórz kopie w panelu”. Okno synchronizacji zostanie zamknięte. W aktywnym panelu zobaczysz kopie z ostatniego przebiegu, w którym je utworzono. Po ponownym otwarciu okna ten sam przycisk prowadzi do wszystkich przebiegów, jeśli zapisano kopie. Kopie zachowują układ podfolderów w części „Lewy” albo „Prawy”. Aby odzyskać dane, skopiuj wybraną wersję do osobnego folderu, sprawdź ją i dopiero potem przenieś w odpowiednie miejsce. Kopie zajmują miejsce do czasu ręcznego usunięcia. Historia porównań przechowywana jest oddzielnie od kopii, w lokalnym profilu.

Katalog odzyskiwania – %LOCALAPPDATA%\AmigaFmNative\Synchronizacja\Odzyskiwanie

Przerwanie lub błąd – już wykonane czynności pozostają. Sprawdź wynik, usuń przyczynę, na przykład zwolnij miejsce lub zamknij zajęty plik, i wybierz „Porównaj ponownie”. Powstanie nowy plan. Wcześniejsze decyzje w sprawie konfliktów i pominięć trzeba będzie podjąć na nowo. Przy niepełnym odczycie usuwanie zostaje wstrzymane. Niezależne operacje kopiowania mogą pozostać dostępne.

### Zakres

Amiga porównuje zawartość i dodatkowe strumienie plików, także gdy rozmiar i czas są takie same. Chroni pliki tylko do odczytu przed zastąpieniem i usunięciem. Pomija łącza, pliki zaszyfrowane w systemie Windows, niedostępne gałęzie i elementy oznaczone przez Windows jako wymagające pobrania. Pliki dostępne tylko online najpierw udostępnij lokalnie i zaczekaj na pobranie. Klient chmury może przekazać zmiany, w tym usunięcia, na pozostałe urządzenia. Wynik dotyczy lokalnej zawartości.

Ten wariant obsługuje zwykłe foldery na lokalnych dyskach Windows. Nie obsługuje bezpośrednio paneli FTP, SFTP, WebDAV, udziałów sieciowych, archiwów ani wirtualnych partycji. Nie odtwarza uprawnień, właściciela, wszystkich atrybutów ani struktury dowiązań. Zmiana nazwy może oznaczać nowy plik oraz osobną brakującą pozycję. Sprawdź raport pominięć przed uznaniem obu drzew za zgodne.

## Wymagania

- Windows 10 lub nowszy, 64-bit.
- NVDA jest opcjonalny, ale program ma dodatkowe komunikaty dla NVDA.
- Amiga FM szuka 7-Zip w standardowej lokalizacji Windows, w `PATH` i w swoim folderze narzędzi. W wariancie przenośnym pliki `7z.exe` i `7z.dll` umieść razem w `%LOCALAPPDATA%\AmigaFmNative\tools\7-Zip`.
- Do podglądu multimediów dołączone są 64-bitowe biblioteki `bass.dll` i pluginy `bass*.dll` w katalogu `x64`; build kopiuje je obok `amiga_fm.exe`.
- Jeśli BASS albo pluginy BASS nie obsłużą danego pliku video, program spróbuje bezokiennie użyć `ffplay.exe` albo `mpv.exe` z `PATH`.

Instalator zawiera aplikację, `nvdaControllerClient.dll`, dostępne biblioteki `bass*.dll` oraz FFmpeg i FFprobe 9.1 w folderze tools/ffmpeg i Pandoc 3.14 w katalogu `tools\pandoc`. 7-Zip nie jest dołączony do instalatora.

### Partycje bez litery i systemy uniksowe

Na liście lokalizacji lub po `Alt+F1` / `Alt+F2` wybierz **Partycje dysków, także ukryte**. Lista pojawi się w wybranym panelu, bez osobnego okna. Po wczytaniu kursor wskazuje pierwszą partycję albo komunikat „Nie znaleziono partycji dysków”. Wskaż partycję strzałkami i naciśnij **Enter**, aby zobaczyć jej pliki w tym samym panelu. **Tab** przechodzi do drugiego panelu również podczas wczytywania listy, a **Backspace** wraca z listy partycji do dysków. „Dane Linuksa” oznacza typ partycji, a nie rozpoznany system plików.

- **Odczyt i zapis przez sterownik**: Enter otwiera wolumin danych w wybranym panelu. Kopiowanie, przenoszenie, tworzenie i usuwanie działają tak samo jak na innym lokalnym dysku, z uprawnieniami nadanymi przez Windows i sterownik.
- **Przeglądanie bez sterownika**: panel pokazuje format, bieżącą ścieżkę i tryb dostępu. Obsługiwane rodziny to m.in. ext2/3/4, HFS+/HFSX, APFS i UFS1/UFS2; dostępność zależy od cech woluminu. Ustaw fokus **na** pliku lub folderze, naciśnij `Ctrl+C`, a potem `Ctrl+V` w Windows lub drugim panelu. `F5` kopiuje do drugiego panelu. Spacja zaznacza lub odznacza; `Ctrl+A` zaznacza wszystkie pliki i katalogi. Jeśli niczego nie zaznaczono, skrót działa na pozycji z fokusem. Escape i Backspace wracają poziom wyżej. Kopiowanie nie podąża za dowiązaniami.
- **Pełne operacje na ext4 w Windows x64**: zaznacz opcję **Zainstaluj bezpłatny Ext4Windows z WinFsp** w instalatorze Amiga FM. Pakiet [Ext4Windows 1.3.0](https://github.com/Mateuscruz19/Ext4Windows/releases/tag/v1.3.0) jest sprawdzany przez SHA-256. Jeśli oryginalny instalator leży obok instalatora Amiga FM, nie potrzeba internetu; w przeciwnym razie plik zostanie pobrany od dostawcy. Na liście partycji wybierz **Sterownik ext4 w Windows**, otwórz Ext4Windows i wskaż właściwą partycję. Domyślnie używaj odczytu. Do zapisu najpierw wykonaj kopię danych i całkowicie wyłącz Linuksa (bez hibernacji). Po zamontowaniu wybierz **przydzieloną literę** na liście dysków w Amiga FM. Możesz wtedy również zmieniać nazwy, przenosić i usuwać pliki. Przed restartem lub odłączeniem dysku odmontuj go w Ext4Windows. Amiga FM nie montuje automatycznie pierwszej znalezionej partycji, nie wyłącza zabezpieczeń Windows i nie usuwa wspólnego WinFsp przy odinstalowaniu. Przy wykryciu zewnętrznego sterownika wyłącza niezależny zapis surowy.
- **Dodawanie bez sterownika na ext4 (testowe)**: wejdź do katalogu docelowego. `Ctrl+V` wkleja kopie plików i folderów ze schowka; `F7` tworzy nowy katalog. Po sprawdzeniu celu wybierz **Zapisz**. Program nie nadpisuje istniejących nazw i nie usuwa źródeł. Operacja jest najpierw przygotowywana w pliku tymczasowym na Windows i odczytywana niezależnym czytnikiem; konflikt lub anulowanie na tym etapie nie zmienia partycji. Po rozpoczęciu zatwierdzania nie odłączaj dysku. Dziennik tymczasowy jednej operacji może mieć do 4 GiB; przy większym transferze użyj sterownika. Nowe elementy mają właściciela i grupę katalogu docelowego oraz prywatne uprawnienia (pliki `0600`, katalogi `0700`).
- Ten tryb zapisu wymaga uprawnień administratora, całkowicie wyłączonego Linuksa (bez hibernacji), niezamontowanej partycji danych GPT i wyłącznej blokady Windows. Przygotuj kopię zapasową. Obsługiwane są czyste ext4 z blokami 4 KiB, wewnętrznym dziennikiem, sumami metadanych i obsługiwanymi flagami. Brak blokady, żądanie odtworzenia dziennika, szyfrowanie lub nieobsługiwana cecha uniemożliwiają zapis. Amiga FM nie wymusza odmontowania ani nie naprawia systemu plików.
- **EFI i odzyskiwanie**: dostęp wyłącznie przez czytnik, bez zapisu. Partycje zarezerwowane, wymiany i rozpoznane kontenery bez samodzielnego systemu plików są opisane, ale nie można do nich wejść.
- **WSL**: ostatnia pozycja pozwala przejść do plików już uruchomionej dystrybucji. Obowiązują uprawnienia jej użytkownika i tryb zamontowania systemu plików. Nie daje to automatycznie dostępu do osobnej partycji Linuksa na dysku startowym Windows.

Do zmiany istniejących plików, przenoszenia lub usuwania na ext4 oraz do zapisu na pozostałych formatach potrzebny jest zgodny sterownik lub dostęp przez system, w którym wolumin jest zamontowany do zapisu. **Nie formatuj partycji**, jeżeli Windows uzna ją za nierozpoznaną. [Ograniczenia podłączania dysków do WSL](https://learn.microsoft.com/windows/wsl/wsl2-mount-disk).

### Archiwa i wypakowywanie

- `Alt+F5` – spakuj wskazane pliki lub foldery. W oknie wybierz nazwę, format i kompresję. Po zapisaniu archiwum fokus pozostaje w tym samym panelu. Jeśli archiwum zapisano poza folderem źródłowym, kursor nadal wskazuje źródło.
- `Alt+F9` – wypakuj wskazane archiwum lub pozycje z otwartego archiwum do lokalnego folderu drugiego panelu. Program podaje źródło i cel przed potwierdzeniem.

`F7` – utwórz pusty folder w bieżącym miejscu w zapisywalnym archiwum ZIP, 7z, TAR lub WIM. Wpisz nazwę i zatwierdź Enterem. Przy zajętej nazwie Amiga podaje przyczynę i zachowuje archiwum. Escape zamyka okno nazwy lub przerywa przygotowanie aktualizacji. Po zapisie lista wskazuje nowy folder.

- `F2` – zmień nazwę pliku lub folderu w zapisywalnym ZIP, 7z, TAR albo WIM. Jeśli pominiesz rozszerzenie pliku, domyślnie pozostanie ono bez zmian. Amiga przenosi wpisy wewnątrz folderu pod nową ścieżkę. Zajęta nazwa zatrzymuje zmianę.
- `Delete`, `F8`, `Shift+Delete` lub `Shift+F8` – otwórz „Usuń z archiwum” z nazwami wybranych pozycji i nazwą archiwum. Enter zatwierdza, Escape anuluje. Cyfry działają zgodnie z ustawieniem potwierdzania.
- `Ctrl+Z` – cofnij utworzenie folderu, zmianę nazwy lub usunięcie wpisów w bieżącej sesji. Amiga przywraca poprzednią wersję archiwum po sprawdzeniu, czy od operacji plik się zmienił.

- Tworzenie – 7z, ZIP, TAR, TAR.GZ, TAR.BZ2, TAR.XZ, WIM oraz GZIP, BZIP2 i XZ dla pojedynczego pliku.
- Aktualizowanie – zapisywalne archiwa 7z, ZIP, TAR i WIM.
- `F5` lub `F6` z lokalnego panelu do otwartego archiwum – kopiuje lub przenosi do folderu wskazanego w drugim panelu. Jeśli źródło zmieni się w trakcie pakowania, `F6` pozostawia je na dysku i podaje wynik.
- `Ctrl+Z` po `F5` lub `F6` do otwartego ZIP, 7z, TAR lub WIM – przywróć poprzednią wersję archiwum. Po `F6` wracają również przeniesione pliki i foldery. Amiga zachowuje ich oryginały w folderze roboczym na tym samym dysku do czasu cofnięcia lub zakończenia sesji. Zajęta dawna nazwa albo zmienione archiwum wstrzymuje cofnięcie.
- `F6` z otwartego ZIP, 7z, TAR lub WIM – przenieś wybrane pliki i foldery do lokalnego folderu drugiego panelu. Wpisy znikają z archiwum po sprawdzeniu zapisanych kopii. Pominięte pozycje pozostają w archiwum. Przy przerwaniu przed podmianą archiwum zachowuje wszystkie wpisy, a już zapisane kopie pozostają w miejscu docelowym.
- `Ctrl+Z` po takim przeniesieniu – przywróć dokładną poprzednią wersję archiwum i przenieś zapisane kopie do Kosza Windows. Po wybraniu „Zastąp” wróci też poprzednia pozycja docelowa, jeżeli jest w Koszu. Cofanie jest dostępne w bieżącej sesji programu dla folderu docelowego z dostępnym Koszem Windows. Zmiany w archiwum lub zapisanych kopiach wstrzymują cofnięcie. Poprzednia wersja archiwum zajmuje miejsce obok archiwum do czasu cofnięcia lub usunięcia wpisu z historii sesji.
- `Escape` podczas dodawania do archiwum – anuluje zapis przed podmianą. Amiga FM przygotowuje wynik jako osobny plik obok archiwum. Zmiana archiwum przez inną aplikację w trakcie pakowania wstrzymuje podmianę.
- Odczyt i wypakowywanie – także rozpoznawane przez zainstalowany 7-Zip archiwa RAR i CAB oraz obrazy ISO i dysków. Dostępność zależy od formatu i wersji 7-Zip.
- GZIP, BZIP2 i XZ – panel pokazuje nazwę pliku używaną przez 7-Zip przy wypakowywaniu, także dla strumieni bez zapisanej nazwy.
- `Enter` – wejdź do katalogu w archiwum. `Backspace` wraca do folderu nadrzędnego. `F5` wypakowuje wskazany katalog, także pusty, do drugiego panelu.
- `Enter` na pliku otwiera tymczasową kopię w aplikacji Windows. Amiga FM usuwa niezmienioną kopię kilkanaście sekund po tym, jak aplikacja przestanie jej używać. Jeśli aplikacja nie trzyma pliku otwartego, jak Notatnik, kopia znika przy następnym uruchomieniu Amiga FM. Kopia zapisana w innej aplikacji zostaje na dysku. Tak samo działają kopie plików otwartych z serwera. `Shift+Enter` pozwala wybrać aplikację, a `Ctrl+Enter` używa szybkiej aplikacji dla typu pliku.
- `F4` – zapisz kopię z archiwum pod wybraną wolną ścieżką i otwórz ją w przypisanym edytorze. Kopia zachowuje rozszerzenie źródła. Edytor zapisuje zmiany w wybranym pliku.
- `Escape` – anuluj wypakowywanie. Przy wypakowaniu do nowego folderu program tworzy go po przygotowaniu całej zawartości. Przy wypakowaniu do istniejącego folderu wynik podaje zapisane i pominięte pozycje, również po anulowaniu.
- „Połącz podzielone archiwum” w menu Plik i palecie – zaznacz części spacją i wpisz wolną nazwę pliku wynikowego. Jeśli nazwa jest zajęta, program wraca do jej pola. Wynik pojawia się po połączeniu wszystkich części. `Escape` anuluje łączenie.

Gdy brakuje 7-Zip, polecenia tworzenia i wypakowywania są niedostępne. Sumy SHA-256 działają niezależnie.

F1 i paleta Ctrl+Shift+K pokazują w danym panelu dostępne polecenia pakowania i wypakowywania. Polecenia są też w menu Plik i menu kontekstowym.

- „Utwórz sumę kontrolną SHA-256” w menu Plik i palecie – zapisz sumy zaznaczonych plików. Przy zajętej nazwie klawisz `1` wskazuje zapis pod inną nazwą, a `Enter` otwiera pole nazwy. Zastąpienie jest dostępne po wybraniu „Zastąp”, gdy istniejący plik sum jest poza zaznaczonymi danymi. `Escape` anuluje pytanie.
- „Sprawdź sumę kontrolną SHA-256” – zaznacz plik `.sha256` lub plik z przypisaną sumą o nazwie `nazwa-pliku.sha256`. Jeśli zapisano sumy pod inną nazwą, wskaż ten plik `.sha256` bezpośrednio.

## Edycja plików na NAS

- `Ctrl+L` – otwórz udział SMB, podając ścieżkę w rodzaju `\\serwer\udzial`. Enter otwiera plik w domyślnej aplikacji Windows, a jej polecenie zapisu działa bezpośrednio na udziale. Blokady i dostęp do dokumentu zależą od serwera oraz edytora.
- `Enter` – w profilu WebDAV przez HTTPS otwórz roboczą kopię dokumentu, np. TXT, Markdown, DOCX albo XLSX. Zapisuj w edytorze jak zwykle. Przy obsłudze silnego znacznika wersji przez serwer Amiga FM wysyła zmiany w tle. Gdy plik na serwerze zmienił się albo został usunięty, lokalna kopia pozostaje dostępna. Przy ponownym otwarciu nowsza wersja z serwera pojawia się w osobnej kopii.
- `F4` – otwórz dokument WebDAV w przypisanym edytorze. `Ctrl+Enter` – otwórz go w szybkiej aplikacji. `Shift+Enter` – wybierz aplikację dla dokumentu pod kursorem. Wszystkie trzy polecenia otwierają tę samą kopię roboczą co Enter. Zapis korzysta z tej samej kontroli wersji na serwerze.
- Dla pozostałych plików na SFTP, FTP, FTPS, WebDAV, HTTP, HTTPS i NFS `Shift+Enter` wybiera aplikację, a `Ctrl+Enter` otwiera tymczasową kopię w szybkiej aplikacji. `F4` zapisuje kopię pod wskazaną wolną ścieżką i otwiera ją w edytorze. Amiga proponuje folder drugiego panelu dostępny w Windows lub folder Pobrane. Zmiany zapisują się w lokalnym pliku.
- „Kopie robocze WebDAV” w menu Plik, palecie i pomocy – odszukaj lokalne kopie, także po restarcie i bez dostępu do serwera. Na liście Enter wskazuje plik w panelu, F1 pokazuje klawisze, a Escape zamyka listę. Aby wznowić wysyłanie do pierwotnego zasobu po zamknięciu programu, otwórz ponownie oryginał na serwerze.
- `Alt+B` na kopii w konflikcie – „Zapisz obie kopie”. Gdy właściwe połączenie WebDAV jest dostępne, podaj osobną nazwę w folderze oryginału. Serwer publikuje kopię tylko pod wolną nazwą. Możesz ponowić próbę, jeśli nazwa jest już zajęta. Lokalna kopia pozostaje dostępna.

Kopie pozostają w profilu Windows, w folderze `%LOCALAPPDATA%\AmigaFmNative\WebDAV`. Program sam ich nie usuwa. Niepotrzebną kopię usuń w panelu, tak jak każdy plik. Enter na liście kopii pokazuje jej plik.

## HTTP i HTTPS

Zasoby HTTP/HTTPS służą do przeglądania publicznych listingów katalogów, na przykład stron typu `Index of /pliki/` z Apache albo Nginx. Można wchodzić w podkatalogi, otwierać pliki i kopiować je na dysk lokalny albo do innego obsługiwanego zasobu. Protokół HTTP/HTTPS w tej aplikacji jest tylko do odczytu, więc tworzenie katalogów, usuwanie, zmiana nazwy i kopiowanie do takiego zasobu nie są dostępne.

Parser obsługuje klasyczne listingi tekstowe oraz proste tabele HTML z rozmiarem pliku w osobnej kolumnie.

## Instalacja

Pobierz najnowszy plik `AmigaFM-Setup-*.exe` z sekcji Releases i uruchom instalator. Program jest instalowany w `Program Files`, więc instalator poprosi o uprawnienia administratora. Instalator tworzy skrót w menu Start i ikonę na pulpicie.

## Skróty klawiaturowe

- `Tab` lub `Shift+Tab` przełącza fokus między listami plików. Nazwa pola filtra jest odczytywana przy wejściu do niego przez `Ctrl+K`.
- `Enter`: otwiera plik, katalog, archiwum lub zasób.
- `Backspace`: katalog nadrzędny.
- `Space`: zaznacza lub odznacza bieżący element.
- `Ctrl+A`: zaznacza wszystko.
- Ctrl+C – kopiuj widoczne zaznaczenie lub wskazaną pozycję.
- Ctrl+X – wytnij widoczne zaznaczenie lub wskazaną pozycję.
- Ctrl+V – wklej do folderu w aktywnym panelu.
- `F2` – zmień nazwę pliku lub folderu. Pole „Nowa nazwa” zawiera dotychczasową nazwę wraz z rozszerzeniem. Kursor jest na początku. Wpisz prefiks, aby dopisać go przed nazwą.
- `Ctrl+A` – w polu zmiany nazwy zaznacz całość razem z rozszerzeniem, aby zastąpić cały tekst. Po wpisaniu samej nazwy program domyślnie dopisze poprzednie rozszerzenie pliku. Podanie innego rozszerzenia zmienia je bez konwersji zawartości.
- `Enter` – zatwierdź zmianę nazwy.
- `Escape` – anuluj zmianę nazwy.
- `F7` – utwórz folder. Fokus trafia do pola „Nazwa folderu”.
- `F3` – otwórz podgląd dokumentu, tekstu lub odtwarzacz wskazanego pliku.
- `Shift+F3` – włącz lub wyłącz odtwarzanie multimediów w tle.
- `F4` – otwórz plik w edytorze przypisanym do rozszerzenia. Przy pierwszym użyciu wybierz edytor.
- `Shift+F4` – utwórz plik tekstowy. Domyślnie program otwiera go w edytorze. Bez rozszerzenia w nazwie dodaje `.txt`.
- `Shift+Enter` – wybierz aplikację z listy Amiga FM i otwórz w niej plik.
- `Ctrl+Enter` – otwórz w szybkiej aplikacji. Przy pierwszym użyciu wybierz aplikację dla tego typu pliku.
- `Ctrl+Shift+Enter` – otwórz okno „Otwórz za pomocą” systemu Windows.
- Klawisz Menu kontekstowe lub `Shift+F10` – otwórz menu Amiga FM. Na jego końcu znajdziesz „Menu kontekstowe Windows”, jeśli działa dla wskazanego pliku lub folderu. `Ctrl+Shift+F10` otwiera je bezpośrednio. Przy jednym pliku lub folderze „Zmień nazwę” otwiera pole edycji Amiga FM.
- `Alt+Shift+C` – kopiuj ścieżkę wskazanej lub zaznaczonych pozycji jako tekst, po jednej ścieżce na wiersz. Po zapisaniu do schowka Amiga krótko potwierdza skopiowanie.
- `Shift+strzałka w górę lub w dół` – zaznacz zakres w panelu. Cofnięcie w stronę początku zakresu odznacza pozycje dodane w tym zakresie. Spacja nadal zmienia zaznaczenie pojedynczej pozycji.
- `Ctrl+Shift+C` – kopiuj wskazane lub oznaczone pozycje do wybranego folderu.
- `Ctrl+S` – otwórz panel udostępniania Windows dla wskazanego pliku. W panelu można wybrać aplikację albo anulować.

Systemowe „Otwórz za pomocą” i udostępnianie korzystają z pulpitu, który w danej chwili odbiera klawiaturę. Podczas oczekiwania na systemowy wybór aplikacji możesz dalej pracować w panelach albo użyć listy aplikacji Amiga FM. Domyślne przypisanie listy to `Shift+Enter`. Przy ponownym wywołaniu „Otwórz za pomocą” program podpowie skrót zapisany w ustawieniach albo nazwę polecenia w menu i palecie. Gdy plik jest gotowy do udostępnienia, Amiga FM odczytuje jego nazwę.
- `Ctrl+Shift+V` – wybierz folder dla plików ze schowka. Po skopiowaniu okno ma tytuł „Kopiuj do”, a po wycięciu „Przenieś do”. W konflikcie nazw „Wykonaj dla wszystkich” pozwala pominąć kolejne kolizje, zastąpić pliki albo zachować obie wersje w bieżącym transferze. „Pomiń wszystkie” nadal przenosi lub kopiuje pliki o wolnych nazwach.
- `F5`, `F6` – kopiuj lub przenieś do drugiego panelu. Tytuł potwierdzenia podaje nazwy lub liczbę pozycji i pełną ścieżkę celu. Fokus trafia na „Wykonaj, 1”. `Enter` zatwierdza, a `Escape` anuluje. Gdy sprawdzanie źródła trwa dłużej, `Escape` przerywa też przygotowanie.
  Jeśli F6 zapisze kopię, a lokalne źródło zmieni się w trakcie, wynik podaje, że kopia jest już w folderze docelowym i przenoszenie pozostało nieukończone. Po wyborze „Zachowaj obie wersje” wynik podaje nową nazwę kopii.
- Przy konflikcie nazwy w folderze dostępnym przez Windows wybierz „Zachowaj obie wersje”, aby dodać numer do nazwy zapisywanej pozycji, np. `Plan (2).md`. To domyślny wybór po naciśnięciu Entera na opisie konfliktu. Na serwerze domyślny jest przycisk „Pomiń”, a „Zastąp” trwale usuwa plik z serwera.
- Gdy w miejscu docelowym jest folder o tej samej nazwie, wybierz „Połącz foldery”. Pozycje, które są tylko w folderze docelowym, zostają. O pliki o takich samych nazwach program pyta osobno. Przy przenoszeniu folder źródłowy znika dopiero po przeniesieniu całej zawartości. Jeśli w czasie przenoszenia połączysz choć jeden folder, całej operacji nie można cofnąć przez `Ctrl+Z`.
- `Ctrl+N` lub `F7` – utwórz nowy katalog.
Nowe pliki w folderach lokalnych trafiają automatycznie na miejsce zgodne z sortowaniem. Dotyczy to obu paneli. Kursor zostaje na dotychczasowym pliku. Filtr i zaznaczenia pozostają aktywne. Gdy plik pod kursorem zniknie, fokus przechodzi do sąsiedniej pozycji. Aktualizacja w tle nie ogłasza ponownie zawartości folderu. Nie obejmuje archiwów, serwerów i wyników wyszukiwania.

- Ctrl+przecinek – na karcie „Operacje plikowe” włącz lub wyłącz opcję „Automatycznie odświeżaj lokalne foldery po zmianach w innych programach”. Domyślnie jest włączona.
- Ctrl+R – odśwież aktywny panel ręcznie.
- F12 – odśwież aktywny panel ręcznie.

Strzałka w lewo – sprawdź liczbę znaków i wyrazów w dokumencie lub w folderze. W folderze najpierw usłyszysz liczbę sprawdzonych dokumentów, na przykład „2 dokumenty, 17 znaków, 4 wyrazy”. Liczba znaków uwzględnia spacje. Gdy nie uda się sprawdzić wszystkich dokumentów, usłyszysz informację o wyniku częściowym.

W szczegółach pliku domyślnie usłyszysz jego rozmiar tylko raz. Aby sprawdzić również miejsce faktycznie zajęte na dysku, otwórz ustawienia, kartę „Odczyt”, grupę „Szczegóły pliku na żądanie” i włącz „Miejsce na dysku, gdy różni się od rozmiaru”. Wcześniejszy domyślny układ zostanie zmieniony raz. Własny układ pól pozostanie bez zmian.
- `Ctrl+F1` – włącz lub wyłącz tryb pomocy klawiaturowej. Klawisze w trybie pomocy zapowiadają działanie. Escape wyłącza tryb.
- `F1` – pokaż listę dostępnych skrótów. Możesz filtrować listę po nazwie działania lub kombinacji klawiszy.
- `F11` – sprawdź dostępność aktualizacji Amiga FM. Instalator automatycznie wymienia również dołączone FFmpeg, FFprobe i Pandoc. Instalacje systemowe pozostają bez zmian.
- `Ctrl+F11` – aktualizuj narzędzia multimedialne w tle.
- `Ctrl+przecinek` – otwórz Ustawienia. Na karcie „Skróty klawiszowe” można zmienić przypisania.
- `Ctrl+Shift+K` – otwórz paletę poleceń. Wpisz nazwę, skrót lub fragment opisu i przejdź strzałką w dół na listę. Enter lub Alt+W wykonuje polecenie. Alt+S wraca do szukania, a Escape zamyka paletę.
- `Ctrl+K` – filtruj nazwy na wczytanej liście aktywnego panelu. Enter lub strzałka w dół wraca do wyników. Escape anuluje edycję i przywraca poprzedni filtr.
- `Alt+Shift+F` – pokaż szybkie filtry panelu. „Zmień przypisania cyfr…” pozwala wybrać cyfrę, zmienić jej filtr albo utworzyć własny filtr z nazwy, maski lub wyrażenia regularnego. Przypisanie filtru zajmującego już inną cyfrę zamienia oba przypisania.
- Alt+Shift+1 – dokumenty.
- Alt+Shift+2 – pliki audio.
- Alt+Shift+3 – obrazy.
- Alt+Shift+4 – aplikacje.
- Alt+Shift+5 – tylko pliki o rozszerzeniu pozycji pod kursorem.

Cyfry od 6 do 9 są początkowo wolne. Możesz zmienić przypisania szybkich filtrów. Korzystają z nich oba panele i listy wyników, historii, zmienionych oraz odłożonych plików.
- `Alt+Shift+0` – wyczyść filtr aktywnego panelu. Escape na liście plików pozostawia filtr.
- `Ctrl+D` – otwórz listę ulubionych plików i folderów.
- `Ctrl+Shift+D` – dodaj wskazany plik lub folder do ulubionych. Na pozycji już zapisanej usuń jej wpis i zwolnij przypisaną cyfrę. Na liście `Ctrl+D` ten sam skrót usuwa wpis, podobnie jak `Delete`. Pliki i foldery pozostają na dysku.
- Ctrl+Shift+0 – otwórz ulubione przypisane do zera w górnym rzędzie klawiatury. Na liście plików skrót działa także wtedy, gdy Windows pomija zwykłe zdarzenie zera. Przytrzymanie klawisza nie powtarza polecenia. W pomocy klawiatury usłyszysz opis.
- `Ctrl+Shift+1` do `Ctrl+Shift+0`, `Ctrl+Shift+minus` i `Ctrl+Shift+równa się` – przejdź do ulubionego przypisanego do jednego z 12 klawiszy w górnym rzędzie. Przy folderze Amiga podaje jego nazwę i wybiera pierwszą właściwą pozycję. W pustym folderze wybiera „Pusty folder”.
- `Ctrl+Shift+lewy Alt+cyfra` – przypisz wskazany plik lub folder do cyfry od 0 do 9.

Skróty Ulubionych działają w obu panelach oraz przy aktywnym filtrze. Dodaj lewy Alt do skrótu przejścia, aby przypisać wskazany plik lub folder. Na liście `Ctrl+D` te same kombinacje przypisują wskazany wpis i przechodzą do zapisanej pozycji.

Ulubione zachowują własną nazwę i przypisany skrót po przeniesieniu między folderami Windows albo zmianie nazwy w Amidze. Obejmuje to zakładki do plików i folderów wewnątrz przeniesionej pozycji. Ctrl+Z aktualizuje ścieżki podczas cofania operacji. Po połączeniu wpisów o tej samej ścieżce na liście pozostaje skrót przenoszonej pozycji, jeśli był przypisany. Cofnięcie przywraca oba wpisy i wcześniejsze przypisania, o ile klawisze są nadal dostępne.

Po `Ctrl+D` fokus jest na pierwszym wpisie. NVDA czyta „Sideload, 1” dla folderu z domyślnym przypisaniem do jedynki albo samą nazwę dla wpisu bez skrótu. Po włączeniu dodatkowych komunikatów w Dostępności tytuł listy to „Ulubione”. „Zarządzaj…” → „Skrót…” pokazuje 12 klawiszy i ich zajętość. Po zwolnieniu skrótu wpis pozostaje w Ulubionych.
- `Ctrl+L` lub `Alt+D` – wpisz ścieżkę folderu albo pliku. Dla pliku panel otwiera folder zawierający plik i wskazuje go na liście.
- `Alt+F1` – wybierz dysk lewego panelu.
- `Alt+F2` – wybierz dysk prawego panelu.
- `Alt+strzałka w lewo` lub `Alt+strzałka w prawo` – przejdź wstecz lub dalej w historii aktywnego panelu.
- Gdy Amiga przenosi folder lub zmienia jego nazwę, otwarty w nim panel podąża za nową ścieżką. Zachowuje podfolder, wskazany plik i filtr. Historia przejść oraz cofnięcie przez Ctrl+Z uwzględniają zmianę ścieżki.
- Strzałka w lewo – w szczegółach folderu usłyszysz sam czas, na przykład „45:20”. Jeżeli pomiar jest niepełny, po wyniku usłyszysz „czas częściowy” i informację o pominiętych nagraniach.
- Strzałka w prawo – w obu panelach wybierz aplikację dla pliku pod kursorem. Gdy wybór aplikacji jest niedostępny, fokus zostaje w tym samym panelu.
- Tab – przełącz panel.
- Shift+Tab – przełącz panel w odwrotnym kierunku.
- Alt+Góra – przejdź do poprzedniej widocznej zaznaczonej pozycji. Gdy w panelu nie ma zaznaczeń, przejdź do folderu nadrzędnego.
- Alt+Dół – przejdź do następnej widocznej zaznaczonej pozycji.
- Backspace – przejdź do folderu nadrzędnego także przy zaznaczonych plikach.

Skoki działają też na listach plików w historii, wynikach wyszukiwania, obserwowanych folderach, plikach nowych i zmienionych oraz odłożonych. Zachowują zaznaczenia i nie przeskakują z końca listy na początek. Na karcie „Odczyt” skróty z klawiszem Alt nadal przesuwają pola w wybranej kolejności.
- `Alt+Enter` – pokaż właściwości wskazanego pliku, folderu lub dysku. Na liście lokalizacji Windows pokazuje w nich pojemność dysku i wolne miejsce.
- Strzałka w lewo na pliku – odczytaj wartości, takie jak „12,4 MB”, „48 na 27 pikseli” lub „520 znaków”. Dla lokalnych plików dostępne są też miejsce na dysku i parametry audio. Strzałka w lewo podaje liczbę znaków ze spacjami oraz wyrazów w tekście, treści DOCX i rozdziałach EPUB. W PDF liczy odczytany tekst i informuje o OCR lub nieodczytanych stronach. Dla zwykłego tekstu liczy końce wierszy i pomija BOM.
- Strzałka w lewo na lokalnym pliku EXE – odczytaj firmę wpisaną w metadanych, podpisującego i wynik lokalnej weryfikacji Authenticode. Amiga rozróżnia podpis osadzony, podpis katalogowy Windows, brak podpisu i błąd weryfikacji. Naciśnięcie nie uruchamia pliku. Podpis jest sprawdzany na żądanie, także w listach wyników z tym skrótem.
- Shift+Enter – wybierz aplikację do otwarcia pliku pod kursorem. Wybór dotyczy bieżącego pliku nawet wtedy, gdy zaznaczono inne pliki.
- Escape – zamknij listę aplikacji i wróć do pliku.
- Strzałka w lewo – z listy aplikacji wróć do pliku.
- `Delete`: usuwanie.
- `Ctrl+F`: wyszukiwanie.
- Klawisz Menu kontekstowe, `Shift+F10` albo `Ctrl+M` – menu kontekstowe Amiga FM.
- Lewy `Alt` albo `F10`: menu główne.
- `Page Up` i `Page Down` – przejdź w górę lub w dół o liczbę wierszy mieszczących się w panelu. W oknach wyboru klawisze przewijają listę stronami.
- `Home` i `End` – przejdź do pierwszej lub ostatniej pozycji listy.
- `Escape`: wyjście z wyników wyszukiwania albo zamknięcie dialogu.
- `Alt+F4`: zamknięcie programu z potwierdzeniem.

Na liście plików możesz wpisać początek nazwy lub inicjały jej wyrazów. Na przykład `not` prowadzi do „Notacja matematyczna”, a `nm` wyszuka też nazwy takie jak „Najlepsza matematyka”. Jeżeli po `g` wpiszesz szybko `n`, a `gn` nie pasuje do nazwy ani inicjałów, program od razu szuka od `n`. Powtórzenie pasującej sekwencji przechodzi do następnego dopasowania w kolejności panelu. Działają również jednakowe inicjały, np. `mm` dla „Mapa miasta” i „Matematyka maturzysty”. Kolejne naciśnięcie tej samej litery przechodzi po nazwach zaczynających się na nią, jeśli podwójna litera nie ma dopasowań. Po krótkiej pauzie w pisaniu, około 100 ms, kursor przechodzi na końcowe dopasowanie i NVDA odczytuje je z listy. Strzałka albo polecenie plikowe może od razu użyć znalezionej pozycji. Oznaczenia plików zostają zachowane. Wbudowane listy wyboru, w tym ulubione, historia, wyniki wyszukiwania, aplikacje i cele kopiowania, stosują tę samą nawigację. Aby zawęzić listę, przejdź do pola filtrowania przez `Alt+S`. W listach z ponumerowanymi opcjami cyfry nadal wybierają opcje. `Ctrl+F` otwiera wyszukiwanie plików według wzorca.

- `Ctrl+strzałka w górę` – przejdź do poprzedniego widocznego pliku o tym samym rozszerzeniu.
- `Ctrl+strzałka w dół` – przejdź do następnego widocznego pliku o tym samym rozszerzeniu. Wielkość liter nie ma znaczenia. Z pliku bez rozszerzenia przejdziesz do kolejnego pliku bez rozszerzenia. Na końcu listy fokus pozostaje na bieżącym pliku.

Tryb pomocy klawiaturowej, lista skrótów i paleta są również dostępne w menu Pomoc. Na przykład włącz `Ctrl+F1` i naciśnij `F5`, aby usłyszeć opis kopiowania do drugiego panelu. Wyłącz pomoc klawiszem Escape. Następnie w palecie wpisz „odśwież” i wybierz polecenie z listy.

W palecie wpisz „zarzadzaj aplikacjami”, aby znaleźć „Otwórz w aplikacji z listy Amiga FM” dla wskazanego pliku. Paleta uwzględnia polskie znaki także wtedy, gdy wpiszesz litery bez ogonków. Najpierw pokazuje dopasowania w nazwie lub skrócie, potem wyniki znalezione w opisie. Hasło „sortuj rozmiar” pokazuje dostępne kierunki sortowania według rozmiaru.

`Ctrl+Z` w panelu – cofnij ostatnią obsługiwaną zmianę nazwy, przeniesienie, kopiowanie lub przeniesienie do Kosza w bieżącej sesji. Działa dla lokalnych plików i folderów, także po wklejeniu ze schowka. Cofnięcie kopiowania przenosi nowe kopie do Kosza Windows, również po wyborze „Zachowaj obie wersje”. Przed cofnięciem Amiga sprawdza komplet kopii wraz z zawartością folderów. Zmiany w kopii blokują operację. Przywracanie z Kosza wraca do folderu źródłowego i wymaga wolnej nazwy. Przy cofnięciu zmiany nazwy albo przeniesienia Amiga sprawdza poprzednie ścieżki. Gdy okno konfliktu informuje o zachowaniu poprzedniej wersji w Koszu, `Ctrl+Z` cofa lokalną kopię lub przeniesienie i przywraca zastąpioną pozycję. Przywrócenie wymaga obecności poprzedniej wersji w Koszu Windows.

`Ctrl+Z` po `F7` lub `Shift+F4` przenosi nowo utworzony pusty folder albo plik do Kosza Windows. Amiga sprawdza tożsamość pozycji i zgłasza odmowę, jeśli zawiera dane lub została zastąpiona. Cofanie jest dostępne w bieżącej sesji w lokalnych folderach z obsługą Kosza.

Kopiowanie plików i folderów między lokalizacjami obsługiwanymi przez Windows zachowuje dodatkowe strumienie NTFS, w tym informacje o strefie pochodzenia pobranych plików. Przy cofaniu kopii Amiga bierze pod uwagę także zmiany w jej strumieniach.

### Sortowanie paneli

- `Ctrl+F3` – sortuj według nazwy.
- `Ctrl+F4` – sortuj według rozszerzenia.
- `Ctrl+F5` – sortuj według daty modyfikacji.
- `Ctrl+F6` – sortuj według rozmiaru.

Na karcie „Ogólne” w ustawieniach (Ctrl+przecinek) znajdziesz domyślnie włączoną opcję „Zachowaj rozszerzenie pliku, jeśli pominięto je podczas zmiany nazwy”. Wyłącz ją, jeśli chcesz usuwać rozszerzenia przez F2. Wtedy wpisanie „Audycja” zamiast „Próba.MP3” da plik „Audycja” bez rozszerzenia.

Rozszerzenie jest częścią pełnej nazwy pliku. Zasada zachowania rozszerzenia podczas zmiany nazwy działa niezależnie od opcji „Pokaż typ elementu” i ustawień Eksploratora Windows. Przy włączonej opcji po zmianie „Próba.MP3” na „Audycja” powstanie „Audycja.MP3”. Folderom i plikom bez rozszerzenia program nic nie dopisuje. Menu Widok pozwala dodatkowo włączyć „Pokaż typ elementu”, „Pokaż datę utworzenia” i „Pokaż datę modyfikacji”. Te ustawienia decydują o treści wierszy. Sortowanie ustala ich kolejność.

Wybór innego kryterium zaczyna od kierunku rosnącego. Wybór bieżącego kryterium odwraca kierunek. Menu Widok pozwala wskazać kierunek wprost i sortować również według typu pliku lub daty utworzenia. Oba panele używają wspólnej kolejności z zachowaniem filtru, zaznaczeń i wskazanego pliku. Skróty można zmienić w Ustawieniach na karcie „Skróty klawiszowe”.

Jeśli uruchomisz lub ponownie uruchomisz NVDA przy otwartej Amiga FM, czytnik zacznie odczytywać kolejne komunikaty programu.

Filtr jest osobny dla każdego panelu. Przy ukryciu oznaczonych plików program podaje liczbę ukrytych oznaczeń. Operacje zbiorcze biorą pod uwagę widoczne oznaczenia. Gdy wszystkie oznaczenia są ukryte, wyczyść filtr albo oznacz widoczną pozycję przed wykonaniem operacji. Po odświeżeniu pustych wyników polecenia zaznaczania stają się ponownie dostępne, gdy widok pokaże pliki lub foldery.

Cyfra w pytaniu domyślnie wykonuje wybór, np. 1 uruchamia usuwanie, jeśli pytanie podaje „1. Usuń”. Jeśli chcesz dodatkowego potwierdzenia, w Ustawieniach na karcie Dostępność włącz „Potwierdzaj wybór cyfrą klawiszem Enter”. Pomoc dla Delete i Shift+Delete uwzględnia to ustawienie. Fokus od razu trafia na przycisk. Tab, Shift+Tab lub strzałki zmieniają wybór. Enter naciska wskazany przycisk, a Escape zamyka pytanie. Po udanym przeniesieniu do Kosza lub trwałym usunięciu Amiga FM wraca do listy i krótko podaje wynik. Po odmowie przeniesienia do Kosza podsumowanie podaje nazwę pozycji i przyczynę, np. „Plik lub folder jest używany przez inną aplikację”. „Zamknij” przywraca fokus w panelu.

Gdy odświeżenie folderu sieciowego się nie uda, panel pokazuje „ostatnią wczytaną listę”. Nadal możesz ją filtrować i sortować. Po odzyskaniu połączenia `F12` lub `Ctrl+R` pobiera aktualną zawartość folderu. Przy przejściu do innej lokalizacji Amiga FM pobiera jej własną listę.

W ulubionych Enter przechodzi do folderu lub wskazuje plik w jego folderze. Po otwarciu lista pokazuje wszystkie wpisy. Widok można zmienić klawiszem dostępu albo strzałkami po przejściu Tabem do przełączników.

Wpisy z przypisaniami są na początku listy, w kolejności klawiszy 1–9, 0, minus i równa się. Po zastąpieniu przypisania poprzedni wpis trafia do ulubionych bez skrótu. Wolne miejsca widać przy zmianie przypisania w „Zarządzaj…” → „Skrót…”. Widoki „Foldery” i „Pliki” oraz wyszukiwanie pokazują pasujące ulubione.

- `Alt+W` – pokaż wszystkie wpisy.
- `Alt+F` – pokaż foldery.
- `Alt+P` – pokaż pliki.
- `Ctrl+T` lub `Ctrl+D` – otwórz Ulubione. Wpisz początek nazwy lub inicjały. Jeśli jedynym pasującym wpisem w bieżącym widoku jest folder, Amiga FM przechodzi do niego po krótkiej pauzie w pisaniu, około 100 ms. Przy kilku dopasowaniach powtórz literę, dopisz kolejne lub wybierz wpis Enterem. Ulubiony plik nadal wybierasz Enterem.
- `Alt+S` – wpisz fragment nazwy w wybranym widoku.
- `F2` – zmień nazwę wskazanego wpisu na liście ulubionych.
- `Delete` – od razu usuń wskazany wpis i zwolnij przypisany mu klawisz. Plik lub folder pozostaje na dysku. W widoku „Wszystkie” miejsce po przypisaniu staje się wolne. Lista zachowuje filtr.
- `Alt+Shift+C` – skopiuj ścieżkę wskazanego ulubionego pliku lub folderu dostępnego dla Windows.
- `F1` – sprawdź skróty dostępne dla wskazanego wpisu. Lista uwzględnia zmiany w ustawieniach skrótów.
- `Alt+D` – otwórz „Zarządzaj…” dla wskazanego wpisu. Możesz zmienić nazwę, poprawić ścieżkę, przypisać klawisz albo usunąć wpis.
- `Escape` lub `Alt+Z` – wróć do panelu.

Widok pozostaje wybrany po powrocie z okna zarządzania. Gdy dwa wpisy mają tę samą nazwę, lista podaje ich lokalizacje. Przy zajętym klawiszu można wybrać „Zastąp” albo „Anuluj”. Fokus jest początkowo na „Anuluj”. W menu Ulubione można włączyć bezpośrednie otwieranie pliku po użyciu przypisanego skrótu.

Ulubione mogą też wskazywać pliki i foldery z zapisanych połączeń. Lista podaje nazwę połączenia. Po zmianie jego nazwy ulubione nadal prowadzą do zapisanego miejsca. Po usunięciu połączenia wpis jest oznaczony jako niedostępny i nadal można nim zarządzać.

`F3` otwiera okno podglądu. Dla MP3, WAV i innych obsługiwanych multimediów fokus trafia na przycisk „Odtwórz”. Po przygotowaniu nagrania fokus wraca na „Wstrzymaj”, jeśli program sam przeniósł go podczas ładowania. Przyciskami można też zatrzymać odtwarzanie, odczytać pozycję i, jeśli odtwarzacz to obsługuje, przewinąć o 10 sekund.

W panelu lokalnym, sieciowym i w otwartym archiwum `F3` pokazuje zwykły tekst w polu tylko do odczytu. Okno zwykłego tekstu lub odtwarzacza ma tytuł „Podgląd pliku” z nazwą pliku. F1 pokazuje skróty podglądu. Konwersja pojawia się w pomocy dla plików, które można konwertować i mają przypisany skrót. Tekst, HTML i Markdown są odczytywane do 256 KiB w UTF-8, UTF-16 ze znacznikiem BOM, Windows-1250 lub ISO-8859-2. HTML i XML mogą podawać własne kodowanie. Gdy program zgaduje kodowanie albo nie może odczytać części liter, mówi o tym na początku podglądu i w wyniku konwersji. Escape przerywa oczekiwanie lub zamyka gotowy podgląd i wraca do wskazanego pliku.

HTML, Markdown, dokumenty Word `.docx` i książki EPUB otwierają się w widoku czytania WebView2. W EPUB odsyłacze prowadzą również do innych rozdziałów wczytanych w podglądzie. Ten sam widok obsługuje dokumenty OpenDocument `.odt` i `.rtf`, gdy dostępny jest lokalny Pandoc. Amiga zachowuje strukturę rozpoznaną w dokumencie, na przykład nagłówki, listy i linki. Plik ODT lub RTF może mieć do 16 MiB. Podgląd pokazuje do 4 MB treści, czyli zwykle całą książkę. Gdy dokument jest dłuższy, informacja o skróceniu stoi na początku. Konwersja obejmuje cały dokument, do 64 MB tekstu.

F3 otwiera też dokumenty Word 97–2003 `.doc` do 16 MiB, gdy dostępny jest konwerter z klasycznej instalacji Microsoft Word. Podgląd przygotowuje tymczasowy DOCX w tle i otwiera go w widoku czytania. Escape anuluje oczekiwanie. Pliki DOC chronione hasłem mogą wymagać otwarcia w Wordzie przez Enter.

PDF z folderu Windows, serwera lub archiwum domyślnie otwiera się w czytniku PDF WebView2. Fokus zaczyna na „Pokaż tekst PDF”. `Enter` lub `Ctrl+T` otwiera tekst do czytania z obsługą NVDA+Spacja. `Shift+Tab` z przycisku prowadzi do oryginału po jego wczytaniu. W Dostępności możesz ustawić automatyczne otwieranie tekstu. `Ctrl+Shift+K` otwiera paletę podglądu PDF. Dla archiwum i serwera Amiga przygotowuje tymczasowy plik, którego używa też konwersja. Escape anuluje oczekiwanie na kopię. Amiga usuwa kopię po zakończeniu ostatniej operacji na pliku.

Dostępność elementów PDF zależy od tekstu i struktury zapisanej w pliku. NVDA+Spacja przełącza tryb przeglądania i formularza. W trybie przeglądania strzałki czytają kolejne wiersze. H przechodzi do nagłówka, K do linku, L do listy, I do elementu listy, T do tabeli, a Shift z literą przechodzi wstecz. Do pełnego układu dokumentu służy domyślna aplikacja otwierana zwykłym Enterem z panelu. Pliki DOCX i EPUB na serwerze i w archiwum mają limit 16 MiB. Podgląd przeglądarkowy potrzebuje składnika Microsoft Edge WebView2 Runtime.

W tekstowym podglądzie PDF i przy konwersji Amiga ustala kolejność dwóch wyraźnie oddzielonych kolumn, korzystając z położenia znaków w PDF bez znaczników albo z położenia słów rozpoznanych przez OCR. Czytanie zaczyna od lewej kolumny, po niej przechodzi do prawej. Na stronach o niejednoznacznym układzie korzysta z kolejności zwróconej przez odczyt dokumentu.

- `NVDA+Spacja` w widoku czytania – przełącz tryb przeglądania i tryb formularza NVDA. W trybie przeglądania możesz czytać po wierszach i przechodzić do nagłówków, linków, list oraz tabel.
- `NVDA+Ctrl+F` w trybie przeglądania – znajdź tekst i przenieś kursor NVDA do dopasowania. `NVDA+F3` oraz `NVDA+Shift+F3` przechodzą do kolejnego i poprzedniego dopasowania.
- `Ctrl+Shift+F` w widoku czytania – otwórz „Znajdź w dokumencie”. Enter wyszukuje tekst w zgodnym WebView2, a Escape wraca do dokumentu.
- `Ctrl+U` w podglądzie HTML lub Markdown – przełącz „Źródło” i „Podgląd”. „Źródło” pokazuje oryginalną składnię, np. znaki `#` przed nagłówkami Markdown. Powrót do widoku czytania oznajmia „Podgląd”. `F1` podaje klawisze dostępne w bieżącym widoku.
- `Ctrl+strzałka w lewo` lub `w prawo` w tekście – przejdź między słowami.
- `F1` w podglądzie dokumentu – pokaż klawisze i sposób nawigacji z NVDA.
- `Escape` – zamknij podgląd i wróć na wskazany plik.
- `Alt+Shift+K` – otwórz konwersję. Amiga bierze widoczne zaznaczenie, a bez zaznaczenia plik pod kursorem. W F3 i na liście Ctrl+H bierze pojedynczy plik. Okno pokazuje nazwę źródła lub liczbę plików. Fokus trafia na „Format docelowy”, a lista pokazuje formaty wspólne dla całego wyboru.
- Konwersja uruchomiona w F3 zostawia podgląd otwarty. Po zapisie lub anulowaniu wracasz do tego samego dokumentu albo nagrania. Odtwarzacz zachowuje pauzę lub kontynuuje odtwarzanie. Ustawione granice fragmentu pozostają dostępne do zapisu.
- Gdy pojedynczy plik w folderze Windows ma nieznane rozszerzenie albo nie ma go wcale, `Alt+Shift+K` sprawdza jego zawartość przy dostępnym FFmpeg i FFprobe. Jeśli plik zawiera rozpoznawany dźwięk, Amiga otwiera okno „Konwersja audio”. Escape pozwala przerwać sprawdzanie.
- `Tab` lub `Alt+Z` w oknie konwersji – przejdź do pola „Zapisz w”. Dla plików z serwera albo archiwum Amiga proponuje lokalny folder drugiego panelu lub Pobrane. „Wpisz ścieżkę folderu…” pozwala wskazać inny folder Windows. Kopiowanie źródeł zaczyna się po zatwierdzeniu formatu i folderu. Wynik otrzymuje nazwę źródłową i nowe rozszerzenie. Przy zajętej nazwie możesz zaznaczyć „Zachowuj obie wersje”.
- „Markdown (MD)” – zapisz TXT, HTML, DOCX, DOC, RTF, ODT, EPUB lub PDF jako plik Markdown. Działa również dla grupy dokumentów w różnych z tych formatów. Amiga przenosi dostępne nagłówki, listy, linki i tabele. Gdy PDF jest skanem, wynik zawiera tekst rozpoznany przez Windows OCR.
- „PDF z nawigacją” – zapisz TXT, HTML, Markdown, DOCX, DOC, ODT, RTF lub EPUB jako oznaczony PDF. Nagłówki źródła tworzą zakładki w PDF. Wynik opiera się na widoku czytania Amiga FM i zachowuje dostępne w nim listy, linki oraz tabele. Konwersja korzysta z WebView2 i zapisuje dokument w tle.
- `Ctrl+T` w podglądzie PDF lub `Alt+Shift+K` i „HTML” – odczytaj nagłówki, listy, tabele, linki internetowe i odsyłacze wewnętrzne w kolejności zapisanej w oznaczonym PDF, gdy jego struktura jest obsługiwana. Odsyłacz wewnętrzny przenosi na początek strony w widoku tekstowym. Dla pozostałych PDF Amiga odczytuje tekst w kolejności stron i rozpoznaje zeskanowane strony.
- W PDF bez znaczników Amiga udostępnia zapisane odsyłacze do stron tego samego dokumentu oraz linki HTTP i HTTPS. Jednoznacznie rozpoznany podpis staje się linkiem w treści. Pozostałe odsyłacze są w sekcji „Odsyłacze na stronie”. K w trybie przeglądania NVDA lub Tab przechodzi do linku, a Enter otwiera jego cel. Eksport HTML i Markdown zachowuje te odsyłacze.
- Jeżeli PDF ma zapisany spis treści, w podglądzie tekstu i w wyeksportowanym HTML pojawia się lista rozdziałów z odsyłaczami do stron. W trybie przeglądania NVDA klawisz K przechodzi do linku, a Enter otwiera jego cel. Tab również przechodzi do odsyłaczy.
- Eksport do Markdown zachowuje odsyłacze z tekstu oznaczonego PDF za pomocą kotwic HTML. Działają między innymi w podglądzie Markdown w Amiga FM.
- `Tab` w konwersji – przejdź do „Zapisz w” i wybierz „Obok źródeł” albo „Folder drugiego panelu”, gdy ten panel pokazuje folder Windows. Przy zajętej nazwie Amiga domyślnie pomija tę pozycję i podaje ją w wyniku. „Zachowuj obie wersje przy zajętej nazwie” zapisuje kopię z wolnym numerem. `Enter` zatwierdza, `Escape` anuluje. Wyniki zapisane przed anulowaniem pozostają na dysku.
- `F7` w WebView2 – włącz kursor przeglądarki do czytania i zaznaczania, gdy NVDA przekazuje klawisze w trybie formularza. NVDA+Spacja przełącza tryb NVDA.

W historii plików oraz w wynikach wyszukiwania `Ctrl+Shift+L` czyta ścieżkę folderu, a `Ctrl+Enter` przechodzi do tego folderu i wskazuje plik. Lewa strzałka odczytuje parametry wskazanego pliku. Karta Dostępność pozwala oddzielnie włączyć odczyt folderu i parametrów przy poruszaniu się po liście.

- `F3` – otwórz obsługiwany dokument, tekst lub nagranie pod kursorem. Escape z podglądu wraca do wskazanego pliku.
- `F4` – otwórz plik pod kursorem w przypisanym edytorze. Gdy nie ma jeszcze przypisania, wybierz aplikację lub wskaż jej ścieżkę.

Oba polecenia działają w wynikach wyszukiwania, w historii Ctrl+H, w nowych i zmienionych plikach, w obserwowanych folderach i na liście odłożonych plików. Zachowują filtr i zaznaczenia na liście. Są także w menu operacji i pomocy listy pod skrótami z karty „Skróty klawiszowe”.

- `Ctrl+Z` na tych listach – cofnij ostatnią obsługiwaną operację plikową z tej sesji. Możesz też wybrać „Cofnij” w menu operacji. Po cofnięciu wyniki zachowują filtr i pokazują przywróconą nazwę, jeśli nadal pasuje do widoku. W polu wpisywania Ctrl+Z cofa edycję tekstu.

Na pliku audio `F3` otwiera odtwarzacz. Enter na przycisku „Odtwórz” uruchamia nagranie. Przycisk „Odczytaj pozycję” podaje czas, długość i prędkość, gdy te dane są dostępne.

- `F1` – pokaż skróty dostępne dla bieżącego odtwarzania.
- `Ctrl+Shift+M` – włącz lub wyłącz automatyczne komunikaty odtwarzacza. Pasek stanu pozostaje dostępny.
- `NVDA+End` – odczytaj pasek stanu w odtwarzaczu audio. Najpierw usłyszysz bitrate, np. „128 kbps”, jeśli jest znany. Następnie czas, stan odtwarzania i dostępną informację o prędkości.
- `Spacja` – odtwórz, wstrzymaj lub wznów z dowolnej pozycji w oknie odtwarzacza.
- `0` do `9` – skocz do 0, 10, 20 procent i dalej do 90 procent nagrania.
- `Home` – skocz na początek. `End` – skocz 30 sekund przed końcem.
- `Ctrl+Shift+E` – odczytaj czas od początku. `Ctrl+Shift+R` – odczytaj, ile zostało. `Ctrl+Shift+T` – odczytaj długość nagrania.
- `Strzałka w lewo` lub `w prawo` – cofnij lub przewiń o 5 sekund.
- `Ctrl+strzałka w lewo` lub `w prawo` – cofnij lub przewiń o 30 sekund.
- `Shift+strzałka w lewo` lub `w prawo` – cofnij lub przewiń o minutę.
- `Ctrl+lewy Alt+strzałka w lewo` lub `w prawo` – cofnij lub przewiń o 5 minut.
- `Shift+przecinek` lub `Shift+kropka` – zmniejsz lub zwiększ prędkość o 0,10×, w zakresie 0,50–2,00×, gdy odtwarzacz udostępnia regulację tempa.
- `Ctrl+kropka` – przywróć normalną prędkość 1,00×.

Domyślnie odtwarzanie, pauza, przewijanie i zmiana prędkości są ciche. Po włączeniu „Odczytuj komunikaty odtwarzacza” NVDA podaje wykonane polecenie, pozycję lub prędkość. Cyfry podają docelowy procent nagrania. Polecenia odczytu czasu działają przy obu ustawieniach. Regulacja tempa zachowuje wysokość dźwięku i wymaga obsługi nagrania przez [dodatek BASS FX](THIRD_PARTY_BASS.md). Dostępność przewijania zależy od źródła. `Ctrl+przecinek`, karta „Audio”, pozwala ustawić komunikaty odtwarzacza, odtwarzanie po F3 i zapamiętywanie miejsca dla lokalnych plików.

`Shift+F3` na liście włącza odtwarzanie po przejściu na plik. Gdy wskażesz pozycję bez podglądu, audio ustaje. `Shift+F3` wewnątrz odtwarzacza przenosi bieżące nagranie w tło i wraca na listę. `Shift+Spacja` wstrzymuje lub wznawia bieżące audio, a Ctrl, Shift oraz Ctrl+lewy Alt ze strzałkami w lewo i w prawo przewijają o 30 sekund, minutę oraz 5 minut. Kolejne `Shift+F3` w panelu kończy odtwarzanie w tle. Ctrl+góra i Ctrl+dół nadal przechodzą między widocznymi plikami o tym samym rozszerzeniu.

`Shift+Delete` lub `Shift+F8` domyślnie pyta o trwałe usunięcie plików w folderach Windows i na zapisywalnych serwerach. Fokus zaczyna na „Usuń trwale, 1”. Enter zatwierdza, Escape anuluje, a cyfra 1 przy domyślnej opcji cyfr zatwierdza od razu. Kartę „Operacje plikowe” otworzysz w Ustawieniach pod Ctrl+przecinek. Pozwala ona osobno wyłączyć potwierdzenie Kosza oraz trwałego usunięcia.

Trwałe usunięcie lokalne lub na serwerze zamyka dotychczasową historię `Ctrl+Z`. Dotyczy to również usunięcia części pozycji. Panele pokazujące ten sam folder odświeżają się, a aktywny panel zachowuje fokus na najbliższej dostępnej pozycji. Anulowanie przed usunięciem zachowuje historię. Przy braku potwierdzenia po wysłaniu żądania usuwania program wstrzymuje cofanie i odświeża widok. W zapisywalnym archiwum `Ctrl+Z` przywraca wpisy z zachowanej kopii archiwum.

Jeśli plik tekstowy jest większy niż limit, podgląd informuje o tym na początku i na końcu tekstu. Tekst z archiwum 7-Zip odczytuje bezpośrednio do podglądu.

`F3` na nagraniu w archiwum otwiera odtwarzacz. 7-Zip przygotowuje tymczasową kopię na czas odtwarzania i zapisu zaznaczonego fragmentu. `Escape` przerywa przygotowanie albo zamyka podgląd i wraca do wskazanego pliku. `Shift+F3` w odtwarzaczu zostawia nagranie w tle. Z listy archiwum ten sam skrót włącza lub wyłącza odtwarzanie przy poruszaniu się po nagraniach. `Alt+Shift+K` otwiera konwersję nagrania, a `Ctrl+S` zapisuje wybrany fragment. Dla fragmentu z archiwum lub serwera okno zapisu proponuje folder drugiego panelu lub Pobrane.

Enter używa domyślnej aplikacji Windows. Amiga FM zachowuje własną listę dla rozszerzenia lub grupy rozszerzeń. Domyślna grupa obejmuje `.md` i `.markdown`. Pliki bez rozszerzenia mają osobną listę. Na przykład na tym samym pliku Markdown możesz przypisać Notatnik pod `F4` i EdSharp pod `Ctrl+Enter`. `Shift+Enter` → „Zarządzaj aplikacjami…” umożliwia zmianę obu przypisań i usuwanie pozycji. Te polecenia działają dla pojedynczych plików dostępnych przez Windows, także z udziału UNC.

„Dodaj aplikację…” pokazuje aplikacje zarejestrowane w Windows dla rozszerzenia wskazanego pliku, rozpoznane instalacje oraz „Wskaż plik wykonywalny…”. Pozycja z dopiskiem „z listy Windows” korzysta ze skojarzenia tej aplikacji do otwarcia pliku. Dodanie zapisuje pozycję w Amiga FM. Przy braku rozszerzenia można korzystać z rozpoznanych aplikacji lub wskazać plik `.exe`.

Jeśli EdSharpNG jest zainstalowany w standardowym folderze, znajdziesz go na liście pod nazwą „EdSharpNG”. Przy instalacji w innym folderze użyj „Wskaż plik wykonywalny…” i wybierz `EdSharpNG.exe`.

Jeśli przeniesiesz edytor, wybierz go z listy z dopiskiem „niedostępna, wskaż nową ścieżkę” i wskaż nowy plik `.exe`. Możesz też wybrać `Shift+Enter` → „Zarządzaj aplikacjami…” → „Zmień ścieżkę aplikacji…”. Amiga FM zachowa nazwę programu na liście oraz przypisania `F4` i `Ctrl+Enter`. Po zmianie wrócisz do listy, skąd możesz otworzyć plik w aplikacji.

- `Alt+S` – przejdź do pola szukania.
- `Alt+O` – otwórz plik w wybranej aplikacji. Przy przypisywaniu aplikacji do `Ctrl+Enter` lub `F4` uruchamia „Otwórz i zapamiętaj”.
- `Alt+W` – wykonaj wskazane polecenie w oknie „Zarządzaj aplikacjami”.
- `Alt+D` – dodaj wskazaną aplikację w oknie „Dodaj aplikację dla tego typu pliku”.
- `Alt+Z` lub `Escape` – zamknij okno i wróć do poprzedniego miejsca.

Po `Shift+F4` wpisz w polu „Nazwa pliku” na przykład `Plan.md`. Enter lub `Alt+U` zatwierdza wpis. Jeśli w Ustawieniach na karcie Ogólne wyłączysz „Otwieraj nowy plik tekstowy po utworzeniu”, przycisk nazywa się „Utwórz” i program wraca na nowy plik w panelu. Escape lub `Alt+A` anuluje tworzenie. Przy kolizji program zachowuje istniejący plik i prosi o inną nazwę. Jeśli zamkniesz wybór edytora po utworzeniu pliku, nowy plik pozostaje w folderze.

W menu Edycja, menu kontekstowym i palecie są także polecenia „Kopiuj do wybranego folderu…” i „Przenieś do wybranego folderu…”. Fokus od razu trafia na pierwszy cel, np. „1. Dane geograficzne”. Strzałki wybierają kolejny folder, a F1 wyjaśnia cyfry i wyszukiwanie. Lista obejmuje drugi panel, ulubione, ostatnie cele transferów i polecenie „Wpisz ścieżkę folderu…”. Pełna ścieżka rozróżnia cele o tej samej nazwie. Można jej użyć do wyszukania folderu. Po wyborze folderu transfer rusza od razu. Przy konflikcie nazw program nadal pyta o sposób zapisu. Escape przerywa przygotowanie lub dalszy transfer. Gotowe pliki zostają w miejscu docelowym.

Okno „Kopiuj do” lub „Przenieś do” czeka na wybór celu. W tym czasie panel jest niedostępny, a transfer jeszcze się nie rozpoczął. Po powrocie do okna można kontynuować wybór. Skróty schowka na liście celów przypominają, jak wrócić. W polu szukania działają na tekście.

- Alt+Tab – znajdź okno wyboru folderu lub trwającej operacji.
- Escape – zamknij listę celów bez zmiany schowka. Na liście najczęstszych celów wróć o jeden poziom.
- Ctrl+C – w panelu skopiuj zaznaczone pozycje lub wskazany plik do schowka.
- Ctrl+V – w panelu wklej do otwartego folderu.

Przed skopiowaniem jednego pliku sprawdź, czy w panelu nie ma innych zaznaczonych pozycji. Po skopiowaniu do schowka usłyszysz liczbę elementów.

- `1–9` lub strzałki – wybierz folder albo polecenie z listy.
- `Alt+S` lub `Shift+Tab` – przejdź do pola wyszukiwania. W tym polu cyfry wpisują się normalnie.
- `Enter` lub `Alt+W` – zatwierdź wybraną pozycję.
- `Escape` lub `Alt+Z` – zamknij wybór.

Program zapamiętuje cele zakończonych transferów, w których zapisano co najmniej jedną pozycję. Polecenie „Najczęściej używane cele…” porządkuje do 15 zapamiętanych folderów według liczby transferów. Przy równej liczbie pierwszy jest folder użyty ostatnio. `Escape` wraca do wyboru folderu, a kolejne `Escape` do panelu plików. Starsze cele pozostają na liście ostatnich. W rankingu pojawiają się po udanym transferze w tej wersji.

„Wyczyść historię celów transferów…” otwiera pytanie o usunięcie ostatnich celów i liczników rankingu. `1` wybiera „Tak”, `2` wybiera „Nie”, a `Enter` zatwierdza. Po otwarciu fokus jest na „Nie”, więc `Enter` od razu wybiera „Nie”. Po anulowaniu wklejania wycięte pozycje, które pozostały w źródle, są nadal dostępne w schowku Amiga FM.

`Alt+S` przechodzi do szukania folderu. W polu szukania w obu widokach można wpisać `zazolc`, żeby znaleźć „Zażółć”. Cyfry zachowują swoje przypisania podczas filtrowania. Dostępność folderu jest sprawdzana po zatwierdzeniu. Po komunikacie o niedostępnym folderze lista wraca na ten sam wiersz. Jeśli sprawdzanie trwa dłużej, `Escape` przerywa oczekiwanie.

Ulubione foldery z zapisanych połączeń i ostatnie cele sieciowe można wybrać bez otwierania ich w drugim panelu. Lista celów pomija połączenia tylko do odczytu. Zmiana nazwy połączenia zachowuje ostatnie cele zapisane dla tego profilu.

Kopiowanie do folderu Windows i wypakowywanie najpierw przygotowują dane na dysku docelowym. Jeśli przerwiesz przygotowanie, wcześniejsza wersja pozostaje w miejscu. Anulowanie całej serii może zastać wcześniej ukończone pozycje w folderze docelowym. Po ponowieniu kopiowanie danego pliku zaczyna się od początku.

## Odczyt szczegółów

Strzałka w lewo – odczytaj zaznaczony wiersz szczegółowo. Dla nagrania domyślna kolejność zaczyna się od czasu, bitrate i rozmiaru, na przykład „3:56. 128 kbps. 4 MB.”. Krótszy czas usłyszysz w sekundach. Jeśli Amiga nie może ustalić danej wartości, pominie ją. Możesz zmienić przypisanie również dla list wyników i historii plików.

W krótkich MP3 o stałej przepływności Amiga sprawdza oznaczenie w nagłówku i pierwszą ramkę dźwięku. Gdy oba potwierdzają stałą wartość, usłyszysz ją bez narzutu tabeli przewijania. Przy zmiennej przepływności Amiga podaje średnią z dekodera.

Ctrl+przecinek – otwórz ustawienia. Wybierz kartę „Odczyt”.

Ctrl+Tab – następna karta.

Ctrl+Shift+Tab – poprzednia karta. Z karty „Ogólne” trafisz do „Odczytu”.

Tab – przejdź do listy „Miejsce odczytu”, kolejnych pól wyboru oraz przycisków.

Strzałki w górę i w dół – w polu „Miejsce odczytu” wybierz szczegóły pliku lub folderu na żądanie, informacje po nazwie na liście, pasek stanu podczas nawigacji albo dodatkowe informacje w tytule okna.

Spacja – na polu wyboru włącz lub wyłącz informację. Dla szczegółów pliku i folderu pozostaw co najmniej jedno pole.

Alt+Góra – przenieś wybrane pole wcześniej. Fokus podąża za polem.

Alt+Dół – przenieś wybrane pole później.

Enter – na polu wyboru zapisz ustawienia. Na liście miejsc rozwiń ją lub zatwierdź wybrane miejsce.

Alt+Z – zapisz ustawienia.

Escape – zamknij rozwiniętą listę bez zmiany miejsca albo anuluj zmiany w oknie.

Każde miejsce ma własny wybór i kolejność pól. Przycisk „Przywróć ustawienia tego miejsca” przywraca domyślną kolejność i wybór tylko dla bieżącego miejsca. Nazwa na liście pozostaje na początku. Na pasku stanu podczas nawigacji domyślnie odczytywana jest nazwa, a po użyciu polecenia pojawia się jego wynik. Tytuł domyślnie zawiera tylko nazwę programu. Dodatkowe pola paska i tytułu dotyczą pozycji pod kursorem. Obliczanie czasu i liczby znaków w folderze wymaga wywołania szczegółów.

W lokalnym folderze Amiga dodaje czasy nagrań w podfolderach, uwzględniając ustawienie widoczności plików ukrytych. Rozpoznaje m.in. MP3, FLAC, M4A, AAC, OGG, OPUS i WAV, zależnie od dostępnego dekodera. Filmy nie wchodzą do sumy. Kilka nazw tego samego pliku na dysku liczy się raz. Po przekroczeniu 4096 prób lub przy niedostępnych plikach otrzymasz informację o pominięciach. Pliki dostępne tylko online są pomijane. Gdy odejdziesz od folderu, wynik nie przerwie nawigacji. Wyłącz „Łączny czas nagrań”, jeśli chcesz pominąć ich sprawdzanie.

## Znaki w artykułach i usuwanie nagrań

Strzałka w lewo – sprawdź zaznaczone w ustawieniach informacje o folderze. Możesz usłyszeć łączny czas lokalnych nagrań, liczbę plików i podfolderów, rozmiar oraz sumę znaków ze spacjami i wyrazów w dokumentach. Obliczenie obejmuje podfoldery i uwzględnia widoczność ukrytych pozycji. Wynik usłyszysz po obliczeniu, jeśli kursor pozostaje na tym folderze. Trafi też do paska stanu.

Ctrl+przecinek – na karcie „Odczyt” wybierz „Szczegóły folderu na żądanie”, a następnie pole „Znaki ze spacjami i wyrazy w dokumentach”. Ta sama opcja występuje na karcie „Dostępność” pod nazwą „Licz znaki i wyrazy w dokumentach przy odczycie szczegółów folderu”. Zmiana w jednym miejscu obowiązuje w obu. Odczyt pojedynczego dokumentu i łączny czas nagrań w folderze możesz ustawić niezależnie.

W folderze liczone są teksty w formatach TXT, MD, MARKDOWN, HTML, HTM, XHTML, LOG, CSV, TSV, INI, JSON, XML, YAML, YML i TOML, tekst główny dokumentów Word DOCX oraz rozdziały EPUB. W tekstach liczony jest zapis źródłowy, razem ze znacznikami i końcami wierszy. Pliki otwarte pod kilkoma nazwami przez dowiązania twarde liczone są raz. Dwie osobne kopie to dwa dokumenty. Zdjęcia i pliki tymczasowe Worda zaczynające się od tyldy i dolara nie powiększają sumy.

„Wynik częściowy” oznacza, że część pozycji pominięto. Dotyczy to m.in. plików niedostępnych lokalnie, zmienionych podczas odczytu, uszkodzonych i formatów DOC, ODT, RTF oraz PDF. Na pojedynczym PDF można policzyć tekst z rozpoznawaniem znaków także na skanach. Przeliczenie całego folderu nie uruchamia rozpoznawania skanów ani konwersji dokumentów. Limit obejmuje 2000 prób odczytu oraz 128 MiB danych wejściowych. Dla większego zbioru sprawdź poszczególne podfoldery.

Delete – w panelu przenieś zaznaczenie do Kosza. Gdy wybierasz nagranie otwarte we wbudowanym podglądzie lub jego folder, po potwierdzeniu Amiga zamknie ten podgląd, również na pauzie. Gdy pytanie wyłączono, podgląd zamknie się od razu. Inne nagranie może nadal grać. Przy chwilowej blokadzie program czeka na zwolnienie pliku do dwóch sekund.

F8 – także przenieś do Kosza.

Shift+Delete – usuń trwale z pominięciem Kosza.

## Ustawienia i zmiana skrótów

Na karcie „Ogólne” odznacz „Odczytuj nazwę panelu przy przełączaniu”, jeśli chcesz wyciszyć komunikaty „lewy panel” i „prawy panel”. Pojedyncze pliki pozostają odczytywane podczas nawigacji. Zaznacz „Pokazuj ukryte pliki i foldery”, jeśli chcesz uwzględnić ukryte pozycje w lokalnych panelach Windows, w ich wynikach wyszukiwania oraz w „Obserwowanych folderach”. Początkowo ta opcja jest wyłączona.

Wciśnij `Ctrl+przecinek` lub otwórz „Ustawienia” w menu Opcje. Karta „Ogólne” zawiera opcje widoku plików, otwierania ulubionych i odczytu postępu. Na karcie „Skróty klawiszowe” można zmieniać przypisania poleceń panelu. Strzałka w prawo na pasku kart albo `Ctrl+Tab` przechodzi do następnej karty. `Ctrl+Shift+Tab` przechodzi do poprzedniej. `Alt+S` przechodzi do pola szukania skrótu. Po zakończeniu zmiany `Alt+Z` zapisuje ustawienia, a `Alt+A` lub Escape anuluje zmiany.

W „Opcje → Ustawienia” (`Ctrl+przecinek`) na karcie „Dyski” możesz osobno włączyć lub wyłączyć rozmiar, zajęte i wolne miejsce, system plików oraz procent zajętości. Domyślnie wszystkie te informacje są widoczne na liście dysków w obu panelach i odczytywane przez NVDA. Dane niedostępne w Windows są pomijane. Informacje z wolniej odpowiadających dysków mogą pojawić się z opóźnieniem.

Karta „Dostępność” rozdziela krótkie komunikaty mowy i brajla o zmianach zaznaczenia. Domyślnie mowa jest włączona, a dodatkowy komunikat brajlowski wyłączony. Na liście „Położenie informacji o zaznaczeniu” wybierz „Przed nazwą elementu” (domyślnie: „zaznaczone Próba.txt”) albo „Po nazwie elementu” („Próba.txt, zaznaczone”). Ustawienie dotyczy obu paneli, list wyników, mowy i brajla. Oznaczenie pozostaje w wierszu również po wyłączeniu dodatkowych komunikatów.

- Spacja – zmień zaznaczenie bieżącej pozycji. Dodatkowy komunikat podaje nazwę i stan, na przykład „odznaczone Próba.txt” lub „Próba.txt, odznaczone”.
- Shift+strzałka w dół – rozszerz zaznaczenie w dół lub skróć zakres rozpoczęty w górę.
- Shift+strzałka w górę – rozszerz zaznaczenie w górę lub skróć zakres rozpoczęty w dół.

Na karcie „Aplikacje według rozszerzenia” wpisz jedną grupę w każdym wierszu, np. `.md, .markdown, .txt`. `Alt+R` przechodzi do pola. `Enter` dodaje wiersz. Pierwsze rozszerzenie w wierszu wskazuje listę aplikacji i przypisania dla całej grupy. Jeśli umieścisz na początku `.md`, plik TXT przejmie listę Markdown pod `Shift+Enter` oraz przypisania `F4` i `Ctrl+Enter`. Po usunięciu `.txt` z grupy znów obowiązują jego osobne przypisania. Puste pole pozostawia osobną listę dla każdego rozszerzenia.

Na karcie „Ogólne” przejdź klawiszem `Tab` do pola „Odczyt procentów pozostałych operacji”. `Enter` lub `F4` rozwija listę. Strzałki zmieniają pozycję, a `Enter` ją zatwierdza. `Escape` zwija rozwiniętą listę i zachowuje wcześniejszy wybór. Po wyborze przejdź klawiszem `Tab` do „Zapisz”.

Domyślna wartość to „Bez odczytu postępu”. Dla pozostałych operacji, np. tworzenia archiwum, można włączyć odczyt co 1, 5, 10 lub 25 punktów procentowych, najwyżej raz na sekundę. Szybkie kopiowanie, przenoszenie i wklejanie kończy się po powrocie do panelu. Przy dłuższym sprawdzaniu lub transferze strzałki pozwalają odczytać szczegóły na żądanie. Strzałka w górę na początku listy odczytuje pierwszy wiersz. Podczas otwierania pliku w chmurze można sprawdzić nazwę i bieżący etap. Liczba zapisanych plików może się zmienić później niż liczba przesłanych bajtów. Escape anuluje oczekiwanie na sprawdzenie lub prosi o bezpieczne przerwanie trwającego transferu. Konflikty, błędy i nazwy plików zapisanych po wybraniu „Zachowaj obie wersje” nadal są podawane.

- `Tab` – przejdź do pola wyszukiwania lub kolejnej kontrolki.
- Strzałka w dół – przejdź z pola wyszukiwania do pasujących poleceń.
- `Enter` na poleceniu – zacznij zmianę. Naciśnij nową kombinację, sprawdź jej odczyt i zatwierdź samym Enterem.
- `Escape` podczas zmiany – wróć do polecenia. Escape poza zmianą zamyka Ustawienia bez zapisu.
- Gdy kombinacja jest zarezerwowana, wciśnij inną, zanim potwierdzisz wybór Enterem.

Przy konflikcie można zachować poprzednie przypisanie lub zastąpić konkretną kombinację. Inne skróty tego polecenia zostają dostępne. Dostępne są też „Usuń skrót”, „Przywróć domyślny” i „Przywróć wszystkie domyślne…”. Podstawowe klawisze nawigacji pozostają zarezerwowane. Zapis stosuje przypisania od razu. Sprawdź je w menu i w pomocy klawiaturowej. Polecenie z usuniętym skrótem nadal jest dostępne w palecie lub odpowiednim menu.

W pytaniu o zastąpienie skrótu lub przywrócenie wszystkich przypisań `1` wybiera „Tak”, a `2` wybiera „Nie”. Fokus od razu jest na „Nie”. `Tab` lub strzałki zmieniają wybór, a `Enter` naciska wskazany przycisk. `Escape` lub `Alt+N` zamyka pytanie, a `Alt+T` potwierdza zmianę. Zatwierdzoną zmianę trzeba jeszcze zapisać w Ustawieniach.

## Ostatnio otwierane w Amiga FM

`Ctrl+H` lub polecenie „Ostatnio otwierane w Amiga FM” w menu Plik otwiera historię wspólną dla obu paneli. Lista zachowuje do 100 plików dostępnych dla Windows, przekazanych do domyślnej aplikacji lub otwartych w aplikacji wybranej w Amiga FM. Ponowne otwarcie przenosi wpis na początek. Anulowany wybór aplikacji, podgląd F3 i tymczasowe kopie z serwerów i archiwów nie tworzą wpisów.

- `Shift+Tab` – przejdź z listy do pola „Szukaj w historii plików”. Strzałka w dół wraca do wyników.
- `Enter` – otwórz plik w domyślnej aplikacji Windows.
- `Ctrl+Enter` – przejdź do folderu pliku w aktywnym panelu.
- `Delete` – usuń wpis z historii. Pozycja na końcu listy „Wyczyść historię otwieranych plików…” usuwa wszystkie wpisy po potwierdzeniu. Pliki pozostają na dysku.
- `F1` – odczytaj skróty listy. `Escape` – zamknij historię.

## Wyszukiwanie

- `Ctrl+F` – otwórz pole wyszukiwania. Wpisz nazwę lub wzorzec i naciśnij Enter. Wyniki pojawiają się w aktywnym panelu. Możesz używać drugiego panelu również podczas wyszukiwania. Amiga FM zaczyna od bieżącego folderu, a poza lokalnym folderem od folderu użytkownika Windows. Domyślnie pokazuje najpierw wyniki z folderu początkowego, potem z coraz głębszych podfolderów.
- Długie frazy przewijają się w polu podczas pisania. Poprzedni fragment możesz przeczytać po przejściu kursorem w lewo lub klawiszem Home.
- `Tab` – z pola wyszukiwania przejdź do pola wyboru **Szukaj w podkatalogach**. Domyślnie jest zaznaczone. Wyłącz je spacją, aby przeszukać tylko pierwszy poziom wskazanych folderów. Enter rozpoczyna wyszukiwanie z wybranym ustawieniem.
- Wyszukiwanie obejmuje foldery dostępne przez Windows, w tym woluminy wskazane identyfikatorem zamiast litery dysku. Aby przeszukać niezamontowaną partycję widoczną tylko we wbudowanym czytniku, najpierw zamontuj ją do odczytu i otwórz zamontowany wolumin w panelu.
- `Strzałka w dół` w polu wyszukiwania – pokaż do 30 ostatnich fraz. Enter szuka wybranej frazy w aktualnym zakresie, Delete usuwa ją z historii, a Escape wraca do pola. `Alt+H` również otwiera historię.
- `Alt+Z` lub przycisk „Zakres…” – wybierz do 8 folderów lub dysków dostępnych dla Windows. Możesz pominąć folder lub wpisać nową ścieżkę. „Użyj tych folderów” zachowuje zmieniony zakres, a Escape przywraca poprzedni zakres. W obu przypadkach wracasz do wpisanej nazwy lub wzorca.
- `Escape` lub `Backspace` na liście wyników – przerwij wyszukiwanie i wróć do poprzedniej lokalizacji panelu.
- `Ctrl+F` na liście wyników – zmień frazę, zakres lub ustawienie podkatalogów. Enter zastępuje wyniki, Escape w formularzu zachowuje dotychczasowe wyniki. Każdy panel ma własne wyszukiwanie.
- `Enter` – otwórz plik lub folder. `Ctrl+Enter` przechodzi do folderu wyniku i wskazuje go na liście. Strzałka w lewo odczytuje parametry, `Ctrl+Shift+L` ścieżkę folderu, a `Shift+F3` włącza lub wyłącza automatyczny odsłuch.
- `Tab` – przełącz panel. `F5` kopiuje do drugiego panelu, `F6` przenosi, a `Delete` lub `F8` przenosi do Kosza, jeśli jest dostępny. Operacje dotyczą bieżącej pozycji lub widocznych pozycji zaznaczonych spacją. Folder zaznaczony razem z zawartością jest przetwarzany tylko raz.
- `Ctrl+C` – skopiuj do schowka, `Alt+Shift+C` – skopiuj ścieżki. `Ctrl+Shift+K` otwiera paletę poleceń, `Shift+F10` menu kontekstowe, a `Ctrl+K` filtruje wyniki.
- `Shift+strzałka w górę lub w dół` – zaznacz zakres od wskazanego pliku. Cofnięcie w stronę początku zakresu odznacza pozycje dodane w tym zakresie. Skrót działa również w historii otwarć, w nowych i zmienionych plikach, w obserwowanych folderach i w odłożonych plikach.
- `Ctrl+X` – wytnij widoczne zaznaczone pliki albo bieżący plik. `Ctrl+Shift+V` otwiera „Przenieś do”. Możesz też zamknąć wyniki i wkleić przez `Ctrl+V` w zwykłym folderze. Tak samo wycina się pliki z historii, obserwowanych folderów i odłożonych plików. Z listy odłożonych plików przejdź do panelu przed wklejeniem.
- Edycja → „Zakres i pominięte miejsca…” podaje przeszukiwane foldery, niedostępne ścieżki i ewentualne zakończenie po osiągnięciu 2000 wyników.
- Edycja → „Zapisz wyszukiwanie…” – zapisz nazwę, wzorzec, foldery i ustawienie podfolderów.
- `Alt+W` w oknie wyszukiwania albo Edycja → „Zapisane wyszukiwania…” – otwórz listę zapisanych wyszukiwań. Enter przelicza wyniki w zapisanych folderach. Delete po potwierdzeniu usuwa zapis z listy. Pliki pozostają na dysku.

Dotychczasowe zapisane wyszukiwania, historia fraz i przypisanie polecenia „Wyszukaj” działają po aktualizacji. Własny skrót dawnego polecenia „Wyszukaj w wybranych folderach” można przypisać do „Wyszukaj” na karcie „Skróty klawiszowe”.

W wyszukiwaniu, filtrze Ctrl+K, szybkich filtrach, na listach plików i przy zaznaczaniu po nazwie maska obejmuje całą nazwę. `*` zastępuje dowolną liczbę znaków, a `?` jeden znak. `*.txt` dopasuje `Raport.txt`, podczas gdy `*.txt*` obejmie także `Raport.txt.bak`.

- `glob:Raport[1-3].txt` – dopasuj Raport1.txt, Raport2.txt lub Raport3.txt. Zapis `[!abc]` dopasowuje jeden znak spoza wymienionych. W masce `glob:` odwrotny ukośnik przed nawiasem kwadratowym oznacza dosłowny nawias.
- `re:^Raport[0-9]+\.txt$` – użyj wyrażenia regularnego. Na listach plików wyrażenie może dopasować nazwę lub pełną odczytywaną etykietę z folderem.
- `text:Raport [1-3]` – wyszukaj taki fragment jako dosłowny tekst. Na listach poleceń maska może dopasować fragment etykiety.

## Nowe i zmienione pliki

`Ctrl+Shift+H` lub „Nowe i zmienione pliki” w menu Plik od razu ustawia fokus na liście. Pokazuje do 200 ostatnio utworzonych lub zmienionych plików z indeksu Windows. Każdy wpis podaje nazwę, folder i datę. Indeks obejmuje lokalizacje skonfigurowane w Windows. Po otwarciu widoku i po F5 Amiga FM aktualizuje listę w tle, zachowując wskazany plik, jeśli nadal jest dostępny. Escape anuluje oczekiwanie i wraca do panelu.

Wyniki są uzupełniane o lokalnie dostępne foldery Google Drive, iCloud Drive, OneDrive i Dropbox znane z menu chmur, w tym dyski współdzielone Google. Program czyta nazwy i daty bez otwierania zawartości plików. Obowiązują wykluczenia i ustawienia plików ukrytych. Bez podwójnych wpisów tej samej ścieżki. Zakres jest ograniczony do 16 lokalizacji, po 4 sekundy, 1600 folderów i 40000 wpisów na lokalizację. Dostawca może potrzebować sieci do odczytu listy. Gdy brakuje plików w głębokim podfolderze, otwórz go w panelu i ponownie naciśnij Ctrl+Shift+H. F5 odświeża wyniki.

`Ctrl+przecinek`, karta Ogólne – „Pomijaj foldery systemu i aplikacji w nowych i zmienionych plikach”. Opcja jest domyślnie włączona. Wyklucza między innymi AppData, ProgramData, Program Files i folder Windows z zapytania do indeksu. Pomija również typowe katalogi pamięci podręcznej narzędzi programistycznych, środowiska .venv oraz pliki robocze z folderów Codex/data/sesja/work. Pliki użytkownika, w tym skrypty Python i dokumenty z folderu outputs, pozostają widoczne. Przy włączonej opcji program sprawdza do 4096 wyników dla każdej daty. „Zakres indeksu Windows…” podaje bieżące ustawienie.

`Ctrl+przecinek`, karta „Historia plików” – „Wykluczone foldery”. Wpisz po jednej pełnej ścieżce w wierszu, aby wyniki Ctrl+Shift+H omijały folder i jego podfoldery. Możesz wkleić ścieżkę w cudzysłowie. `Alt+Z` zapisuje listę, a usunięcie wiersza i zapis przywraca folder do zakresu. Polecenie „Wykluczone foldery…” w wynikach oraz w ich palecie Ctrl+Shift+K otwiera tę samą kartę ustawień.

`Alt+Shift+F` – wybierz szybki filtr. `Alt+Shift+1` do `Alt+Shift+9` stosują te same przypisania co w panelach, jeśli dana cyfra ma filtr. `Alt+Shift+0` czyści szybki filtr i zachowuje wpisany tekst wyszukiwania. F1 odczytuje używane skróty. Szybki filtr działa na liście ostatnich wyników z indeksu, także po F5.

W wynikach indeksu działają polecenia plikowe z paneli:

- `Spacja` – zaznacz lub odznacz plik pod kursorem. `Ctrl+A` zaznacza widoczne pliki.
- `Shift+strzałka w górę lub w dół` – zaznacz zakres widocznych plików.
- `F2` – zmień nazwę pliku pod kursorem. Pominięte rozszerzenie domyślnie zostaje zachowane. Jeżeli nowa nazwa pasuje do filtru, fokus wraca do tego pliku.
- `Ctrl+C` – skopiuj pliki do schowka. `Ctrl+X` wycina pliki, a `Alt+Shift+C` kopiuje ich ścieżki jako tekst.
- `Ctrl+Shift+C` – skopiuj do wybranego folderu. `Ctrl+Shift+V` wkleja pliki ze schowka do wskazanego celu. Zwykłe Ctrl+V wkleja tekst w polu szukania.
- `Ctrl+Shift+K` lub klawisz Menu kontekstowe – otwórz operacje na wynikach. `Ctrl+F1` włącza pomoc skrótów na liście.

Kopiowanie i wycinanie obejmują widoczne zaznaczenia lub bieżący plik, gdy żadna pozycja nie jest zaznaczona. Jeśli wszystkie zaznaczenia ukrył filtr, wyczyść filtr albo zaznacz widoczne pozycje.

„Obserwowane foldery…” pozwala sprawdzać także inne lokalizacje. Gdy indeks Windows jest niedostępny, ten widok otwiera się automatycznie. Wybierz „Dodaj obserwowany folder…” i wpisz ścieżkę. Widok od razu pokazuje zapisane wyniki i sprawdza foldery w tle. Pierwsze sprawdzenie zapisuje stan początkowy. Kolejne pokazują nowe lub zmienione pliki z datą wykrycia, od najnowszych, bez zamykania listy. Escape wraca do panelu i anuluje oczekiwanie na sprawdzenie.

Lista w obserwowanych folderach ma te same skróty do zaznaczania, zmiany nazwy, kopiowania i wklejania do wybranego folderu co wyniki indeksu. `Ctrl+Shift+K` lub klawisz Menu kontekstowe otwiera dostępne operacje. `Alt+Shift+F` pozwala wybrać filtr albo zmienić przypisania cyfr w obu widokach. `Alt+Shift+0` czyści szybki filtr i zachowuje szukaną frazę. `Delete` w obserwowanych folderach ukrywa wpis historii do kolejnej zmiany pliku i pozostawia plik na dysku.

Opcja „Pokazuj ukryte pliki i foldery” obejmuje ukryte pliki i zawartość ukrytych podfolderów. Możesz ją włączyć ponownie bez utraty zapisanych zmian.

- `F5` lub „Sprawdź foldery ponownie” – odśwież w tle. Podczas sprawdzania dostępne są wcześniejsze wyniki i filtr. Po odświeżeniu lista zachowuje wskazany plik oraz zaznaczenia, jeśli pliki nadal są dostępne.
- `Enter` – otwórz plik. `Ctrl+Enter` – przejdź do jego folderu w aktywnym panelu.
- `Delete` – ukryj wpis aż do następnej zmiany tego pliku. Filtr jest dostępny przez `Shift+Tab` z listy.
- „Zarządzaj obserwowanymi folderami…” – obejrzyj listę i zakończ obserwację wybranego folderu. Pliki pozostają na dysku.
- „Wynik ostatniego sprawdzenia…” – pokaż, które foldery udało się sprawdzić. Jeśli część folderów jest niedostępna, wykaz uwzględnia wyniki z dostępnych. Program zachowuje ostatni stan niedostępnego folderu i porównuje z nim pliki, gdy folder wróci.

Na karcie Dostępność w ustawieniach pod Ctrl+przecinek odznacz „Odczytuj komunikat przy otwieraniu widoków historii plików”, żeby przechodzić bez dodatkowej zapowiedzi do list pod Ctrl+H i Ctrl+Shift+H. F1 nadal odczytuje skróty. Niepełne sprawdzenie obserwowanych folderów nadal jest zgłaszane.

Wykaz przechowuje do 200 wpisów dla maksymalnie 8 folderów. Przy bardzo dużym drzewie wskaż węższy zakres. Zmiany wykrywane są przy otwarciu widoku i po F5. W razie braku dostępu „Wynik ostatniego sprawdzenia…” podaje, który folder pominięto.

## Pobieranie i odtwarzanie strumieni

W menu **Plik** lub w palecie poleceń (Ctrl+Shift+K) wybierz jedną z dwóch funkcji. Jeśli w schowku jest odpowiedni link, pole będzie już wypełnione. Możesz zastąpić jego treść. Samo otwarcie okna nie wysyła zapytania.

### Pobierz z linku

Otwórz folder docelowy w aktywnym panelu. Wklej adres HTTP lub HTTPS i naciśnij Enter. Gdy serwer poprosi o logowanie HTTP Basic, podaj użytkownika i hasło w osobnych polach. Nie wpisuj hasła w adresie. Amiga nie zapisuje go w ustawieniach. Korzystaj z HTTPS, zwykły HTTP nie szyfruje danych logowania.

Pobieranie nie nadpisuje plików. Przy zajętej nazwie program dodaje numer. Escape anuluje operację. Dla zapisywalnego zasobu zdalnego program najpierw pobiera plik tymczasowo na dysk, a potem kopiuje go do zasobu.

Link do radia internetowego lub strumienia, np. HLS, RTSP, RTP, UDP albo RTMP, otwiera osobne okno z odsłuchem dźwięku. Możesz je zminimalizować niezależnie od Amigi. Otwórz wcześniej folder na dysku lokalnym lub mapowanym. Ten folder pozostaje miejscem nagrywania nawet po zmianie panelu.

- Tab i Shift+Tab przechodzą po kontrolkach. F1 odczytuje stan, a Escape zamyka odtwarzacz i kończy zapis.
- Wpisz czas w sekundach, w formacie minuty:sekundy lub godziny:minuty:sekundy. Wartość 0 oznacza nagrywanie do ręcznego zatrzymania albo końca strumienia.
- „Nagrywaj” rozpoczyna zapis. „Zatrzymaj nagrywanie” kończy zapis bez przerywania odsłuchu. „Wycisz odsłuch” nie zmienia głośności nagrania.
- Jeżeli stacja wysyła tytuły ICY, zaznacz opcję tworzenia nowego pliku po zmianie tytułu. Limit czasu dotyczy całej sesji. Granice nagrań zależą od chwili wysłania tytułu przez stację.

Strumienie z dźwiękiem są zapisywane jako MPEG-TS, z obrazem, gdy format pozwala go skopiować. Dla radia z metadanymi ICY zapisywany jest oryginalny strumień audio. Odtwarzanie zależy od obsługi źródła przez FFmpeg. Niektóre źródła RTP wymagają opisu SDP zamiast samego adresu. Odtwarzacz nie przekazuje hasła HTTP do zewnętrznych segmentów playlisty.

### Pobierz multimedia

W pierwszym panelu wybierz polecenie i wklej adres strony, nagrania lub playlisty obsługiwanej przez [yt-dlp](https://github.com/yt-dlp/yt-dlp). Zamiast adresu możesz wpisać frazę. Domyślne wyszukiwanie zwraca do 30 wyników z YouTube. Do wyszukiwania w SoundCloud użyj np. `scsearch:jazz`. Adres lub fraza trafiają do odpowiedniego serwisu po zatwierdzeniu.

- F3 otwiera podgląd dźwięku. Shift+F3 włącza lub wyłącza automatyczny odsłuch przy poruszaniu się po wynikach.
- Spacja zaznacza pozycje, Ctrl+A zaznacza wszystkie. F5 pobiera zaznaczone pozycje do folderu w drugim panelu. Bez zaznaczenia pobiera tylko wskazaną pozycję.
- Przy pojedynczej pozycji oznaczonej „na żywo” Enter otwiera odtwarzacz i pozwala ustawić czas nagrania. F5 otwiera go z automatycznym nagrywaniem do drugiego panelu.
- Escape lub Backspace wraca do poprzedniej lokalizacji.

Nie wszystkie strony zwracają informację o transmisji na żywo. Dostęp zależy od serwisu, regionu i wymagań logowania. Niektóre serwisy, w tym YouTube, mogą wymagać zainstalowanego środowiska JavaScript, np. Deno lub Node.js. Amiga nie importuje ciasteczek z przeglądarki.

## Aktualizacja narzędzi multimedialnych

Amiga pobiera własny plik yt-dlp.exe z oficjalnego stabilnego wydania na GitHubie. Weryfikuje sumę SHA-256 przed użyciem. Narzędzie jest aktualizowane razem z pozostałymi składnikami lub pobierane przy pierwszym użyciu funkcji „Pobierz multimedia”, jeśli go brakuje. W tym celu uruchom Amigę bez uprawnień administratora. Instalacja yt-dlp w systemie pozostaje niezależna.

- Ctrl+F11 – uruchom polecenie „Aktualizuj narzędzia multimedialne” w menu Pomoc. Możesz dalej pracować. Po sprawdzeniu Amiga poda wynik bez przenoszenia fokusu.
- Ctrl+Shift+K – otwórz paletę poleceń i wyszukaj „multimedialne”.
- Ctrl+przecinek – otwórz ustawienia. Na karcie Audio znajdziesz pole „Aktualizuj narzędzia multimedialne w tle przy uruchomieniu”.
- Spacja – zmień stan pola.
- Alt+Z – zapisz zmianę.
- Escape – zamknij ustawienia bez zapisywania.

Automatyczne aktualizacje są domyślnie włączone. Po udanym sprawdzeniu Amiga odczeka co najmniej dobę do następnego automatycznego sprawdzenia przy starcie. Po nieudanej próbie Amiga odczeka co najmniej 15 minut przed następnym sprawdzeniem przy starcie. Ręczne polecenie działa także w czasie tej przerwy i przy wyłączonej automatyce. W czasie trwającej aktualizacji pozwala usłyszeć jej wynik bez ponownego pobierania. Ustawienie dotyczy kolejnych uruchomień.

Amiga pobiera przez Internet podpisane biblioteki odtwarzania BASS z serwisu Un4seen oraz stabilny pakiet do konwersji i wycinania nagrań FFmpeg i FFprobe z repozytorium GyanD na GitHubie. Weryfikuje tożsamość bibliotek, wersję, podpis wydawcy oraz sumę SHA-256 pakietu FFmpeg. Niepodpisane dodatki AAC i FX pozostają przy programie. Pandoc do konwersji dokumentów nadal aktualizuje instalator programu.

Nowe wersje trafiają do folderu `%LOCALAPPDATA%\AmigaFmNative\Multimedia`. Po pobraniu uruchom Amigę ponownie. Nie musisz przerywać odtwarzania ani konwersji. Brak sieci lub nieudana weryfikacja pozostawia poprzednie wersje. Gdy plik pobrany wcześniej okaże się uszkodzony, Amiga może ponownie pobrać tę samą wersję i zapisać sprawdzoną kopię w osobnym folderze. Do tego czasu dostępne pozostają składniki instalatora. Przy uruchomieniu jako administrator Amiga korzysta z narzędzi instalatora i wyłącza aktualizacje multimediów w profilu.

## Aktualizacja Amiga FM

`F11` sprawdza oficjalne wydania repozytorium TurekCom/amigafm w zakładce Releases. Po opublikowaniu nowszej wersji z instalatorem i manifestem Amiga FM zaproponuje aktualizację. Zmiany w gałęzi, tagi bez pakietu i pull requesty są dostępne w kodzie repozytorium.

Menu **Opcje** i paleta `Ctrl+Shift+K` zawierają polecenia **Zapisz kopię ustawień…** i **Wczytaj kopię ustawień…**. Podaj pełną ścieżkę pliku JSON lub użyj podpowiedzianej nazwy w Dokumentach. Kopia obejmuje Ulubione, skróty i pozostałe ustawienia. Wczytanie następuje po ponownym uruchomieniu, a poprzednia konfiguracja zostaje w `settings.before-restore.json`. Poświadczenia chronione przez Windows można odczytać na tym samym koncie Windows.

Przy zwykłym zapisie Amiga FM zachowuje ostatnią działającą kopię w `settings.last-good.json`. Po powrocie ze starszej wersji uzupełnia z niej ustawienia, których starszy program nie zapisał. Aktualne wartości i celowo usunięte przypisania pozostają zachowane.

F11 – sprawdź aktualizację Amiga FM w tle. Polecenie jest też w menu Pomoc.

W oknie z opisem zmian wybierz „Pobierz i zainstaluj”. Amiga FM sprawdzi rozmiar i sumę SHA-256 pakietu, ponownie sprawdzi go przed uruchomieniem i zachowa kopię ustawień w %APPDATA%\AmigaFmNative\settings.before-update.json. Po uruchomieniu instalatora program zamknie się. Windows może poprosić o uprawnienia administratora. Instalacja przebiega w tle bez automatycznego restartu komputera. Po zakończeniu otwórz Amiga FM ponownie. Dodatkowy sterownik Ext4Windows można wybrać osobno przy ręcznej instalacji.

Przy otwartych kopiach WebDAV okno przypomina o zapisaniu i zamknięciu dokumentów w edytorach. Podczas synchronizacji wybierz „Ponów uruchomienie” po jej zakończeniu. Amiga FM zachowa pobrany pakiet. Zmiany zapisane lokalnie zostają w kopii roboczej. Otwarcie oryginału na serwerze po aktualizacji wznawia synchronizację.

- `Alt+P` – pobierz i zainstaluj aktualizację z pierwszego okna.
- `Escape` – anuluj pobieranie, również gdy serwer przestał odpowiadać. W oknie wyniku wybierz „Zamknij”, żeby wrócić do panelu. Program usuwa pobraną część pliku.
- `Alt+U` – potwierdź uruchomienie przy otwartych kopiach WebDAV lub ponów próbę po błędzie.
- `Alt+A` – anuluj decyzję w oknie „Aktualizacja Amiga FM”.

Opcja „Sprawdzaj aktualizacje programu przy uruchomieniu” na karcie Ogólne jest domyślnie wyłączona. Po jej włączeniu Amiga FM może powiadomić o dostępnej wersji. Samo powiadomienie nie rozpoczyna instalacji. W razie błędu zapisu lub odmowy zgody Windows można ponowić próbę bez ponownego pobierania.

## Budowanie ze źródeł

```powershell
cargo build --release
```

Wynik znajduje się w `target\release\amiga_fm.exe`. Skrypt budowania przygotowuje bibliotekę `x64\nvdaControllerClient.dll` i dostępne pliki `bass*.dll` w katalogu wynikowym. Jeżeli znajdują się tam już identyczne kopie, kompilacja korzysta z nich również wtedy, gdy są załadowane w innym procesie. Zmienioną bibliotekę zastępuje dopiero po zapisaniu całości. Instalator uwzględnia dostępne biblioteki BASS.

## Budowanie instalatora

Wymagany jest Inno Setup 6. Skrypt budowania uruchamia scripts/prepare-tools.ps1. Pobiera wybrane wydania FFmpeg z FFprobe oraz Pandoca i sprawdza SHA-256 archiwów przed rozpakowaniem. Przy budowaniu bez sieci umieść oba archiwa wskazane w skrypcie w target/release/archives. Zmiana wersji narzędzi wymaga aktualizacji nazw pakietów, sum i dokumentacji przed wydaniem Amigi.

```powershell
.\scripts\build-release.ps1
```

Instalator i manifest `AmigaFM-update.json` powstaną w `installer\output`. Oficjalne wydanie o tagu `v<wersja>` powinno zawierać oba pliki. Aktualizator korzysta z kanału zwykłego.

## Test pobierania multimediów

Po przygotowaniu FFmpeg w `target/release/tools/ffmpeg` uruchom `node scripts/test-media-downloads.mjs` bez podwyższonych uprawnień. Skrypt tworzy tymczasowy profil w `target`, pobiera zweryfikowany yt-dlp z GitHuba i serwuje lokalne próbki MP3, HLS i radia ICY. Testy nie wymagają publicznej stacji radiowej ani logowania do serwisów. Opcjonalnym argumentem jest ścieżka do już skompilowanego pliku wykonywalnego testów Rust.

## Licencje i zależności

FFmpeg i FFprobe 9.1 działają jako osobne programy. [Wydanie Gyan](https://github.com/GyanD/codexffmpeg/releases/tag/9.1), [źródła FFmpeg](https://github.com/FFmpeg/FFmpeg/commit/74e4393595). Pliki LICENSE i README.txt w tools/ffmpeg zawierają licencję GPL v3 i konfigurację kompilacji.

Pandoc 3.14 jest osobnym programem (GPL 2 lub nowsza z wyjątkami opisanymi w `tools\pandoc\COPYRIGHT.txt`). [Kod źródłowy Pandoca 3.14](https://github.com/jgm/pandoc/archive/refs/tags/3.14.tar.gz). Tekst licencji: `tools\pandoc\COPYING.rtf`.

`nvdaControllerClient.dll` jest dystrybuowany na licencji LGPL 2.1. Pełna treść licencji znajduje się w `license.txt`.

Biblioteki BASS pochodzą z Un4seen Developments. BASS jest darmowy do użytku niekomercyjnego; dystrybucja komercyjna wymaga właściwej licencji BASS. Szczegóły są w `THIRD_PARTY_BASS.md`.

Obsługa archiwów korzysta z zewnętrznego programu 7-Zip dostępnego w systemie użytkownika lub w folderze narzędzi Amiga FM.

Wbudowana obsługa partycji korzysta z bibliotek [inodex](https://docs.rs/inodex/0.1.5/inodex/), [ext4-view](https://docs.rs/ext4-view/1.0.0/ext4_view/) i [rust-fs-ext4](https://docs.rs/rust-fs-ext4/0.8.0/fs_ext4/). Informacje licencyjne: `LICENSE-inodex.txt`.

Podgląd multimediów korzysta z biblioteki BASS ładowanej dynamicznie w czasie działania programu. Dla formatów video niedostępnych w BASS może zostać użyty zewnętrzny `ffplay` albo `mpv`.

## Edycja tagów w podglądzie F3

Na zwykłym lokalnym pliku MP3 lub FLAC naciśnij F3, a następnie Ctrl+E. Możesz też wybrać przycisk „Edytuj tagi…” albo tę samą pozycję z palety odtwarzacza. F1 opisuje polecenie, a Ctrl+F1 włącza pomoc skrótów. Przy własnym przypisaniu Ctrl+E do palety lub konwersji użyj przycisku.
Po otwarciu zaznaczony jest tytuł. Tab przechodzi przez pola Wykonawca i Album oraz przyciski. Delete usuwa zaznaczony tekst. Enter w polu zapisuje, Escape anuluje. Po zapisie usłyszysz „Zapisano tagi.”. Fokus wraca do podglądu F3.
Przycisk „Usuń wszystkie tagi…” usuwa także pozostałe opisy i okładkę po potwierdzeniu. Domyślna odpowiedź to Nie. Zmiany są trwałe. Program sprawdza zakodowany dźwięk przed zastąpieniem pliku i nie pozostawia kopii zapasowej.
Jeśli odtwarzacz blokuje zapis, zatrzymaj odtwarzanie przed ponowną edycją. Przy pliku z chmury, archiwum lub udziału sieciowego użyj zwykłej kopii lokalnej. Edycja zmienia plik, z którego mogą też korzystać inne programy. Nazwa pliku pozostaje bez zmian.

## F3 i odczyt przez NVDA

- Ctrl+Shift+E – czas od początku.
- Ctrl+Shift+R – czas do końca.
- Ctrl+Shift+T – całkowity czas.
- NVDA+End – stan i czas w oknie audio. Długość i przepływność pojawiają się, gdy zwróci je silnik audio.
- Ustawienia, Dostępność, Odczytuj dodatkowe komunikaty o wykonanych operacjach – dodaje nazwy do wartości czasu. Domyślnie wystarczy sama wartość, np. „1:30”.
- Ustawienia, Audio – dwa niezależne przełączniki pamięci miejsca. Oba są domyślnie wyłączone. Pierwszy dotyczy lokalnych nagrań. Drugi dotyczy lokalnych tekstów i książek. Po zamknięciu podglądu zapisywana jest pozycja kursora tekstu albo wysokość przewinięcia dokumentu. Zmiana układu strony może zmienić widoczny fragment. Nie jest zapisywany wirtualny kursor NVDA.
- EPUB – nawigacja czytnikiem po artykułach i nagłówkach. Gdy w części książki brakuje nagłówka, podgląd dodaje nazwę „Rozdział” i numer. Enter na odsyłaczu wewnętrznym nadal prowadzi do celu.


### Blokady i foldery chmur

F6 – przenieś zaznaczenie do drugiego panelu.
F5 – utwórz kopię, zachowując oryginał.
Escape – przerwij operację. Sprawdź podsumowanie zapisanych pozycji.

Gdy na dysku docelowym jest dostępny lokalny katalog tymczasowy poza synchronizacją, Amiga FM przygotowuje tam nowy folder i ponawia nadanie docelowej nazwy przy krótkiej blokadzie. Jeżeli katalog tymczasowy jest na innym dysku lub Windows nadal blokuje zmianę nazwy, program tworzy nowy folder od razu pod nazwą docelową. Pliki pojawiają się w nim stopniowo. Poczekaj na podsumowanie operacji.

Przy zapisie bezpośrednim Amiga nie łączy folderów i nie nadpisuje plików, które pojawiły się w trakcie kopiowania. Opcja „Zachowaj obie wersje” tworzy osobny folder z numerem. Po błędzie lub przerwaniu kopiowania oryginał pozostaje na miejscu, a w celu może być część plików. Sprawdź zawartość folderu przed ponowną próbą. Dla tej metody nie ma automatycznego cofania całego folderu, ponieważ w czasie synchronizacji mogą do niego trafić pliki z innych urządzeń.

Przy krótkiej blokadzie pliku Amiga FM ponawia próbę. Gdy plik jest nadal zajęty, zamknij podgląd lub poczekaj na synchronizację. Program nie próbuje obchodzić blokady przez kopiowanie i usunięcie źródła. Przy przenoszeniu między rozpoznanymi lokalnymi folderami różnych chmur lub kont pliki są kopiowane i porównywane nawet na tym samym dysku. W razie niezgodności lub przerwania weryfikacji źródło pozostaje na miejscu. Widoczna kopia lokalna wymaga jeszcze synchronizacji przez dostawcę. Jeżeli potrzebujesz potwierdzenia na drugim urządzeniu przed usunięciem oryginału, wybierz kopiowanie.
