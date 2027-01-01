# Changelog

## 0.7.0 - 2027-01-01

- Ctrl+Shift+S otwiera synchronizację lokalnych folderów Windows.
- Synchronizacja folderów obu paneli z porównaniem treści, planem zmian i kopiami odzyskiwania. Można aktualizować w jednym kierunku, utworzyć lustro lub uzgadniać zmiany dwustronnie. Usuwanie jest domyślnie wyłączone.

- W widoku dysków są dostępne rozmiar, zajęte i wolne miejsce, system plików i procent zajętości. W Ustawieniach na karcie Dyski można niezależnie wyłączyć każdą informację. Właściwości dysku są dostępne z listy lokalizacji.
- F2 domyślnie zachowuje pominięte rozszerzenie pliku. Opcję można wyłączyć na karcie Ogólne. Na karcie Dostępność można wybrać odczyt stanu zaznaczenia przed nazwą (domyślnie) lub po nazwie.
- Menu kontekstowe pokazuje dostępne polecenia. Poprawiono nawigację klawiaturą i anulowanie transferów klawiszem Escape, również podczas oczekiwania na plik.
- Bezpieczniejsze kopiowanie, obsługa archiwów z hasłem, usprawnienia serwerów i wyszukiwania oraz mniejsze zużycie zasobów w bezczynności.
- Usuwanie niezmienionych kopii tymczasowych z archiwów i serwerów oraz pozostałości przerwanych operacji i instalatorów (#23).
- Konwersja ODT i RTF wymaga Pandoca. Odczyt DOC wymaga konwertera Word lub LibreOffice, a zapis DOC wymaga Pandoca i LibreOffice.
- Podgląd i konwersja starszych polskich tekstów, metadanych Markdown i deklaracji kodowania HTML. Wybór kodowania i końców wierszy przy zapisie TXT lub Markdown.
- Wzory MathML w podglądzie Markdown, odtwarzanie miejsca w zmienionym tekście lokalnym i opcjonalne porządkowanie tekstu PDF. Rozpoznawanie skanów z numeracją stron.

## 0.6.4 - 2026-12-23

- Plik: „Pobierz z linku” z odczytem schowka, logowaniem HTTP Basic i osobnym odtwarzaczem strumieni. Nagrywanie z limitem czasu, wyciszeniem odsłuchu i podziałem po zmianie tytułu ICY.
- Plik: „Pobierz multimedia” z wynikami yt-dlp w panelu, podglądem F3 i Shift+F3 oraz pobieraniem zaznaczenia przez F5. Aktualizacje yt-dlp w narzędziach multimedialnych.
- Uszkodzone kopie BASS i FFmpeg można naprawić bez oczekiwania na publikację nowszej wersji (PR #22).

## 0.6.3 - 2026-12-21

- Okno wyboru celu kopiowania lub przenoszenia jest dostępne w przełączniku okien. Po powrocie zachowuje fokus. Na liście celów skróty schowka przypominają o wyjściu do panelu.
- Przygotowanie transferu udostępnia szczegóły na żądanie. Można sprawdzić etap otwierania pliku, zanim ruszy licznik danych. Puste liczniki „0 z 0” są pomijane.

## 0.6.2 - 2026-12-21

- F2 – pełna nazwa pozostaje w polu zmiany nazwy. Można dopisać prefiks bez zastępowania reszty tekstu. Powrót do pola zachowuje położenie kursora.
- NVDA+End – w podglądzie audio pasek stanu zaczyna się od dostępnego bitrate w kbps, potem podaje czas i stan odtwarzania.

- Przy kopiowaniu i przenoszeniu nowego folderu do chmury Amiga FM przygotowuje go poza synchronizacją, gdy jest to możliwe. Jeżeli katalog tymczasowy jest na innym dysku lub Windows blokuje zmianę nazwy, program zapisuje pliki bezpośrednio w nowym folderze. Po przerwaniu ostrzega o możliwej niepełnej kopii. Przy przenoszeniu między kontami sprawdza treść lokalnej kopii przed usunięciem źródła.
- Po powrocie do okna pytania fokus wraca do przycisku. Kolejna próba zamknięcia nie nakłada drugiego pytania na trwającą operację. Aktualizator sprawdza pobrany instalator w wątku roboczym.

## 0.6.1 - 2026-12-20

- Aktualizacja po jednej zgodzie w programie. Instalator czeka na zakończenie Amiga FM, pomija opcjonalny sterownik, nie zamyka innych aplikacji i chroni przed uruchomieniem drugiej instalacji. Pozostają zgoda Windows, ostrzeżenia WebDAV i obsługa błędów.

## 0.6.0 - 2026-12-19

- Shift+Home i Shift+End zaznaczają zakres do początku lub końca listy. NVDA potwierdza liczbę elementów także przy operacjach grupowych.
- W widoku Ctrl+Shift+H foldery chmur są wykrywane również bezpośrednio po uruchomieniu programu.
- Program szybciej zlicza pliki przed kopiowaniem i przenoszeniem oraz wcześniej reaguje na anulowanie listowania i wyszukiwania.

- Ctrl+Shift+H uzupełnia wyniki Windows o dostępne foldery Google Drive, iCloud Drive, OneDrive i Dropbox, także spoza indeksu.

- Ctrl+Shift+H domyślnie pomija także katalogi robocze Codexa, .venv i pamięci podręczne narzędzi programistycznych.

- Ctrl+Shift+0 – otwórz ulubione przypisane do zera w górnym rzędzie klawiatury. Na liście plików skrót działa także wtedy, gdy Windows pomija zwykłe zdarzenie zera. Przytrzymanie klawisza nie powtarza polecenia. W pomocy klawiatury usłyszysz opis.

- W F3 na lokalnych MP3 i FLAC działa edytor tagów pod Ctrl+E, z przyciskiem, pomocą i paletą. Tytuł, wykonawca i album, osobne usuwanie wszystkich tagów po potwierdzeniu, sprawdzanie zgodności zakodowanego dźwięku bez pozostawiania kopii.

- F3 – krótsze komunikaty czasu, pasek stanu audio dla NVDA, artykuły w EPUB i opcjonalne zapamiętywanie miejsca w lokalnych tekstach i książkach.

- Przy przenoszeniu pliku z chmury w tym samym obszarze synchronizacji można rozwiązać konflikt nazw bez kopiowania pliku i późniejszego usuwania źródła. W razie niepowodzenia Amiga próbuje przywrócić poprzednią nazwę. Gdy inny program zdąży ją zająć, obie wersje pozostają dostępne.
- Okno konfliktu przy wklejaniu lokalnych plików podaje rozmiary i daty obu wersji. Błąd zawiera nazwę pliku. Zajęty plik w grupie można pominąć, jeśli Amiga potwierdzi, że obie pozycje pozostały na miejscu.
- Przy przenoszeniu folderu między dyskami sprawdzenie źródła uwzględnia zawartość folderów zarządzanych przez usługę synchronizacji Windows.

- Na karcie „Odczyt” liczba znaków, liczba wyrazów i liczba dokumentów są osobnymi polami folderu. Możesz zmienić ich kolejność względem liczby plików, rozmiaru i czasu nagrań.
- W folderze mieszanym podsumowanie odróżnia liczbę wszystkich plików od liczby sprawdzonych dokumentów. Informacja o dokumentach tylko online nie wymaga pobierania ich treści.

- W podsumowaniu folderu usłyszysz na przykład „2 dokumenty, 17 znaków, 4 wyrazy”. Spacje nadal wliczają się do sumy.
- Szczegóły pliku domyślnie podają jeden rozmiar. Dodatkowy odczyt zajętego miejsca można włączyć na karcie „Odczyt”.
- Nowy plik trafia na swoje miejsce w kolejności sortowania także podczas dłuższego pobierania. Gdy pojawi się nad zaznaczeniem, można nadal rozszerzać i skracać ten sam zakres.

- Strzałka w lewo – w szczegółach folderu usłyszysz sam czas, na przykład „45:20”. Jeżeli pomiar jest niepełny, po wyniku usłyszysz „czas częściowy” i informację o pominiętych nagraniach.
- Strzałka w prawo – w obu panelach wybierz aplikację dla pliku pod kursorem. Gdy wybór aplikacji jest niedostępny, fokus zostaje w tym samym panelu.
- Tab – przełącz panel.
- Shift+Tab – przełącz panel w odwrotnym kierunku.
- Alt+Góra – przejdź do poprzedniej widocznej zaznaczonej pozycji. Gdy w panelu nie ma zaznaczeń, przejdź do folderu nadrzędnego.
- Alt+Dół – przejdź do następnej widocznej zaznaczonej pozycji.
- Backspace – przejdź do folderu nadrzędnego także przy zaznaczonych plikach.

Skoki działają też na listach plików w historii, wynikach wyszukiwania, obserwowanych folderach, plikach nowych i zmienionych oraz odłożonych. Zachowują zaznaczenia i nie przeskakują z końca listy na początek. Na karcie „Odczyt” skróty z klawiszem Alt nadal przesuwają pola w wybranej kolejności.

- Strzałka w lewo – sprawdź czas, bitrate i rozmiar nagrania lub łączny czas nagrań w folderze wraz z podfolderami.
- Ctrl+przecinek – na karcie „Odczyt” wybierz pola dla plików, folderów, listy, paska stanu i tytułu okna.
- Spacja – na karcie „Odczyt” zmień stan pola.
- Alt+Góra – przesuń pole wcześniej.
- Alt+Dół – przesuń pole później.
- NVDA+End – odczytaj systemowy pasek stanu w oknie głównym.
- Listy wyników i historii honorują skrót przypisany do odczytu szczegółów pliku.
- Amiga rozróżnia stały bitrate MP3 potwierdzony nagłówkiem od wartości średniej dla nagrań o zmiennym bitrate.

- Strzałka w lewo – szczegóły lokalnego folderu obejmują sumę znaków ze spacjami i liczbę wyrazów w dokumentach. Opcja dostępna na karcie „Dostępność”. Przy niepełnym odczycie program sygnalizuje pominięcia.
- Delete – przed przeniesieniem nagrania do Kosza Amiga zwalnia swój podgląd tego nagrania również przy pauzie i ponawia próbę przy krótkiej blokadzie. Anulowanie pytania zachowuje podgląd.
- F8 – działa tak samo jak Delete.

- Ctrl+F11 – zaktualizuj w tle podpisane biblioteki BASS i parę FFmpeg z FFprobe. Polecenie znajduje się też w menu Pomoc oraz w palecie poleceń.
- Na karcie Audio w ustawieniach można wyłączyć domyślne sprawdzanie i pobieranie przy starcie. Program zachowuje działające wersje oraz ustawienia odtwarzacza.
- Po chwilowej blokadzie program ponawia w tle usuwanie pustego folderu tymczasowego transferu.

## 0.5.0 - 2026-12-14

- Lokalne foldery odświeżają się po zmianach z innych programów, bez komunikatu o przeładowaniu. Opcję można wyłączyć na karcie „Operacje plikowe”.
- W odtwarzaczu F3 można wyciąć fragment lokalnego nagrania (I, O, Ctrl+X) z zachowaniem oryginału.
- Instalator przygotowuje zweryfikowane FFmpeg, FFprobe i Pandoca również dla aktualizacji przez F11.
- Przy transferze pobranych plików na dysk bez obsługi strumieni NTFS program pyta o zgodę na pominięcie oznaczenia pobrania. Inne dodatkowe strumienie pozostają chronione.
- Skróty chmur otwierają najpierw dostępne w Eksploratorze opcje przechowywania offline i zwalniania miejsca dla zaznaczenia.

## 0.4.0 - 2026-12-12

- Wyniki wyszukiwania pojawiają się w aktywnym panelu. Można objąć wyszukiwaniem podfoldery, ponownie otworzyć parametry przez Ctrl+F i wrócić przez Escape. Działają zaznaczanie, kopiowanie, przenoszenie, usuwanie i odsłuch Shift+F3.
- Lista partycji i ich zawartość są dostępne w panelach. Dodano uruchamianie Amiga FM, programów EXE i instalatorów MSI z uprawnieniami administratora przez UAC.
- Poprawiono przenoszenie do Kosza Windows ze ścieżek z różnymi separatorami.
- Instalator zawiera Pandoc 3.14 do konwersji dokumentów.
- Dodano zapis i wczytanie kopii ustawień JSON oraz ochronę skrótów i Ulubionych po ponownym zapisie przez starszą wersję. F11 wyjaśnia, skąd pochodzą aktualizacje.
- W Ulubionych (`Ctrl+D` lub `Ctrl+T`) wpisanie liter prowadzi bezpośrednio do folderu, jeśli jest jedynym pasującym wpisem na widocznej liście.
- Tab i Shift+Tab przełączają listy plików z własnymi etykietami. Pole „Filtruj” ma osobną etykietę dostępną podczas filtrowania.

- W konflikcie nazw „Wykonaj dla wszystkich” pozwala zastosować decyzję do kolejnych zgodnych konfliktów bieżącego transferu. Pomijanie konfliktów zachowuje działanie dla nowych plików.

- Alt+F5 pozostawia fokus w panelu źródłowym. Przy zapisaniu archiwum w innym folderze zachowuje wskazany plik i odświeża widoczny folder docelowy.
- Alt+Shift+K konwertuje TXT i HTML do DOCX i EPUB z Pandocem. Obsługuje także konwersję między DOCX i EPUB oraz zapis z obu tych formatów do TXT.
- Delete na liście Ulubionych odczytuje potwierdzenie usunięcia i pozostawia fokus na sąsiedniej pozycji tej samej listy.

- Przypisanie skrótu z listy ulubionych pozostawia fokus na wskazanym wpisie i odczytuje potwierdzenie. Enter i skrót przejścia otwierają lokalizację.

- Po kopiowaniu, przenoszeniu i wypakowaniu do drugiego panelu fokus pozostaje w panelu źródłowym. Po przeniesieniu wskazanej pozycji kursor pozostaje przy najbliższej widocznej pozycji źródłowej.

## 0.3.0

- Lista lokalizacji pokazuje partycje dysków, także ukryte i bez przypisanej litery. Partycje otwierają się w panelu. Tab i Shift+Tab przełączają panele bez utraty pozycji i zaznaczenia.
- Czytnik ext4 poprawnie otwiera katalogi indeksowane z sumami kontrolnymi. Na zgodnych, niezamontowanych woluminach ext4 może dodawać nowe pliki i katalogi bez sterownika. Nie nadpisuje ani nie usuwa danych.
- Instalator na Windows x64 oferuje opcjonalny Ext4Windows z WinFsp. Po zamontowaniu zgodnego woluminu do zapisu można korzystać ze zwykłych operacji w Amiga FM.

## 0.2.0 - 2026-12-10

- Alt+F5 otwiera okno pakowania. Alt+F9 wypakowuje do drugiego panelu po potwierdzeniu z nazwą źródła i ścieżką celu. Oba przypisania można zmienić w Ustawieniach.

- Menu Plik i menu kontekstowe grupują kopiowanie i przenoszenie obok wyboru folderu i transferów do chmur. „Cofnij”, „Podgląd” i „Ulubione” mają krótkie nazwy. Ctrl+T i Ctrl+D otwierają Ulubione. Ctrl+Shift+V wybiera cel dla plików ze schowka lub dla przenoszonego wskazania, gdy schowek nie zawiera plików.
- Menu Google Drive uwzględnia wirtualne dyski klienta Google. Alt+Shift+L bezpośrednio wywołuje jednoznaczne polecenie kopiowania łącza klienta chmury, w tym „Kopiuj link do schowka” w Google Drive i „Kopiuj łącze do Dropbox”. Gdy trzeba wybrać polecenie, pojawia się menu. Skróty przejścia do chmur odczytują nazwę dostawcy i pierwszą pozycję.
- Strzałka w lewo podaje znaki ze spacjami i wyrazy w tekście, DOCX, EPUB oraz w tekście odczytanym z PDF.

- Potwierdzenie kopiowania i przenoszenia zaczyna od nazw źródeł i folderu docelowego. Przyciski wyboru podają najpierw nazwę, potem cyfrę.
- Delete i F8 korzystają z jednego ustawienia potwierdzania Kosza Windows. Shift+Delete i Shift+F8 mają osobną opcję potwierdzania trwałego usunięcia, włączoną domyślnie.
- Menu poleceń chmury i łączy po otwarciu z klawiatury od razu wskazuje pierwszą dostępną pozycję. NVDA może ją odczytać bez dodatkowej strzałki.
- W polach wyszukiwania, ustawień połączenia i tworzenia archiwum można wpisać dłuższy tekst niż szerokość pola. Przy wpisywaniu pole przewija się poziomo.
- Tekstowy podgląd i konwersja PDF bez znaczników czytają dwie rozpoznane kolumny od lewej do prawej. Wiersze na całą szerokość zachowują swoje miejsce.
- Odczyt kolumn w podglądzie F3 i konwersji działa również na skanach PDF, gdy OCR rozpozna słowa i ich położenie pozwala ustalić kolejność.
- W tekście PDF bez znaczników pojawiają się zapisane linki do innych stron dokumentu oraz adresów HTTP i HTTPS. Podpisy rozpoznane w treści stają się linkami. Pozostałe odsyłacze są dostępne pod koniec strony. Linki działają też po konwersji do HTML i Markdown.

- Szybko wpisana sekwencja liter emituje jedno zdarzenie fokusu na końcowej pozycji. Strzałki i polecenia plikowe od razu korzystają z wyniku.
- Otwarty panel podąża za folderem po przeniesieniu i zmianie nazwy, także w podfolderze lub otwartym archiwum. Lokalne cofnięcie aktualizuje ścieżkę panelu i historii przejść.
- Ulubione zachowują skróty i własne nazwy po przeniesieniu, zmianie nazwy i cofnięciu operacji w folderach Windows.
- Odłożone pliki śledzą zmianę nazwy, przeniesienie do innego folderu Windows i cofnięcie. Po wyborze „Zachowaj obie wersje” lista wskazuje plik pod nadaną nazwą.
- Ctrl+X wycina widoczne zaznaczone pliki także w historii, wynikach wyszukiwania, obserwowanych folderach i odłożonych plikach. Udane wklejenie odświeża widoczne foldery źródłowe i porządkuje historię otwarć. Ctrl+Z potrafi przywrócić usunięte odwołania przy cofnięciu przeniesienia.
- Shift ze strzałką w górę lub w dół zaznacza zakres także w wynikach wyszukiwania, historii otwarć, nowych i zmienionych plikach, obserwowanych folderach oraz odłożonych plikach.
- Konwersja z F3 zostawia otwarty dokument lub odtwarzacz. Po zapisie albo anulowaniu wraca fokus podglądu, a odtwarzacz zachowuje tryb odtwarzania i granice fragmentu.
- W F3 na HTML i Markdown Ctrl+U przełącza „Źródło” i „Podgląd”. W widoku czytania NVDA+Spacja przełącza tryby NVDA. F1 rozróżnia skróty podglądu i źródła.
- F3 pokazuje ODT i RTF w widoku czytania z NVDA+Spacja, gdy dostępny jest Pandoc. W oryginale PDF fokus zaczyna na przycisku „Pokaż tekst PDF”, który Enterem otwiera nawigowalny widok tekstu.
- F3 otwiera dokumenty Word 97–2003 DOC w widoku czytania, gdy dostępny jest konwerter z klasycznej instalacji Microsoft Word. Obsługuje pliki do 16 MiB i pozwala anulować wczytywanie przez Escape.
- Wyłączono zmianę nazwy w wynikach wyszukiwania. Ctrl+F wraca do pola wyszukiwania.
- Strzałka w dół w wyszukiwaniu plików pokazuje historię także przy wypełnionej frazie. W widoku czytania F3 Ctrl+Shift+F otwiera wyszukiwanie tekstu WebView2, gdy funkcja jest dostępna. F1 przypomina również o wyszukiwaniu tekstu przez NVDA.
- Podgląd zwykłego tekstu i nagrań podaje nazwę pliku w tytule okna. F1 pokazuje skróty również w podglądzie tekstu bez konwersji. Tytuły okien połączeń, wyników wykrywania i uprawnień SFTP są dostępne dla czytnika ekranu.
- Obserwowane foldery pokazują zapisane wyniki od razu. Otwarcie i F5 sprawdzają zmiany w tle, zachowując filtr, fokus i zaznaczenia na liście.
- Trwałe usunięcie zatrzymuje cofanie wcześniejszych operacji. Po częściowym usunięciu panele pokazują rzeczywisty wynik. Usunięcie lokalnego dowiązania katalogu zachowuje jego cel.
- Wyszukanie „cofnij kosza” w palecie wskazuje cofanie operacji plikowej, gdy cofnięcie jest dostępne.
- Alt+Shift+K zapisuje odczytany tekst i strukturę PDF w edytowalnym DOCX albo w EPUB, gdy dostępny jest lokalny Pandoc. Podgląd EPUB obsługuje odsyłacze między rozdziałami.
- Tekst oznaczonego PDF, eksport HTML i podgląd wyeksportowanego Markdown zachowują odsyłacze do innych stron dokumentu.
- Shift ze strzałką w górę lub w dół zaznacza zakres w obu panelach. Ctrl+X wycina wszystkie widoczne zaznaczone pozycje.
- Ctrl+Shift+C i Ctrl+Shift+V przechodzą od razu na pierwszy cel z tytułem „Kopiuj do” lub „Przenieś do”. Wiersz zaczyna się od numeru i nazwy folderu. F1 przypomina sposób wyboru celu.
- Alt+Shift+C krótko potwierdza zapis pełnej ścieżki do schowka.
- Ctrl+D ustawia fokus na pierwszym ulubionym. Po nazwie wpisu pojawia się przypisanie, na przykład „Sideload, 1”. Dodatkowe komunikaty w Dostępności włączają zapowiedź „Ulubione”.
- F2 zmienia nazwę wpisu lub folderu w zapisywalnym ZIP, 7z, TAR albo WIM. Delete i F8 otwierają potwierdzenie „Usuń z archiwum”. Ctrl+Z cofa zmianę nazwy, usunięcie i utworzenie folderu.
- Ctrl+Z cofa utworzenie pustego lokalnego folderu przez F7 lub pliku przez Shift+F4. Program sprawdza tożsamość pozycji i przenosi ją do Kosza Windows.
- Odczyt tekstu PDF i eksport do HTML pokazują zapisany w PDF-ie spis treści z odsyłaczami do stron. Działa również dla PDF bez znaczników i dla skanów po rozpoznaniu tekstu.

- Ctrl+Z cofa F5 i F6 do otwartego ZIP, 7z, TAR lub WIM. F6 sprawdza zapakowaną zawartość przed przeniesieniem źródeł. Cofanie przywraca przeniesione źródła i poprzednie archiwum.

- Ctrl+Z przywraca poprzednią wersję ZIP, 7z, TAR lub WIM po przeniesieniu F6 do lokalnego folderu z dostępnym Koszem Windows. Zmienione archiwum lub kopia wstrzymują cofnięcie.

- F6 przenosi pliki i foldery z zapisywalnego archiwum ZIP, 7z, TAR lub WIM do lokalnego folderu. Amiga sprawdza kopie docelowe i pozostałe wpisy archiwum przed podmianą źródła.

- Ctrl+Z cofa operacje plikowe także z wyników wyszukiwania, historii otwarć, ostatnich plików z indeksu Windows, obserwowanych folderów i listy odłożonych plików.

- F7 tworzy pusty folder w otwartym archiwum ZIP, 7z, TAR lub WIM. Amiga przygotowuje i sprawdza aktualizację przed podmianą pliku.

- F3 otwiera podgląd, a F4 przypisany edytor pliku pod kursorem w wynikach wyszukiwania, historii, obserwowanych folderach i odłożonych plikach. Lista zachowuje filtr, zaznaczenia i wskazany plik.

- Alt+Shift+K rozpoznaje dźwięk w pojedynczym pliku Windows bez rozszerzenia lub z nieznanym rozszerzeniem i udostępnia wybór formatu konwersji audio.

- Ctrl+S zapisuje zaznaczony w F3 fragment nagrania z archiwum albo serwera. Dla strumieniowanych plików o znanym rozmiarze polecenie „Przygotuj nagranie do zaznaczania” w menu Fragment pobiera kopię do przewijania.

- Alt+Shift+K konwertuje pliki z archiwów i serwerów, również z podglądu F3. Okno pozwala wybrać lokalny folder drugiego panelu lub wpisać ścieżkę do innego folderu.
- Enter na rozwiniętej liście konwersji zachowuje format lub folder wskazany strzałkami. Escape przywraca poprzednią pozycję. Przytrzymanie klawisza nie przechodzi automatycznie do kolejnej czynności.

- F3 otwiera PDF z archiwum lub serwera. Ctrl+T i paleta podglądu udostępniają tekst dokumentu oraz OCR. Karta Dostępność pozwala włączyć otwieranie tekstu bezpośrednio przez F3. Kopia używana do podglądu jest tymczasowa.
- Przy zmianie aktywnego panelu Amiga mówi „lewy” lub „prawy”, jeśli odczyt panelu jest włączony.
- Główne menu kontekstowe zaczyna się od typowych operacji plikowych. Ulubione są zgrupowane, a zbiorcze dodawanie jest dostępne przy zaznaczeniu kilku pozycji.
- Menu chmur używa krótkich nazw dostawców. Jeśli klient udostępnia rozpoznane polecenie „Udostępnij”, trafia ono na początek menu udostępniania i łączy. Polecenie przejścia do Eksploratora jest w głównym menu kontekstowym. Skrót do menu innej chmury podaje jej nazwę.

- F3 otwiera nagrania z archiwów w odtwarzaczu. Shift+F3 pozwala zostawić nagranie w tle albo włączyć odtwarzanie podczas chodzenia po liście archiwum. Kopia służąca do odtwarzania jest tymczasowa.

- Shift+Enter i Ctrl+Enter otwierają tymczasową kopię pliku z archiwum w wybranej lub szybkiej aplikacji. F4 zapisuje kopię pod wybraną ścieżką i otwiera ją w edytorze.

- Aktualizator czeka z uruchomieniem instalatora podczas synchronizacji dokumentu WebDAV. Ponowienie korzysta z pobranego pakietu. Przy otwartych kopiach roboczych okno przypomina o zapisaniu dokumentów.

- F4, Ctrl+Enter i Shift+Enter otwierają obsługiwane dokumenty WebDAV w przypisanym edytorze, szybkiej aplikacji lub programie z listy. Zapis kopii roboczej korzysta z warunkowego zapisu na serwerze tak samo jak przy otwarciu domyślną aplikacją.

- Alt+Shift+K konwertuje pliki Markdown do DOCX i EPUB przy dostępnym Pandocu. Eksport zachowuje strukturę dokumentu, przypisy i lokalne obrazy PNG lub JPEG.

- Ctrl+B odkłada pliki z paneli, wyników wyszukiwania i historii do listy „Odłożone pliki”. Ctrl+Shift+B otwiera tę listę. Wpisy pozostają w profilu po restarcie i można je zaznaczyć, skopiować razem albo usunąć z listy przez Delete.

- Własne wykluczenia w wynikach Ctrl+Shift+H uwzględniają całą gałąź folderu przy pobieraniu danych z indeksu. Listę pełnych ścieżek edytuje się na karcie „Historia plików” lub przez polecenie „Wykluczone foldery…” w wynikach.
- Kopiowanie, przenoszenie, wklejanie i przygotowanie schowka działają bez automatycznych procentów ani raportu o zapisanych plikach, także po aktualizacji z wcześniejszych ustawień. Przy dłuższej operacji szczegóły są pod strzałkami. Escape anuluje operację. Konflikty i błędy są zgłaszane.
- Strzałka w lewo odczytuje rozmiar pliku raz, jeśli jego rozmiar na dysku brzmi tak samo. Różniąca się wartość nadal jest podawana.
- Odtwarzacz F3 domyślnie przewija i przełącza pauzę bez zapowiedzi. Ctrl+Shift+M w odtwarzaczu i opcja na karcie Audio przełączają jego komunikaty. Cyfry ogłaszają docelowy procent po włączeniu zapowiedzi. Polecenia odczytu czasu działają niezależnie.
- Obserwowane foldery mają wspólne z wynikami indeksu zaznaczanie, F2, kopiowanie do schowka, operacje z wyborem folderu i szybkie filtry. Alt+Shift+F pozwala zmieniać cyfry filtrów z obu list. Delete w obserwowanych folderach nadal ukrywa wpis do kolejnej zmiany pliku.
- Ctrl+F3 sortuje według nazwy, Ctrl+F4 według rozszerzenia, Ctrl+F5 według modyfikacji, a Ctrl+F6 według rozmiaru. Wybranie bieżącego kryterium odwraca kierunek. Sortowanie używa wczytanych danych i zachowuje zaznaczenia, filtr oraz wskazane pozycje.
- Ctrl+Z w panelach cofa lokalną zmianę nazwy lub przeniesienie z bieżącej sesji. Program sprawdza tożsamość przeniesionej pozycji i dostępność starej nazwy. Cofanie uwzględnia pliki pozostawione pod osobną nazwą po wybraniu „Zachowaj obie wersje”.
- Ctrl+Shift+H w wynikach indeksu pozwala zaznaczać pliki, zmieniać nazwę, kopiować pliki i ścieżki oraz wskazywać folder docelowy kopiowania i wklejania. Polecenia uwzględniają filtr i bieżące przypisania klawiszy.
- Foldery systemu i aplikacji są domyślnie pomijane w zapytaniu Ctrl+Shift+H do indeksu Windows. Opcja znajduje się na karcie Ogólne.
- Szybkie filtry w wynikach indeksu używają tych samych nazw i przypisań cyfr co panele oraz zachowują filtr tekstowy podczas wyboru i odświeżenia.
- Alt+Shift+K wyodrębnia tekst z PDF do TXT lub HTML i używa lokalnego OCR Windows na stronach bez tekstu. W F3 Ctrl+T otwiera tekst PDF do czytania. HTML zachowuje kolejność i nagłówki stron.
- Alt+Shift+K pozwala konwertować statyczne obrazy PNG, JPEG, WebP i BMP. Zapis zachowuje orientację. PNG i bezstratny WebP zachowują przezroczystość.
- Alt+Shift+K konwertuje też WAV, MP3, Ogg Vorbis i FLAC przy dostępnym FFmpeg. Program weryfikuje strumień przed zapisem i zostawia oryginał. Format, miejsce zapisu i obsługa konfliktu są dostępne z klawiatury.
- Alt+Shift+K rozpoznaje zawartość obsługiwanego nagrania przed otwarciem pola „Format docelowy”. Przykładowo obsługuje nagranie AAC zapisane jako M4A. Dodano konwersję AIFC oraz ścieżek dźwiękowych z MKV i TS. Przy nieczytelnym nagraniu komunikat wskazuje jego nazwę.
- Alt+Shift+K otwiera też wybór formatu dla ALAC, CAF, APE, WavPack (WV), AC-3, E-AC-3, AMR, AU i DSF.
- Obsługa archiwów może używać przenośnego 7-Zip w folderze narzędzi Amiga FM. Pakowanie i wypakowywanie mają w menu, pomocy F1 i palecie wspólne nazwy oraz warunki dostępności.
- Shift+Enter, Ctrl+Enter i F4 otwierają też pliki z SFTP, FTP, FTPS, HTTP, HTTPS i NFS oraz pliki WebDAV otwierane w trybie kopii lokalnej. F4 zapisuje wskazaną kopię do edycji. Pobieranie i anulowanie chronią istniejący plik docelowy.
- Wyszukiwanie, filtry plików i zaznaczanie po nazwie dopasowują maski do całej nazwy. `glob:` obsługuje zakresy i zbiory znaków, a `text:` włącza dosłowne dopasowanie fragmentu.
- Wybór formatu konwersji audio jest dostępny również dla plików M4A, M4B, AAC, Opus, OGA, AIFF i WMA. Przy nieobsługiwanym rozszerzeniu Amiga podaje przyczynę.
- Alt+Shift+K rozpoznaje też nagrania MPEG Audio i Matroska Audio. Z plików MP4, MOV, WebM, M2TS, MPE, MPEG i MPG zapisuje ścieżkę dźwiękową. Gdy zaznaczono playlistę M3U, M3U8 albo PLS, Amiga prosi o wskazanie pliku z nagraniem.
- W F3 można ustawić granice klawiszami I i O, przejść do nich przez Shift+I i Shift+O oraz zapisać fragment pod Ctrl+S. Zapis tworzy osobny plik. Przycisk „Fragment…” otwiera menu fragmentu. Ctrl+Shift+K otwiera paletę odtwarzacza, która zawiera dostępne polecenia fragmentu.
- HTML można konwertować na TXT lub Markdown z panelu, podglądu F3 oraz list plików obsługujących konwersję. Markdown zachowuje m.in. nagłówki, listy, linki i proste tabele. Pomoc WebView opisuje nawigację znakami, słowami, akapitami i elementami dokumentu w trybie przeglądania NVDA.
- Szybkie przenoszenie do Kosza bez potwierdzenia nie otwiera okna postępu. Po włączeniu dodatkowych komunikatów NVDA odczytuje „Przeniesiono do Kosza Windows”.
- F8 przenosi do Kosza tak samo jak Delete. Shift+F8 i Shift+Delete otwierają potwierdzenie trwałego usunięcia. Okna F2 i F7 od razu ustawiają fokus w polu nazwy oraz mają przyciski „Zmień nazwę” i „Utwórz folder”.
- Lewa strzałka na folderze dostępnym dla Windows oblicza liczbę plików, podfolderów i rozmiar w tle. Przy udostępnianiu nazwę pliku odczytuje systemowy panel Windows.
- Szybki filtr mówi samą nazwę, np. „Dokumenty”. Karta Dostępność osobno włącza odczyt liczby elementów po wejściu do folderu lub odświeżeniu listy.
- Ctrl+Shift+U otwiera Dokumenty, Ctrl+Shift+J otwiera Pobrane, a Ctrl+Shift+strzałka w lewo odczytuje dostępne daty wskazanej pozycji.
- Strzałka w lewo na lokalnym EXE odczytuje firmę z metadanych i podpisującego. Wynik rozróżnia podpis osadzony, katalogowy, brak podpisu i błąd weryfikacji. Sprawdzanie podpisu działa na żądanie i korzysta z lokalnych danych Windows.
- Ctrl+Z cofa kopiowanie po utworzeniu nowych lokalnych plików lub folderów. Sprawdza kopie i ich zawartość, po czym przenosi je do Kosza. Działa także po wklejeniu oraz po wybraniu „Zachowaj obie wersje”.
- Ctrl+Z przywraca lokalne pliki i foldery przeniesione w tej sesji do Kosza Windows. Pozycje wracają pod dawne nazwy, gdy są wolne.
- Kopiowanie i wklejanie w Windows zachowuje dodatkowe strumienie NTFS plików i folderów. Ctrl+Z sprawdza te strumienie przed cofnięciem kopiowania.
- Przy kopiowaniu lub przenoszeniu w lokalnych folderach z obsługą Kosza okno konfliktu podaje, kiedy „Zastąp” zachowa poprzednią wersję. Ctrl+Z przywraca zachowaną pozycję, gdy obie wersje są dostępne i niezmienione.
- Ctrl+U otwiera folder profilu Windows. Skrót jest też dostępny w Nawigacji, pomocy i palecie poleceń.
- Ctrl+O, Ctrl+G, Ctrl+I i Ctrl+P prowadzą do OneDrive, Google Drive, iCloud Drive i Dropbox. Dodanie Shift otwiera polecenia dostawcy dla zaznaczenia. Przejście do Eksploratora zachowuje zaznaczenie i daje dostęp do nowego menu Windows. Ręczne przypisania skrótów i folderów pozostają w ustawieniach.
- Menu kontekstowe zawiera podmenu „Kopiuj do chmury” i „Przenieś do chmury”. Wybór konta i folderu prowadzi do potwierdzenia i zwykłej obsługi konfliktów. Dla pozycji z folderu zarejestrowanego w Windows można otworzyć oryginalne podmenu dostawcy dostępne w klasycznym menu powłoki. Menu Nawigacja otwiera lokalny folder Dropbox.
- Ctrl+Shift+D dodaje wskazaną pozycję do ulubionych lub usuwa jej zapisany wpis wraz z przypisaną cyfrą. Na liście Ctrl+D Ctrl+Shift+D usuwa wpis tak samo jak Delete.
- Skok do ulubionego folderu podaje nazwę folderu i wskazuje pierwszą pozycję. Ctrl+D odczytuje nazwę wpisu przed jego przypisaniem. Wolne klawisze są w widoku „Skrót…”. Zastąpiony wpis pozostaje na liście ulubionych.
- „Zapisz obie kopie” (`Alt+B` na liście kopii roboczych WebDAV) pozwala zapisać własny dokument pod wolną nazwą w folderze oryginału. Po zajęciu nazwy w trakcie transferu program wraca do pola nazwy.
- Enter na dokumencie WebDAV otwiera kopię w aplikacji Windows. Przy obsłudze znaczników wersji przez serwer HTTPS zapis wraca do tej samej lokalizacji. Przy konflikcie program zachowuje lokalną kopię. „Kopie robocze WebDAV” w menu Plik i palecie pokazują zachowane pliki także po ponownym uruchomieniu programu.
- Szybkie filtry Alt+Shift+1–5 obejmują dokumenty, audio, obrazy, aplikacje i rozszerzenie pliku pod kursorem. Alt+Shift+F zarządza przypisaniami, a Alt+Shift+0 czyści filtr. Escape anuluje edycję filtru i zachowuje filtr po powrocie do panelu.
- F3 obsługuje EPUB i lokalny PDF. DOCX korzysta z nawigacji WebView2 i trybów NVDA. Alt+Shift+K otwiera konwersję TXT na HTML, HTML na TXT, Markdown na HTML lub TXT oraz EPUB i DOCX na HTML z panelu, podglądu, wyników wyszukiwania lub historii plików.
- Alt+Shift+K konwertuje również zaznaczone dokumenty w panelach, wyszukiwaniu oraz na listach nowych i zmienionych plików. Dialog wybiera wspólny format i zapis obok źródeł lub w folderze drugiego panelu. Przy zajętej nazwie można pominąć wynik lub zachować obie wersje.
- „PDF z nawigacją” zapisuje TXT, HTML, Markdown, DOCX i EPUB jako oznaczony PDF. WebView2 zapisuje strukturę dokumentu i tworzy zakładki z nagłówków.
- Podgląd tekstu i konwersja na HTML zachowują kolejność czytania, nagłówki, listy, tabele i linki internetowe oznaczonych PDF o obsługiwanej strukturze.
- „Markdown (MD)” zapisuje TXT, HTML, Word, EPUB i PDF w jednym wspólnym formacie, także dla zaznaczenia dokumentów różnych typów. Przy PDF ze skanu działa OCR.
- Ctrl+Shift+L odczytuje folder, Ctrl+Enter przechodzi do folderu wyniku, a lewa strzałka czyta parametry pliku. Karta Dostępność oddzielnie przełącza automatyczny odczyt folderu i parametrów w wynikach i historii.
- Mini odtwarzacz może uruchamiać się automatycznie i wznawiać lokalne pliki. Cyfry skaczą co 10 procent, Home wraca na początek, a End przechodzi 30 sekund przed końcem. Ctrl+Shift+E, R i T podają czasy. BASS FX umożliwia regulację tempa z zachowaniem wysokości dźwięku.
- Shift+F3 przenosi bieżące audio w tło. Shift+Spacja i poziome strzałki z modyfikatorami działają w panelu podczas odtwarzania w tle.
- Shift+Delete i Shift+F8 pytają o trwałe usunięcie z fokusem na „Usuń trwale”. Potwierdzenie przeniesienia do Kosza można wyłączyć w ustawieniach. Po usunięciu fokus przechodzi na najbliższy zachowany plik.

- F3 otwiera widok czytania HTML, Markdown i DOCX w WebView2. Podgląd udostępnia NVDA nagłówki, linki, listy i tabele. Ctrl+U przełącza HTML i Markdown na tekst źródłowy.
- Spacja w odtwarzaczu F3 rozpoczyna, wstrzymuje i wznawia odtwarzanie. Dodano rozpoznawanie rozszerzeń `.mpga` i `.mpe` dla źródeł MPEG.

- Ctrl+F otwiera wspólne wyszukiwanie. Enter zaczyna od bieżącej lokalizacji i przechodzi do kolejnych poziomów podfolderów. Alt+Z wybiera zakres, a strzałka w dół w pustym polu otwiera historię fraz. Dotychczasowe zapisane wyszukiwania nadal działają.
- Wyniki wyszukiwania obsługują parametry, odczyt folderu, zaznaczanie plików, Ctrl+C i kopiowanie ścieżek. Ctrl+F z wyników pozwala zmienić wzorzec lub zakres. Domyślne Ctrl+Shift+F jest wolne.
- Pola wyszukiwania, listy wyboru, filtr panelu i zaznaczanie po nazwie obsługują maski i wyrażenia regularne z przedrostkiem re:.
- Ctrl+strzałka w górę i Ctrl+strzałka w dół przechodzą między widocznymi plikami o tym samym rozszerzeniu.

- Jeśli dwie litery nie pasują do początku nazwy ani inicjałów, szybka nawigacja sprawdza ostatnią literę jako początek nowej nazwy.
- Lewa strzałka odczytuje same wartości, np. „12,4 MB”, „48 na 27 pikseli” lub „520 znaków”. Zależnie od lokalnego pliku podaje także ilość miejsca na dysku lub parametry audio.
- Prawa strzałka i Shift+Enter otwierają listę aplikacji pliku pod kursorem, również przy zaznaczeniu innych plików. Escape lub lewa strzałka na liście wraca do pliku.

- Cyfra w oknie wyboru wykonuje domyślnie przypisaną opcję. Karta Dostępność pozwala włączyć dodatkowe potwierdzenie Enterem. W potwierdzeniach NVDA od razu czyta pytanie, a fokus trafia na domyślny przycisk. Tab i strzałki zmieniają wybór.
- W dużych folderach filtr Ctrl+K odświeża wyniki po krótkiej przerwie w pisaniu, a Enter od razu stosuje aktualny tekst.

- Ctrl+Shift+H pokazuje nowe i zmienione pliki z obserwowanych folderów, z datą wykrycia i możliwością przejścia do pliku.
- Obserwowane foldery stosują ustawienie „Pokazuj ukryte pliki i foldery” także do zawartości ukrytych podfolderów i zachowują zapis zmian po przełączeniu opcji.
- Ctrl+Shift+H korzysta z indeksu Windows, a z listy można przejść do własnych obserwowanych folderów. Karta Dostępność pozwala wyciszyć dodatkowe komunikaty przy otwieraniu obu widoków historii.
- Ctrl+Shift+H od razu ustawia fokus na liście. Indeks wczytuje się w tle, a F5 aktualizuje listę w tym samym oknie i zachowuje wskazany plik.
- Obserwowane foldery pod Ctrl+Shift+H zgłaszają niepełne sprawdzenie i zachowują poprzedni stan niedostępnych folderów do ponownej próby.

- Ctrl+H pokazuje wspólną dla obu paneli historię lokalnych plików otwartych przez Amiga FM. Listę można filtrować, przejść do folderu i usuwać z niej wpisy.

- Odtwarzacz pod F3 obsługuje cztery długości skoku, zmianę prędkości i przywracanie 1,00×. F1 pokazuje skróty dostępne dla bieżącego odtwarzania.
- Shift+F4 pozwala tworzyć plik bez otwierania edytora, zgodnie z ustawieniem na karcie Ogólne.
- Cyfry docierają do potwierdzeń także bezpośrednio przez kontrolki. Wskazanie zostaje zapamiętane do zatwierdzenia Enterem lub zmiany fokusu.
- Aktualizator F11 zapisuje kopię ustawień przed uruchomieniem sprawdzonego instalatora. Przy błędzie zapisu można ponowić próbę z pobranego pliku.
- Cyfry w pytaniach ustawiają fokus na przycisku także wtedy, gdy czytnik lub klawiatura przekazuje cyfrę jako znak. Enter zatwierdza. Udane usunięcie zamyka okno postępu i podaje krótki komunikat.
- Skróty cyfr do przejścia i przypisania ulubionego działają w obydwu panelach, podczas filtrowania oraz w oknie Ctrl+D.
- Zaznaczony wiersz ma etykietę „zaznaczone”. Na karcie Dostępność można osobno ustawić krótkie komunikaty o zmianach zaznaczenia w mowie i brajlu.
- F3 otwiera tekst bezpośrednio z archiwum. Podgląd dużego pliku pokazuje pierwsze 256 KiB. Escape anuluje oczekiwanie albo zamyka podgląd i wraca do pliku.
- W ulubionych F2 zmienia nazwę wpisu, Delete od razu usuwa wpis i zwalnia jego cyfrę, zachowując filtr, a Alt+Shift+C kopiuje ścieżkę pozycji dostępnej dla Windows. F1 pokazuje bieżące przypisania.
- Przy przechodzeniu strzałkami, klawiszami Home, End, Page Up i Page Down lub przez wpisanie nazwy w aktywnym oknie NVDA otrzymuje wskazanie wiersza z samej listy, bez powtórnego odczytu nazwy przez Amiga FM.
- Page Up i Page Down w panelach plików przechodzą o jedną stronę. Home i End przechodzą do pierwszego lub ostatniego wiersza.
- Wspólny wybór celu dla kopiowania, przenoszenia i wklejania pokazuje najczęściej używane foldery po zakończonych transferach. Wyczyść historię, aby usunąć ostatnie cele i liczniki. W obu widokach można szukać folderów bez wpisywania polskich znaków.
- Klawisz Menu kontekstowe otwiera menu Amiga FM. Klasyczne menu Windows jest dostępne na końcu listy i bezpośrednio pod Ctrl+Shift+F10.
- Potwierdzenie F5 i F6 od razu podaje nazwę lub liczbę pozycji oraz cel. Enter zatwierdza operację, a Escape ją anuluje.
- W ustawieniach można wyłączyć odczyt nazwy panelu przy przełączaniu i włączyć pokazywanie ukrytych pozycji lokalnych. Lista lokalizacji zaczyna się od dysków i prowadzi do jednej wspólnej listy ulubionych.

- Komunikat podczas trwającego systemowego wyboru aplikacji podpowiada bieżący skrót listy Amiga FM. Gdy skrót został usunięty, wskazuje nazwę polecenia w menu i palecie.

- Wybór folderu docelowego obejmuje zapisywalne ulubione i ostatnie cele z połączeń sieciowych. Folder można wskazać bez zmiany drugiego panelu.
- Schowek plików z serwera sprawdza źródło w tle i pozwala przerwać oczekiwanie klawiszem Escape. Pobrane kopie zachowują poprawne nazwy Windows, a nowsza zawartość schowka pozostaje dostępna.
- Amiga FM podczas przygotowania F5 i F6 zlicza pliki w tle. Gdy oczekiwanie się przedłuża, Escape przerywa przygotowanie i wraca do listy plików przed rozpoczęciem transferu.
- Wybór folderu docelowego otwiera zapisane ulubione i ostatnie cele od razu. Program sprawdza wskazany folder po zatwierdzeniu. Po błędzie lub anulowaniu sprawdzania kursor wraca na wybraną pozycję.
- Po wklejeniu plików wyciętych w Eksploratorze schowek zachowuje tylko pozycje, które pozostały w źródle. Gdy wszystkie zostały przeniesione, wycięcie zostaje zużyte. Dane skopiowane do schowka w trakcie transferu pozostają dostępne.
- Gdy F6 wymaga skopiowania pozycji, Amiga FM porównuje stan lokalnego źródła przed kopią i przed usunięciem. Jeśli wykryje zmianę, zachowuje źródło i informuje o zapisanej kopii, także pod nazwą z numerem.
- Wyniki wyszukiwania rekurencyjnego podają folder przy nazwie pliku lub podfolderu. NVDA odczytuje lokalizację podczas nawigacji i zaznaczania, także dla dwóch plików o jednakowej nazwie.
- Zapis ścieżek WebDAV zachowuje zgodność z wersją 0.1.3 przy ponownym otwieraniu lokalizacji. Lista nadal pokazuje czytelne nazwy, także gdy zawierają dosłowny `%20`.
- WebDAV pokazuje nazwy z polskimi znakami i spacjami. Kopiowanie z listy oraz zmiana nazwy obsługują również pliki z dosłownym `%20` w nazwie. Zapisane pozycje WebDAV z poprzednich wersji są odczytywane w nowym formacie.
- Wynik kopiowania i przenoszenia zlicza pozycje zapisane w miejscu docelowym. Przy zapisie przez plik roboczy okno postępu pokazuje 100% po potwierdzeniu podmiany. NVDA odczytuje liczbę zapisanych i pominiętych pozycji.
- Przed udostępnieniem pliku wysłanego przez WebDAV Amiga FM porównuje jego rozmiar z rozmiarem źródła. Niepełna kopia lub odpowiedź o trwającym przetwarzaniu wstrzymuje przenoszenie i zachowuje źródło.
- F6 z serwera wskazuje zapisaną kopię, jeśli usunięcie źródła nie zostało potwierdzone. Przy usuwaniu WebDAV rozróżnia pełne zakończenie, oczekiwanie na serwer i częściowy wynik.
- Ctrl+Z przywraca poprzednią nazwę lub lokalizację pliku na tym samym serwerze WebDAV, jeśli serwer potwierdzi wersję, a poprzednia ścieżka jest wolna.
- Przed usunięciem przenoszonego folderu Amiga FM sprawdza jego zawartość pod tymczasową nazwą. Zmiana zawartości zatrzymuje usuwanie, a wynik pomaga odnaleźć zachowane dane.
- F6 między lokalizacjami zatrzymuje się na rozpoznanym dowiązaniu symbolicznym. Usuwanie przez SFTP chroni pliki wskazywane przez dowiązania, a kopiowanie drzewa zgłasza napotkane dowiązanie do folderu.
- F3 otwiera początek dużego pliku tekstowego również w panelu sieciowym i podaje informację o skróceniu podglądu. Escape przerywa oczekiwanie i przywraca fokus na pliku.
- Escape anuluje dodawanie do archiwum przed jego podmianą i zachowuje pliki źródłowe. Zmiana archiwum przez inną operację wstrzymuje podmianę.
- F5 i F6 zapisują w bieżącym folderze otwartego archiwum w drugim panelu. F6 zachowuje zmienione źródła i podaje ich nazwy po zapisaniu archiwum.
- Zapis SHA-256 pyta o istniejący plik sum. Można zachować go przez zapis pod inną nazwą lub świadomie zastąpić, gdy jest poza zaznaczonymi danymi. Wynik pojawia się po zapisaniu całości.
- Łączenie części archiwum wymaga wolnej nazwy i udostępnia wynik po zapisaniu całości. Zajęta nazwa pozostawia istniejące pliki bez zmian i pozwala podać inną. Escape anuluje zapis.
- W oknie tworzenia archiwum pierwsze Escape zwija rozwiniętą listę, a kolejne anuluje formularz. Niezgodny format pozostawia wpisaną nazwę i wraca do listy formatów z komunikatem.
- Foldery w archiwach 7z, także puste, są rozpoznawane na podstawie atrybutów 7-Zip. Enter wchodzi do folderu, a F5 wypakowuje jego zawartość.
- Pojedyncze pliki w strumieniach GZIP, BZIP2 i XZ są widoczne na liście także wtedy, gdy zapis kompresji nie zawiera nazwy. Wypakowywanie używa nazwy podanej przez 7-Zip.
- Nawigacja rozpoznaje także jednakowe inicjały. Powtórzenie `mm` przechodzi między „Mapa miasta” i „Matematyka maturzysty”.
- Po wysłaniu pliku przez FTPS Amiga FM czeka na zakończenie kanału danych przed sprawdzeniem potwierdzenia. Rozwiązuje to zatrzymanie transferu z TLS 1.3 odtworzone w próbie z większym plikiem.
- Przy kopiowaniu przez FTP i FTPS po potwierdzeniu zapisu sprawdzany jest rozmiar kopii na serwerze. Niezgodność wstrzymuje zastąpienie istniejącego pliku. Po zalogowaniu brak odczytu lub zapisu przez 30 sekund kończy oczekiwanie na danym połączeniu.
- Przytrzymany Enter lub Escape działa raz w wyborze aplikacji, ustawieniach i potwierdzeniach. Ponowne zatwierdzenie lub anulowanie wymaga osobnego naciśnięcia.
- Przenoszenie folderów przez SFTP z sudo zachowuje pełne nazwy, także początkowe spacje. Uszkodzone dowiązanie przerywa operację z komunikatem. Jeśli odczyt źródła od początku wymaga sudo, Amiga FM pyta o zastąpienie istniejącego celu tylko raz.
- Przenoszenie przez SFTP z sudo porównuje stan folderu wraz z jego zawartością. Zmiana pliku w podfolderze w trakcie zapisywania celu pozostawia źródło, a wynik informuje o zapisanej kopii.
- Przenoszenie między dyskiem a serwerem porównuje stan źródła przed kopią i przed jego usunięciem, także dla folderów. Jeśli wykryje zmianę lub nie może potwierdzić stanu źródła, zostawia zapisaną kopię i pomija usuwanie.
- Paleta poleceń wyszukuje także fragmenty opisów znanych z pomocy. Wpisywanie bez polskich znaków również znajduje polskie nazwy. Alt+S wraca do pola szukania.
- Po przeniesieniu edytora można wskazać jego nowy plik wykonywalny i zachować nazwę na liście oraz przypisania F4 i Ctrl+Enter.
- Wykrywanie EdSharpNG uwzględnia plik `EdSharpNG.exe` używany przez nowszą instalację oraz wcześniejszy `EdSharp.exe` w folderze programu.
- Karta „Aplikacje według rozszerzenia” pozwala udostępnić listę aplikacji, edytor pod F4 i szybką aplikację pod Ctrl+Enter kilku rozszerzeniom. Po rozłączeniu rozszerzenie wraca do własnych przypisań.
- Przenoszenie między dwoma połączeniami sieciowymi sprawdza metadane źródła przed kopią i przed jego usunięciem, gdy odczyt źródła nie wymaga sudo. Jeśli wykryje zmianę lub utraci możliwość ponownego sprawdzenia, pozostawia źródło i podaje, że kopia jest już w folderze docelowym.
- Kompilacja zachowuje identyczne kopie bibliotek NVDA i BASS w katalogu wynikowym, także gdy używa ich uruchomiony proces.
- „Zmień nazwę” w menu kontekstowym Windows otwiera pole edycji dla pozycji, dla której wywołano menu. Zmiana nazwy lokalnego pliku lub folderu zachowuje istniejącą pozycję o nazwie docelowej.
- Ulubione o tej samej nazwie w jednakowo nazwanych folderach można rozróżnić po ścieżce. Pytanie o zajętą cyfrę podaje oba wpisy i domyślnie anuluje zastąpienie.
- W pustych wynikach filtra pomoc i paleta pomijają zaznaczanie. Gdy wszystkie zaznaczenia są ukryte, skróty operacji na plikach podają, jak przywrócić widoczne zaznaczenie.
- W Ustawieniach Alt+S przechodzi do szukania skrótów, Alt+Z zapisuje, a Alt+A anuluje. Po odrzuceniu zarezerwowanej kombinacji Enter oczekuje na nowy skrót.
- W oknie tworzenia pliku pod Shift+F4 pole „Nazwa pliku” ma własną etykietę. „Utwórz i edytuj” jest dostępne przez Alt+U, a „Anuluj” przez Alt+A.
- W odtwarzaczu pod F3 po przygotowaniu odtwarzania fokus wraca na „Wstrzymaj”, jeśli podczas ładowania program sam przełączył go na „Zatrzymaj”. Kolejny Enter wstrzymuje odtwarzanie.
- Po anulowaniu uruchomienia instalatora w Windows lub po błędzie można ponowić próbę z pobranego pliku. Amiga FM przed każdą próbą sprawdza jego sumę i zamyka się po uruchomieniu instalatora.
- Odczyt przycisków w oknach programu podaje nazwy opcji bez znaków technicznych klawiszy dostępu, np. „2. Anuluj”.
- W panelach i wbudowanych listach wyboru, także w Ulubionych, początek nazwy lub inicjały wskazują pozycję. Kursor przechodzi na końcowe dopasowanie po około 100 ms przerwy. NVDA odczytuje tę pozycję raz. Strzałka, Spacja lub Enter mogą użyć dopasowania od razu.
- Amiga FM odczytuje kolejne komunikaty po uruchomieniu lub ponownym uruchomieniu NVDA także wtedy, gdy program był już otwarty.
- Gdy nie uda się odświeżyć folderu sieciowego, panel zachowuje ostatnią wczytaną listę i nadal umożliwia jej filtrowanie i sortowanie.
- Lista ulubionych pod `Ctrl+D` ma widoki „Wszystkie”, „Foldery” i „Pliki”. Przełączniki działają strzałkami oraz przez Alt+W, Alt+F i Alt+P. Wyszukiwanie zawęża wybrany widok.
- Wybór folderu docelowego przyjmuje cyfry, strzałki i klawisze dostępu. Potwierdzenia podają zarówno folder źródłowy, jak i cel. Pytanie o czyszczenie ostatnich celów domyślnie wybiera „Nie”.
- „Dodaj aplikację…” pokazuje aplikacje zgłaszane przez Windows dla rozszerzenia wskazanego pliku. Wybraną aplikację można zapisać jako edytor pod `F4` lub szybką aplikację pod `Ctrl+Enter`.
- Karta „Ogólne” pozwala wybrać częstotliwość odczytu postępu albo sam wynik. Domyślna zmiana to 10 punktów procentowych, a odczyt na bieżąco odbywa się najwyżej raz na sekundę.
- Wypakowywanie do nowego folderu udostępnia całą zawartość po zakończeniu przygotowania. Po konflikcie lub anulowaniu w istniejącym folderze Amiga FM podaje liczbę zapisanych i pominiętych pozycji oraz odświeża panel, gdy zapisano część plików.
- „Otwórz za pomocą” i udostępnianie Windows sprawdzają dostępność aktywnego pulpitu. Podczas oczekiwania na systemowy wybór aplikacji panele plików pozostają dostępne. Udostępnianie podaje nazwę po przygotowaniu pliku dla panelu Windows.
- Aktualizator pozwala przerwać oczekiwanie na odpowiedź serwera i anulować zatrzymane pobieranie. Okna potwierdzeń i postępu mają tytuły dostępne dla czytnika ekranu. W aktualizacji działają Alt+P, Alt+U i Alt+A.
- Instalator używa stałej nazwy Amiga FM dla skrótów na pulpicie, menu Start i wpisu na liście aplikacji. Datowane oznaczenie kandydata pozostaje w oknie programu i instalatora.
- Strzałka w lewo na pliku odczytuje jego rozmiar, typ i daty. Obsługiwane lokalne pliki audio mogą dodatkowo podać czas odtwarzania, bitrate, częstotliwość próbkowania i kanały. Na folderze lewa strzałka przełącza panel.
- Delete przenosi pliki do Kosza, jeśli wybrana lokalizacja jest obsługiwana przez Windows. Shift+Delete otwiera osobne potwierdzenie trwałego usunięcia z domyślną odpowiedzią „Anuluj”.
- Po częściowym wklejeniu wyciętych w Amiga FM plików schowek Windows zawiera pozostałe pozycje. Po udanym przeniesieniu wszystkich pozycji wycięcie zostaje zużyte. Program zachowuje nowszą zawartość schowka zapisaną w trakcie transferu.
- Własna lista aplikacji pod Shift+Enter oraz okna potwierdzeń pokazują opcje ponumerowane od 1. Cyfra zaznacza opcję, Enter ją zatwierdza, a Escape anuluje. Alt+S przechodzi do pola szukania, Alt+O otwiera wybraną aplikację, Alt+W wykonuje polecenie zarządzania, a Alt+Z zamyka okno wyboru aplikacji.
- Potwierdzenia zastąpienia skrótu i przywrócenia przypisań stosują te same zasady. `Alt+T` potwierdza zmianę, `Alt+N` zamyka pytanie odpowiedzią „Nie”, a początkowy fokus na „Nie” pozwala anulować również klawiszem `Enter`.
- Polskie znaki w nazwach plików z archiwum są odczytywane poprawnie. Gdy brakuje 7-Zip, Enter pozostawia aktualną listę i informuje o brakującym narzędziu. W archiwum tylko do odczytu Delete podaje powód odmowy.
- Przesyłanie przez SFTP z sudo chroni poprzednią pozycję do zakończenia zapisu. F6 pyta o istniejącą nazwę również przy przenoszeniu między folderami na tym samym serwerze. Przy zmianie systemu plików program zapisuje pełną kopię przed usunięciem źródła. F2 zgłasza zajętą nazwę i pozostawia obie pozycje.
- Nowe pliki i foldery na serwerze są zapisywane pod nazwą roboczą i otrzymują nazwę docelową po ukończeniu transferu. WebDAV odmawia nadpisania pliku zajętego w trakcie zapisu, a przy zerwaniu połączenia wynik wskazuje pozycje robocze, których usunięcia nie udało się potwierdzić.
- Przy konflikcie nazw w folderze dostępnym przez Windows kopiowanie, przenoszenie i wypakowywanie mogą zachować obie wersje. Zapisywana pozycja otrzymuje wolną nazwę z numerem, a okno wyniku podaje tę nazwę.
- SFTP zamyka pliki po zapisie i odczycie, dzięki czemu po transferze można nadpisać, przenieść lub usunąć plik na serwerze. Jawny FTPS domyślnie używa portu 21, a wyszukiwanie serwerów rozpoznaje odpowiedź na `AUTH TLS`.
- Ulubione mogą wskazywać foldery i pliki z zapisanych połączeń sieciowych. Zmiana nazwy połączenia zachowuje przypisania, a usunięcie połączenia pozostawia wpis do zarządzania.
- Kopiowanie do Windows przygotowuje dane w katalogu tymczasowym na dysku docelowym. Przerwanie zapisu zachowuje wcześniejszy plik. Wypakowywanie również przygotowuje pliki przed zapisaniem ich w celu i pyta o konflikty. Sumy SHA-256 działają bez 7-Zip.
- `Ctrl+Shift+C` kopiuje wskazane lub oznaczone pozycje do wybranego folderu. `Ctrl+Shift+V` wkleja do niego pliki ze schowka. Menu i paleta udostępniają też przenoszenie zaznaczenia do wybranego folderu. Wybór obejmuje drugi panel, ulubione, ostatnie cele i wpisanie ścieżki.
- Dodano `Ctrl+Shift+F10` do klasycznego menu kontekstowego Windows, `Alt+Shift+C` do kopiowania ścieżek jako tekstu i `Ctrl+S` do panelu udostępniania Windows.
- `F11` i polecenie „Sprawdź aktualizację Amiga FM” w Pomocy wyświetlają wynik z oficjalnego kanału. Aktualizator pozwala przeczytać opis wydania, pobrać i sprawdzić instalator oraz potwierdzić jego uruchomienie. Sprawdzanie przy starcie można włączyć na karcie Ogólne.
- `Ctrl+przecinek` i menu Opcje otwierają Ustawienia. Osobna karta „Skróty klawiszowe” pozwala filtrować polecenia, zmieniać i usuwać kombinacje oraz przywracać przypisania domyślne. Zapis aktualizuje menu, paletę i pomoc.
- Dodano edytor pod `F4`, tworzenie pliku tekstowego pod `Shift+F4`, listę aplikacji pod `Shift+Enter`, szybką aplikację pod `Ctrl+Enter` i systemowe „Otwórz za pomocą” pod `Ctrl+Shift+Enter`. Edytor i szybką aplikację można przypisać niezależnie dla każdego typu pliku.
- `F3` otwiera okno podglądu tekstu lub odtwarzacz. Dotychczasowy podgląd multimediów w tle jest pod `Shift+F3`.
- Dodano menu Nawigacja, bezpośrednie wpisanie ścieżki, wybór dysku osobno dla obu paneli i historię panelu. `Ctrl+N` tworzy folder, a `Alt+Enter` pokazuje właściwości.
- Dodano wspólną listę ulubionych pod `Ctrl+D`, dodawanie wskazanej pozycji i przypisania do cyfr. Ustawienie ulubionych może otwierać plik po skrócie cyfrowym. Wcześniejsze ulubione pliki i foldery pozostają wczytywane ze starych ustawień.
- Dodano `Ctrl+K` do filtrowania wczytanej listy aktywnego panelu. Filtr zachowuje oznaczenia, a operacje zbiorcze ogranicza do oznaczeń widocznych w wynikach.
- Dodano tryb pomocy klawiaturowej pod `Ctrl+F1`, filtrowaną listę skrótów pod `F1` i paletę poleceń pod `Ctrl+Shift+K`. Menu Pomoc udostępnia te same polecenia. `Ctrl+R` odświeża aktywny panel tak jak `F12`.
- W panelu można przechodzić do pozycji, wpisując kilka pierwszych liter nazwy lub inicjały jej wyrazów. Ponowne wpisanie tej samej sekwencji wybiera następne dopasowanie.
- Amiga FM rozróżnia skróty z samym `Ctrl` i kombinacje z dodatkowymi modyfikatorami. Na przykład `Ctrl+Shift+F` nie wywołuje wyszukiwania przypisanego do `Ctrl+F`, a `Ctrl+Enter` nie otwiera pliku tak jak sam Enter.

## 0.1.3 - 2026-12-03

- Menu Widok pozwala sortować według nazwy, daty utworzenia lub modyfikacji, typu i rozmiaru. Dla każdego kryterium można wybrać kierunek oraz niezależnie włączyć katalogi na początku. Ustawienia są zapamiętywane.
- Przy zmianie sortowania program korzysta z wczytanej listy. Wyszukiwanie rekurencyjne można przerwać, a nazwy są filtrowane przed pobraniem szczegółów plików.
- Lewy `Alt` i `F10` otwierają menu główne, a `Shift+F10` i `Ctrl+M` tylko menu kontekstowe. Polecenie „Otwórz w terminalu” działa dla katalogów lokalnych, udziałów Windows i zasobów SFTP z powłoką SSH.
- Podgląd `F3` zatrzymuje poprzednie nagranie przy zmianie fokusu, również gdy zewnętrzny odtwarzacz został uruchomiony przez proces pośredniczący.
- Okno transferu aktualizuje liczbę bajtów w trakcie przesyłania. Przy kopiowaniu między serwerami oddzielnie uwzględnia pobieranie i wysyłanie, nie licząc pliku podwójnie. Wysyłanie przez WebDAV nie wymaga już wczytania całego pliku do pamięci.
- NVDA ogłasza kolejne pełne procenty operacji. Po zakończeniu komunikat o wyniku lub błędzie ma pierwszeństwo przed zaległymi procentami.

## 0.1.2 - 2026-04-30

### Dodano

- Niewidoczny podgląd multimediów pod `F3`, uruchamiany i zatrzymywany bez otwierania zewnętrznego okna.
- Dynamiczne ładowanie `bass.dll` i pluginów `bass*.dll` dla podglądu audio z plików lokalnych oraz z zasobów sieciowych.
- Strumieniowanie podglądu multimediów z zasobów HTTP, HTTPS, FTP, FTPS i WebDAV, gdy zasób nie wymaga hasła.
- Bezokienny fallback przez `ffplay` lub `mpv` dla plików video, których BASS nie potrafi otworzyć.
- Zasoby sieciowe HTTP i HTTPS tylko do odczytu z parsowaniem typowych listingów katalogów.
- Edycję uprawnień SFTP przez `chmod` i `chown`, także rekurencyjnie oraz z ponowieniem przez sudo/root przy odmowie dostępu.

### Zmieniono

- Dialog uprawnień SFTP ma pola wyboru odczyt, zapis i wykonanie dla właściciela, grupy oraz innych.
- Dialog dodawania i edycji połączenia pokazuje pole klucza SSH tylko dla SFTP.
- Parser listingów HTTP/HTTPS odczytuje rozmiary także z tabel HTML, w tym wartości z przecinkiem dziesiętnym.
- Komunikaty błędów HTTP 403 są bardziej jednoznaczne, gdy serwer pokazuje plik w listingu, ale odmawia pobrania.

## 0.1.1 - 2026-04-24

### Zmieniono

- Panele przy pierwszym uruchomieniu pokazują listę dysków zamiast katalogu roboczego programu.
- Program zapisuje ostatnią lokalizację lewego i prawego panelu.
- Jeśli zapisana lokalizacja panelu jest niedostępna przy następnym uruchomieniu, panel wraca do listy dysków.
- Instalator Inno Setup instaluje program w `Program Files` i wymaga uprawnień administratora.

## 0.1.0 - 2026-04-24

Pierwsze wydanie prototypowe Amiga FM.

### Dodano

- Natywny interfejs Win32 inspirowany Amiga Workbench.
- Dwupanelowy menedżer plików z obsługą klawiatury.
- Komunikaty dla NVDA przez NVDA Controller Client.
- Operacje kopiowania, przenoszenia, usuwania, zmiany nazwy i tworzenia katalogów.
- Obsługę schowka Windows dla plików i katalogów.
- Zasoby sieciowe SFTP, SMB, FTP, FTPS, WebDAV i NFS.
- Skanowanie usług w sieci lokalnej i cache wyników.
- Obsługę chronionych lokalizacji SFTP przez sudo/su.
- Wyszukiwanie z wyrażeniami regularnymi.
- Ulubione katalogi i ulubione pliki.
- Obsługę archiwów i obrazów przez 7-Zip.
- Tworzenie archiwów `7z`, `zip`, `tar`, `tar.gz`, `tar.bz2`, `tar.xz`, `gzip`, `bzip2`, `xz`, `wim`.
- Tworzenie i sprawdzanie sum kontrolnych SHA-256.
- Instalator Inno Setup ze skrótem na pulpicie.

### Znane ograniczenia

- Tworzenie RAR nie jest dostępne, ponieważ 7-Zip obsługuje RAR tylko do odczytu.
- Zaawansowane operacje wewnątrz niektórych obrazów dysków zależą od możliwości zainstalowanego 7-Zip.
- 7-Zip musi być zainstalowany osobno, jeśli użytkownik chce korzystać z archiwów.
