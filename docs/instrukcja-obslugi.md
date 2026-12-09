# Instrukcja obsługi TropWord

Przewodnik po programie dla prawnika: jak uruchomić **TropWord** (dawna nazwa robocza: *LexDocx*), co widać na ekranie, do czego służą poszczególne przyciski, filtry i skróty klawiaturowe oraz jakie pliki powstają w katalogu sprawy.

> **Dokument żywy.** Opisuje funkcje programu w obecnym stanie. Każda zmiana w kodzie wpływająca na sposób obsługi (przycisk, zakładka, skrót, eksport, komunikat) wymaga aktualizacji tej instrukcji w tej samej gałęzi (zasada zapisana w `AGENTS.md`).
>
> Ostatnia aktualizacja: 2026-12-09 (publikacja open-source jako **TropWord** na licencji Apache-2.0 — spójna nazwa **TropWord** w górnym pasku, karcie przeglądarki, komunikatach, logach Huba i zrzutach ekranu instrukcji oraz alias polecenia `tropword` obok zachowanego `lex-docx-mcp`; stan po rundach R-UX2, R-WC2, R-WC3, R-WC5, R-PDF-F, R-AUD-PL, R6 B3, R-WC6 oraz R6 podgląd `.redline.docx`: pasywne wykrywanie zewnętrznych zmian pliku na dysku i trzy akcje odzyskiwania w banerze, pieczęć `workingSha256`, wykrywanie i potwierdzanie aliasów własnego autora, ostrzeżenie o czcionkach spoza zestawu PDF, polskie kontrole przed wysłaniem w zakładce „Audyt prawniczy”, automatyczne udostępnianie brakujących stylów nagłówków `Heading 1`/`2`/`3`, zbiorcze przyjmowanie zmian podzielonych komentarzem oraz podgląd plików `.redline.docx` tylko do odczytu w oknie).

Jeśli szukasz procedury krok po kroku („co zrobić, gdy klient przyśle dokument czysty, z poprawkami albo zmieniony po cichu”), zobacz osobną ściągę: **[Procedura pracy z dokumentem od klienta](procedura-pracy.md)**. Ta instrukcja służy jako przewodnik „co gdzie jest i jak działa”.

---

## 1. Uruchamianie programu

TropWord działa wyłącznie lokalnie na Twoim komputerze (bez internetu, bez wysyłania umów na zewnątrz). Uruchamia lokalny **Hub**, który jednocześnie obsługuje okno w przeglądarce oraz połączenie z asystentem AI (MCP).

### Pierwsze uruchomienie i jednorazowy adres

W terminalu w katalogu programu wpisz (podstawiając ścieżkę do folderu spraw zamiast `<katalog-spraw>`):

```bash
npm start -- --workspace "<katalog-spraw>" --author "r.pr. Jan Kowalski"
```

Po uruchomieniu Hub wypisze jednorazowy adres startowy:

```text
[TropWord Hub] Otwórz w przeglądarce (adres jednorazowy, ważny 10 min): http://127.0.0.1:3000/#token=…
```

Domyślnie program sam otworzy ten adres w domyślnej przeglądarce. Jeśli chcesz otworzyć go ręcznie w innym oknie (np. w panelu T3 Code), dodaj przełącznik `--no-open`:

```bash
npm start -- --workspace "<katalog-spraw>" --author "r.pr. Jan Kowalski" --no-open
```

Jak działa jednorazowy adres `#token=…`:
- **Działa tylko raz i wygasa po 10 minutach.**
- Zaraz po otwarciu strona wymienia token na lokalne **ciasteczko sesji** (ważne przez 12 godzin, czyli cały dzień roboczy) i usuwa `#token=…` z paska adresu.
- Po wymianie możesz normalnie odświeżać kartę (`F5` / `Cmd+R`) — nowy token nie jest potrzebny.

### Otwieranie kolejnego okna (`--print-url --no-open`)

Gdy Hub już działa i chcesz uzyskać świeży jednorazowy adres dla nowej przeglądarki lub panelu, użyj polecenia:

```bash
lex-docx-mcp --print-url --no-open
```

(Jeżeli nie uruchamiano `npm link`, wywołaj pełną ścieżką: `node <katalog-lexdocx>/bin/lex-docx-mcp.mjs --print-url --no-open`.)

> **Uwaga na `--no-open`:** jeśli pominiesz przełącznik `--no-open`, polecenie `lex-docx-mcp --print-url` samo otworzy wygenerowany adres w domyślnej przeglądarce. To natychmiast zużyje jednorazowy token — zanim zdążysz wkleić adres w inne miejsce. Gdy chcesz adres skopiować i wkleić ręcznie, **zawsze** dodawaj `--no-open`.

### Praca w panelu T3 Code, w Chrome i na dwóch monitorach

Wszystkie otwarte okna łączą się z **tym samym lokalnym Hubem** i synchronizują zmiany na żywo. Różnica dotyczy wyłącznie ciasteczek sesji:

| Scenariusz | Jak otworzyć |
|---|---|
| **Panel boczny w T3 Code** | Uruchom Hub z `--no-open` (lub wywołaj `lex-docx-mcp --print-url --no-open`) i wklej wypisany adres `#token=…` w panelu podglądu T3 Code. |
| **Przeglądarka Chrome obok T3 Code** | Każda osobna przeglądarka ma własne ciasteczka, więc potrzebuje **własnego** jednorazowego adresu z `lex-docx-mcp --print-url --no-open`. |
| **Dwa monitory w tej samej przeglądarce** | Jeśli jedno okno Chrome ma już aktywną sesję, drugie okno lub karta w tym samym Chrome korzysta z tego samego ciasteczka — wystarczy otworzyć `http://127.0.0.1:<port>/` (albo przeciągnąć kartę na drugi monitor). |
| **Okno prywatne / inny profil przeglądarki** | Traktowane jak osobna przeglądarka — wymaga osobnego adresu z `lex-docx-mcp --print-url --no-open`. |

### Tryb próbny (`--demo`)

Aby poćwiczyć obsługę programu na trzech przykładowych, syntetycznych umowach (bez ryzyka dla prawdziwych akt), uruchom Hub na **pustym** katalogu z przełącznikiem `--demo`:

```bash
npm start -- --workspace "<pusty-katalog-demo>" --author "r.pr. Jan Kowalski" --demo
```

Program utworzy w pustym folderze trzy pliki testowe:
- `Umowa_wspolpracy_IT_2026.docx`,
- `Umowa_NDA_Kancelaria.docx`,
- `Wzor_BIP_Zamowienie_Publiczne_2026.docx`.

Bez przełącznika `--demo` program nigdy nie dopisuje żadnych plików przykładowych do katalogu spraw.

---

## 2. Mapa ekranu

Okno TropWord dzieli się na cztery stałe obszary: górny pasek narzędzi, obszar dokumentu (z paskiem statusu, paskiem formatowania i konspektem) oraz zwijany prawy panel recenzji i audytu.

![Ekran główny TropWord z otwartą umową, konspektem i panelem zmian](instrukcja/01-ekran-glowny.png)

### Górny pasek

| Element | Do czego służy |
|---|---|
| **Nazwa pliku** (np. `Umowa_wspolpracy_IT_2026.docx`) | Otwiera okno **„Dokumenty w katalogu roboczym”**: pozwala przełączyć oryginalny dokument `.docx` z katalogu spraw, otworzyć w podglądzie tylko do odczytu zapisane porównania (sekcja **„Porównania (.redline.docx) — podgląd tylko do odczytu”**), wgrać nowy plik (**„Wgraj własny plik .docx”**) albo przywrócić oryginał (**„Przywróć oryginał”**, co od razu odświeża widok dokumentu do stanu wyjściowego). |
| **Połączenie lokalne · aktywne / łączenie…** | Pokazuje stan połączenia na żywo z lokalnym Hubem (zielona kropka oznacza aktywną synchronizację). |
| **Recenzja umowy / Własny projekt** | Przełącznik trybu pracy dokumentu (zarówno dla pisania w oknie, jak i operacji Hub/MCP): w trybie **Recenzja umowy** Twoje pisanie w oknie oraz propozycje Asystenta zapisują się jako zmiany śledzone (Track Changes), a typografia całego dokumentu bez śledzenia zmian jest zablokowana; w trybie **Własny projekt** pisanie w oknie oraz poprawki i typografia Asystenta wprowadzają tekst bezpośrednio, bez śledzenia zmian. Tryb może zmienić wyłącznie prawnik w oknie. |
| **Połączenie z asystentem** | Otwiera okno diagnostyki MCP: podgląd ostatnich zdarzeń z historii dokumentu, testowe wywołania narzędzi oraz zakładkę z przykładami konfiguracji (`node <ścieżka-do-TropWord>/bin/lex-docx-mcp.mjs`) dla Claude Desktop, Codex i T3 Code. |
| **Porównaj wersje** | Otwiera narzędzie porównywania dwóch plików `.docx` z katalogu sprawy (tworzy plik `.redline.docx`). |
| **Zapisz kopię** | Natychmiast zapisuje bieżący stan do kopii roboczej `X.asystent.docx` oraz metadanych sesji `X.asystent.session.json`. |
| **Eksportuj dla klienta** | Otwiera okno generowania pliku dla drugiej strony (`.klient.docx`), wersji czystej (`.final.docx`) oraz pliku PDF (`.final.pdf`). |
| **Ikona zwijania panelu** (prawy górny róg) | Zwija lub rozwija prawy panel boczny („Zwiń panel boczny” / „Rozwiń panel boczny”). |

### Pasek statusu i pasek formatowania

Bezpośrednio nad dokumentem znajdują się dwa cienkie paski:

1. **Pasek statusu zapisu i wskazówki edycji:**
   - Po lewej pokazuje bieżący stan synchronizacji z Hubem: **„Poprawki zapisane w Hubie”** (zielona kropka), **„Niezapisane poprawki”**, **„Zapisywanie poprawek w Hubie…”** lub **„Wczytywanie zmian Asystenta…”** (żółta kropka).
   - Obok wyświetla wskazówkę: *„Edycja: treść główna i tabele; nagłówki, stopki i przypisy tylko do odczytu. Zamiast punktorów użyj listy numerowanej.”* Można ją zamknąć przyciskiem `×` po prawej; pojawi się ponownie na czerwono, jeśli spróbujesz edytować obszar tylko do odczytu.
2. **Pasek formatowania dokumentu:**
   - **Historia:** Cofnij (`Ctrl+Z`), Wykonaj ponownie (`Ctrl+Y`).
   - **Styl i formatowanie tekstu:** wybór stylu akapitu (np. `Normal`, `heading 1`, `heading 2`, `heading 3` — jeśli plik od klienta nie ma zdefiniowanych stylów nagłówków, TropWord automatycznie udostępnia w oknie brakujące poziomy 1–3, a po zapisaniu edycji z okna te definicje zostają w `X.asystent.docx` i wyeksportowanych plikach; gdy szablon ma już własne polskie lub zlokalizowane style nagłówków, np. `Nagwek1`, program używa ich bez duplikowania), Pogrubienie (`Ctrl+B`), Kursywa (`Ctrl+I`), Podkreślenie (`Ctrl+U`), Malarz formatów (`Ctrl+Shift+C`), Wstaw symbol (`Ω`).
   - **Czcionka i akapit:** krój, rozmiar i kolor czcionki, wyrównanie, kierunek tekstu, **Lista numerowana**, Zmniejsz / Zwiększ wcięcie. *(Przycisk listy punktowanej jest celowo ukryty — zamiast punktorów używaj listy numerowanej.)*
   - **Podgląd zmian i nawigacja na stronie:** rozwijana lista **„Wszystkie komentarze”** (pozwala przełączać widoczność znaczników na kartce: *Wszystkie komentarze*, *Ukryj komentarze* lub filtrować według autora; nie usuwa zmian z pliku) oraz strzałki **Poprzednia zmiana** (`<`) i **Następna zmiana** (`>`).
   - **Po prawej:** przycisk **Komentarze** z liczbą komentarzy (wysuwa kolumnę komentarzy przy tekście), **Linijka** oraz **Powiększenie** (domyślnie `100%`).

### Konspekt i komentarze przy dokumencie

- **Konspekt** (lewa kolumna widoku dokumentu) wypisuje nagłówki i paragrafy umowy. Kliknięcie pozycji przewija dokument w odpowiednie miejsce. Lista **„Pokaż nagłówki”** pozwala zawęzić widok do *Poziomy 1–2*, *Poziomy 1–3* lub *Wszystkie poziomy*.
- Po kliknięciu przycisku **Komentarze** na pasku formatowania konspekt zwija się do wąskiego paska z ikoną po lewej stronie, a przy prawej krawędzi kartki otwiera się kolumna komentarzy z autorami i treścią uwag.

![Kolumna komentarzy przy dokumencie oraz zwinięty pasek konspektu po lewej](instrukcja/02-komentarze.png)

Komentarze są widoczne także na dole zakładki **Zmiany** w prawym panelu (sekcja **Komentarze**). Tam możesz:
- kliknąć autora, aby przewinąć dokument do miejsca komentarza,
- kliknąć **Rozwiąż** / **Wznów**,
- oznaczyć własny komentarz jako **„Oznacz jako wewnętrzny”** (albo zdjąć to oznaczenie) — komentarz wewnętrzny nie trafi do pliku dla drugiej strony,
- usunąć cały wątek Asystenta przyciskiem **Usuń wątek** (program najpierw podaje liczbę usuwanych komentarzy i prosi o potwierdzenie).

### Prawy panel boczny: Zmiany i Audyt prawniczy

W nagłówku prawego panelu znajdują się dwie zakładki — **Zmiany** oraz **Audyt prawniczy** — a obok nich ikona klawiatury **`?`** otwierająca ściągę skrótów.

W zakładce **Zmiany** masz do dyspozycji zestaw filtrów i narzędzi szybkiej recenzji:

| Element | Działanie |
|---|---|
| **Zakres: Asystent** | Pokazuje wyłącznie otwarte propozycje zmian wprowadzone przez Asystenta. |
| **Zakres: Do sprawdzenia** | Zbiera w jednym miejscu wszystkie pozycje wymagające uwagi prawnika: otwarte zmiany Asystenta, zmiany z otwartą flagą weryfikacji cytowań, otwarte komentarze Asystenta / do sprawdzenia oraz nierozstrzygnięte uwagi audytu prawniczego (poniżej listy zmian). |
| **Zakres: Wszystkie** | Pokazuje wszystkie otwarte zmiany śledzone wszystkich autorów (w tym drugiej strony i własne). |
| **Szukaj w zmianach i komentarzach…** | Filtruje karty zmian i komentarzy po fragmencie tekstu, uzasadnieniu, podstawie prawnej, lokalizacji lub autorze. Ikona `×` czyści frazę. |
| **Wszyscy autorzy** | Filtruje zmiany i komentarze do wybranego autora. Jeśli jesteś w zakresie *Asystent* i wybierzesz innego autora, zakres automatycznie przełączy się na *Wszystkie*. |
| **Przyjmij zmiany Asystenta (N)** | Hurtowo przyjmuje zmiany Asystenta bez otwartej flagi „do sprawdzenia”. |
| **Po decyzji przejdź do następnej** | Auto-przeskok (domyślnie włączony, zapamiętywany w przeglądarce): po przyjęciu lub odrzuceniu zmiany od razu zaznacza i przewija widok do kolejnej otwartej zmiany w kolejności dokumentu. |
| **Nawigator `< X / N >`** | Pokazuje numer aktywnej zmiany na przefiltrowanej liście i pozwala przejść do poprzedniej lub następnej. |

### Skróty klawiaturowe recenzji

Skróty działają, gdy prawy panel jest otwarty na zakładce **Zmiany**, a kursor znajduje się **poza** treścią dokumentu i polami tekstowymi (nie przeszkadzają w pisaniu ani w polskich znakach z `Alt`). Przewijanie dokumentu klawiszami `J`/`K` nie przenosi fokusu do treści dokumentu (również zaraz po otwarciu strony), więc kolejne skróty recenzji nigdy nie wpisują znaków w umowę. Aby uruchomić skróty po pisaniu w dokumencie, kliknij element w prawym panelu (np. nagłówek zakładki **Zmiany** lub kartę zmiany).

| Klawisz | Działanie |
|---|---|
| `J` | Przejdź do następnej zmiany |
| `K` | Przejdź do poprzedniej zmiany |
| `A` | Przyjmij zaznaczoną zmianę |
| `R` | Odrzuć zaznaczoną zmianę |
| `?` | Pokaż lub zamknij okno ze ściągą skrótów |
| `Esc` | Zamknij otwarte okno dialogowe |

![Okno „Skróty klawiaturowe recenzji” otwierane klawiszem ? lub ikoną w nagłówku panelu](instrukcja/03-skroty-klawiaturowe.png)

---

## 3. Funkcje programu

### Przyjmowanie i odrzucanie zmian

Każda otwarta zmiana w prawym panelu ma własną kartę zawierającą:
- **Gdzie i kto:** lokalizację (np. `Tabela 0, w.3 kol.3`, `ust. 1. (p_009)`), autora oraz ewentualną etykietę **„do sprawdzenia”**. Ikona strzałki `↗` przewija dokument do tego miejsca.
- **Co:** usunięty tekst (przekreślony na czerwono) i dodany tekst (na zielono; dla nowych akapitów z dopiskiem *Nowy akapit:*).
- **Dlaczego i Podstawa:** uzasadnienie proponowanej zmiany, wykryte cytowania prawne i ich stan sprawdzenia.
- **Przyciski decyzji:** **Przyjmij** oraz **Odrzuć**. Decyzje podejmuje się wyłącznie w prawym panelu TropWord (przyciski akceptacji wewnątrz samego edytora są celowo ukryte, aby każda decyzja przechodziła przez kontrole i zapis historii w Hubie).

### Przyjmowanie wszystkich zmian Asystenta

Przycisk **„Przyjmij zmiany Asystenta (N)”** w prawym panelu akceptuje kolejno propozycje Asystenta w treści głównej i tabelach.
- Zmiany oznaczone jako **„do sprawdzenia”** (np. z niezweryfikowanym przepisem lub orzeczeniem) są **celowo pomijane** — musisz je rozstrzygnąć pojedynczo po sprawdzeniu podstawy prawnej.
- Zmiany znajdujące się w nagłówku, stopce albo przypisie są w trybie folio oznaczone na karcie wyraźną informacją, że można je rozstrzygnąć wyłącznie w Wordzie (bez aktywnych przycisków **Przyjmij** / **Odrzuć**), i nie są wliczane do licznika przycisku **„Przyjmij zmiany Asystenta (N)”**. Każda odmowa rozstrzygnięcia zmiany wyświetla się jako czerwony komunikat błędu.

### Porównaj wersje (redline)

Przycisk **„Porównaj wersje”** na górnym pasku służy do wykrycia wszystkich różnic między dwoma oryginalnymi plikami `.docx` z katalogu sprawy (szczególnie gdy druga strona przysłała „czystą” wersję bez włączonego śledzenia zmian).

1. Wybierz **Wersja A (starsza)** oraz **Wersja B (nowsza)**.
2. Okno podaje nazwę pliku wynikowego: `<nazwa-wersji-B>.redline.docx`.
3. Kliknij **Porównaj wersje**. Porównanie działa w tle — możesz zamknąć okno i dalej pracować z dokumentem.
4. Jeśli którykolwiek z wybranych plików ma już nierozstrzygnięte zmiany śledzone, program wstrzymuje operację, podaje ich liczbę i autorów oraz prosi o wybór sposobu postępowania osobno dla Wersji A i Wersji B: **przyjmij je**, **odrzuć je** albo **zachowaj je jako zmiany**.
5. Jeśli plik `.redline.docx` już istnieje w katalogu, program nie nadpisuje go automatycznie — zaznacz pole **„Nadpisz istniejący plik …”** i kliknij **Porównaj ponownie**.
6. Po zakończeniu zobaczysz podsumowanie różnic oraz dwa przyciski: **„Otwórz podgląd w oknie”** i **„Pobierz …”** (plik zostaje także zapisany w katalogu sprawy).
7. **Podgląd `.redline.docx` tylko do odczytu:** kliknięcie **„Otwórz podgląd w oknie”** (albo wybranie pliku z sekcji **„Porównania (.redline.docx) — podgląd tylko do odczytu”** w oknie wyboru dokumentów) otwiera porównanie bezpośrednio w oknie TropWord w trybie przeglądania (`tylko do odczytu`). Przed przejściem z otwartej umowy program zapisuje bieżące poprawki z okna w Hubie (jeśli zapis nie powiedzie się, nie opuszcza dokumentu). Nad dokumentem pojawia się baner z przyciskami **„Pobierz”** oraz **„Wróć do dokumentu roboczego”**, przyciski trybu pracy, zapisu kopii i eksportu są zablokowane, a w prawym panelu **„Różnice w porównaniu”** można przeglądać, filtrować i przeskakiwać między różnicami kliknięciem lub skrótami `J` / `K` (bez przycisków ani skrótów akceptacji/odrzucania). Podgląd nigdy nie modyfikuje pliku `.redline.docx` ani nie tworzy `.asystent.docx` / `.asystent.session.json`.

![Okno „Porównaj wersje” z wyborem sposobu obsługi otwartych zmian](instrukcja/05-porownaj-wersje.png)

### Zapisz kopię

Edycje wprowadzane w oknie dokumentu są na bieżąco synchronizowane z Hubem (po krótkiej przerwie w pisaniu pasek statusu wraca na **„Poprawki zapisane w Hubie”**). Przycisk **„Zapisz kopię”** na górnym pasku wymusza natychmiastowy zapis na dysk plików `X.asystent.docx` oraz `X.asystent.session.json` (z potwierdzeniem `Zapisano kopię roboczą: …`). Plik oryginalny `X.docx` nigdy nie jest nadpisywany.

### Eksportuj dla klienta (`.klient.docx`, `.final.docx` i PDF)

Kliknięcie **„Eksportuj dla klienta”** otwiera okno generowania plików wyjściowych z kontrolami bezpieczeństwa:

![Okno „Eksportuj dla klienta” z bramką weryfikacji cytowań i wyborem trybu pliku wyjściowego](instrukcja/06-eksport-dla-klienta.png)

1. **Bramka „do sprawdzenia”:** jeśli w dokumencie pozostały niezweryfikowane cytowania, na górze okna pojawia się ostrzeżenie z ich liczbą i rodzajami (*przepisy prawa*, *orzeczenia*, *prawo UE*, *interpretacje*). Przyciski eksportu odblokują się dopiero po zaznaczeniu pola **„Potwierdzam sprawdzenie oznaczonych miejsc.”** (jeśli po zaznaczeniu coś zmienisz w dokumencie, potwierdzenie wygasa i trzeba zaznaczyć je ponownie).
2. **Imię i nazwisko prawnika:** nazwa, która zastąpi autora „Asystent” w pliku wynikowym. Program blokuje wpisanie nazwy Asystenta w tym polu.
3. **Tekst ukryty:** jeśli plik zawiera tekst sformatowany jako ukryty, okno wypisze te miejsca i poprosi o wybór: **„Usuń ukryty tekst z pliku dla drugiej strony”** albo **„Zachowaj ukryty tekst w pliku”**.
4. **Dwa tryby pliku `.docx`:**
   - **Wersja ze śledzonymi zmianami (`X.klient.docx`):** zachowuje otwarte zmiany, zamienia autora *Asystent* (oraz aliasy własnego autora, które jawnie potwierdzisz dla tego dokumentu) na Twoje nazwisko w całym pliku (w treści, komentarzach, wykazie osób i właściwościach pliku), ustawia czas zmian Asystenta na czas eksportu z dokładnością do pełnej minuty, usuwa techniczne znaczniki edycji Worda (`rsid`) oraz czyści z właściwości dokumentu nazwę aplikacji `WordCraft` i domyślne `WordCraft User`. Zmiany drugiej strony zostają pod jej nazwiskiem. Komentarze Asystenta są domyślnie **pomijane** — możesz jednak zaznaczyć opcję dołączenia wszystkich komentarzy Asystenta albo wybrać konkretne wątki (wątek idzie w całości, razem z odpowiedziami). Własne komentarze prawnika oznaczone jako *wewnętrzny* nigdy nie trafiają do tego pliku.
   - **Wersja czysta (`X.final.docx`):** przyjmuje zmiany własne (w tym potwierdzonych aliasów) i Asystenta, usuwa wszystkie komentarze robocze oraz czyści z właściwości dokumentu nazwę `WordCraft` i `WordCraft User`. **Twarda blokada:** dopóki w dokumencie jest choć jedna otwarta zmiana innego autora (np. strony przeciwnej lub niepotwierdzonego aliasu z innego edytora), eksport czysty i PDF są zablokowane — nie da się tej blokady ominąć zaznaczeniem zgody. Bezpośrednio w tym oknie możesz przejrzeć każdą taką zmianę i kliknąć **Przyjmij** / **Odrzuć** pojedynczo albo hurtem (**„Przyjmij zmiany autora …”** / **„Odrzuć zmiany autora …”**), a dla wykrytego aliasu własnego autora — kliknąć **„Traktuj „…” jako własnego autora”**.
5. **Zapis do PDF (`Zapisz PDF` → `X.final.pdf`):** przycisk pojawia się po wybraniu trybu **Wersja czysta**. Przed zapisem program sprawdza wygenerowany PDF pod kątem kompletności tekstu (akapity, nagłówki, stopki, przypisy), czcionek (w tym `w:altName` z `word/fontTable.xml`, stylów i motywu dokumentu) oraz układu strony:
   - **Wstępna uwaga o czcionkach PDF:** jeśli dokument używa czcionek spoza 8 wbudowanych rodzin PDF (`Arimo`, `Caladea`, `Carlito`, `Cousine`, `Lato`, `Noto Sans Arabic`, `Source Sans 3`, `Tinos` i ich metrycznych odpowiedników), już w trybie **Wersja czysta** pojawia się żółta uwaga z listą tych czcionek, informacją o rodzinie zastępczej (z uwzględnieniem `w:altName`) oraz o ryzyku przesunięcia podziału stron i układu podpisów. Zapis PDF nadal jest możliwy po potwierdzeniu.
   - **Odmowa (bez możliwości obejścia):** jeśli w wygenerowanym PDF brakuje choćby jednego akapitu z dokumentu albo nie da się odczytać tekstu PDF, plik **nie powstaje** i program wyświetla dokładny cytat brakującego fragmentu (*„Odmowa zapisu PDF: w wygenerowanym pliku brakuje …”*).
   - **Ostrzeżenie (z przyciskiem „Zapisz mimo to”):** pojawia się, gdy dokument używa czcionek spoza zestawu PDF (podmiana czcionki może zmienić łamanie stron i układ podpisów), gdy czcionki PDF nie obsługują części znaków (zostaną zastąpione symbolem zastępczym), gdy pominięto nieobsługiwane elementy (np. wzory matematyczne lub efekty cienia tekstu) albo gdy nagłówek lub stopka nachodzą na treść dokumentu. Po zapoznaniu się z treścią ostrzeżenia możesz kliknąć **„Zapisz mimo to”**.
   - **Istniejący plik PDF:** jeśli `X.final.pdf` już istnieje, okno prosi o zaznaczenie pola **„Nadpisz istniejący plik …”**.

Po udanym eksporcie okno wyświetla raport weryfikacji (m.in. liczbę skanowanych części pakietu, potwierdzenie, że oryginał `X.docx` pozostał `1:1 nietknięty` według sumy SHA-256) oraz link **Pobierz**.

### Zmiany zewnętrzne na dysku (pasywne wykrywanie, „Przeładuj / Porównaj / Zapisz jako kopię”) i ochrona przed nadpisaniem

Jeśli w trakcie pracy plik `X.docx` albo `X.asystent.docx` zostanie zmieniony na dysku w innym programie (np. w Wordzie lub WordCraft), TropWord wykrywa to na dwa sposoby:
- **Pasywnie w tle (`fs.watch` z opóźnieniem zbiorczym i kontrolą `sha256`):** zaraz po zapisie pliku w innym edytorze w oknie TropWord sam pojawia się czerwony baner ostrzegawczy (bez czekania na zapis, eksport ani ponowne otwarcie; własne zapisy TropWord ani sama zmiana daty pliku bez zmiany bajtów nie wywołują fałszywego alarmu).
- **Aktywnie przy operacjach:** przy próbie zapisu kopii, eksportu, przywrócenia oryginału, ponownego otwarcia lub odświeżenia karty program ponownie weryfikuje rozmiar, czas modyfikacji i sumę `sha256` i **odmawia nadpisania** zmienionego pliku.

Na czerwonym banerze masz trzy akcje odzyskiwania:
- **„Przeładuj z dysku”** — wczytuje aktualną wersję pliku z dysku bez restartowania Huba. Jeśli w pamięci programu są niezapisane lub rozbieżne zmiany Asystenta, najpierw wyświetli się okno potwierdzenia z pytaniem, czy je odrzucić.
- **„Porównaj z wersją na dysku (redline)”** — otwiera okno porównania dla bieżącej sesji w TropWord wraz z niezapisaną treścią okna edytora (Wersja A) oraz zmienionego pliku na dysku (Wersja B) i zapisuje `X.redline.docx` do pobrania, zachowując wszystkie blokady otwartych zmian i nadpisywania (przycisk nie pojawia się, jeśli plik został usunięty z dysku).
- **„Zignoruj i zapisz jako kopię”** — zapisuje bieżący stan sesji wraz z niezapisaną treścią z okna edytora jako nowy, osobny plik `X.kopia-RRRRMMDD-GGMMSS.docx` (czas lokalny; przy kolizji w tej samej sekundzie z dopiskiem `-2`, `-3`, …) w katalogu sprawy, pozostawiając zmieniony plik na dysku nietknięty. Baner znika, ale dopóki plik na dysku różni się od sesji, dalsze zapisy i eksporty tego dokumentu pozostają zablokowane — żeby pracować dalej, przeładuj plik z dysku albo otwórz zapisaną kopię przez „Zmień dokument”.

**Zewnętrzna edycja `X.asystent.docx` między sesjami programu (pieczęć `workingSha256`):**
- Przy każdym zapisie kopii roboczej TropWord zapisuje w pliku `X.asystent.session.json` sumę kontrolną `workingSha256` oraz odciski treści zmian.
- Jeśli między sesjami (lub przed przeładowaniem z dysku) inny program — np. WordCraft — zapisał `X.asystent.docx` i przenumerował identyfikatory `w:id`, przy otwarciu dokumentu u góry okna pojawia się baner ostrzegawczy (bursztynowy, gdy wszystkie zmiany dopasowano jednoznacznie, lub czerwony, gdy pozostały zmiany niejednoznaczne bądź niedopasowane).
- TropWord **nie przypisuje** wtedy uzasadnień ani flag `verifications` po samym numerze `w:id`, lecz dopasowuje je po treści zmiany (autor, rodzaj, tekst i kontekst akapitu). W razie niejednoznaczności lub braku dopasowania nie przykleja starych metadanych do innej zmiany i oznacza zmianę jako **„do sprawdzenia”**.
- Starsze pliki `X.asystent.session.json` (bez pola `workingSha256`) nadal otwierają się bez błędów; pole zostanie dopisane przy najbliższym zapisie kopii roboczej.

![Czerwony baner zewnętrznej zmiany pliku z przyciskiem „Przeładuj z dysku”](instrukcja/07-zmiana-zewnetrzna.png)

**Ochrona plików wynikowych przed nadpisaniem:**
- Jeśli w trakcie tej samej sesji Huba eksportujesz `X.klient.docx` albo `X.final.docx` ponownie, a nikt nie zmieniał tego pliku poza programem, zapis przechodzi bez dodatkowych pytań.
- Jeśli plik `X.klient.docx`, `X.final.docx`, `X.final.pdf` albo `X.redline.docx` istniał w folderze już wcześniej (sprzed uruchomienia Huba) albo został zmieniony poza TropWord, program **odmawia automatycznego nadpisania** i wyświetla w oknie pole wyboru **„Nadpisz istniejący plik …”** — dopiero po jego zaznaczeniu możesz ponowić zapis.
- Dowiązania symboliczne (symlinki) są zawsze odrzucane przy zapisie.

### Aliasy własnego autora z innego edytora (np. `WordCraft User`)

Jeśli wcześniej edytowałeś plik w innym edytorze (np. w WordCraft) bez ustawienia dokładnie takiego samego nazwiska jak `--author` w TropWord, zmiany i komentarze mogą być podpisane domyślną nazwą (np. `WordCraft User`, `Author`, `Autor`, `Microsoft Office User`, `User`, `Użytkownik`) albo wariantem Twojego nazwiska (np. `Anna Nowak` zamiast `r.pr. Anna Nowak`, inna wielkość liter, brak polskich znaków lub inne odstępy).

- **Wykrywanie przy otwarciu i przed eksportem:** TropWord wyświetla bursztynowy baner ostrzegawczy u góry okna oraz analogiczny blok ostrzeżenia w oknie **„Eksportuj dla klienta”** z dokładną liczbą otwartych zmian i komentarzy danego aliasu.
- **Zawsze decyduje prawnik (nigdy po cichu):** bez potwierdzenia TropWord traktuje wpisy tego aliasu jak zmiany innego autora — blokuje eksport czysty (`X.final.docx` / `X.final.pdf`), a komunikat odmowy wymienia wykryty alias i wskazuje sposób naprawy.
- **Potwierdzenie i cofnięcie:** kliknięcie **„Traktuj „…” jako własnego autora”** (w banerze lub w oknie eksportu) zapisuje decyzję dla tego dokumentu w `X.asystent.session.json`. Potwierdzone aliasy są wyświetlane w oknie eksportu z przyciskiem **„Cofnij”**; po potwierdzeniu `X.klient.docx` przepisuje je na Twoje nazwisko (w zmianach śledzonych, komentarzach, wykazie osób i właściwościach pliku), `X.final.docx` / `X.final.pdf` przyjmuje je jako Twoje zmiany, a komentarze pod tym aliasem można oznaczać jako wewnętrzne. Zmiany rzeczywiście innych autorów (strony przeciwnej) pozostają zablokowane i nietykalne.
- **Właściwości pliku (`docProps`):** niezależnie od potwierdzenia aliasu, eksporty `X.klient.docx` i `X.final.docx` czyszczą nazwę aplikacji `WordCraft` z `docProps/app.xml` oraz domyślne `WordCraft User` z `docProps/core.xml`.

### Audyt prawniczy (lokalny, bez AI)

Zakładka **Audyt prawniczy** w prawym panelu uruchamia deterministyczne, lokalne kontrole dokumentu — nie korzysta z modeli AI.

![Zakładka „Audyt prawniczy” z filtrami kategorii i listą wykrytych uwag](instrukcja/04-audyt-prawniczy.png)

Co sprawdza audyt:
- **Definicje:** terminy pisane Wielką Literą użyte bez definicji w tekście oraz niekonsekwencje w nazewnictwie.
- **Odesłania:** odwołania wewnętrzne do paragrafów (`§`) i załączników (`Załącznik nr …`), z rozpoznawaniem automatycznej numeracji Worda zarówno przypisanej bezpośrednio do akapitu, jak i dziedziczonej ze stylu akapitu (`styles.xml` i łańcuch `basedOn`). Nad listą uwag wyświetla się zwięzłe podsumowanie (ile wystąpień sprawdzono, ile ma niezgodności i ile pominięto z powodu numeracji automatycznej Worda).
- **Cytowania:** wykryte w tekście akty prawne, sygnatury orzeczeń, akty prawa UE i interpretacje wraz ze statusem ich weryfikacji (brak sprawdzenia jest wyraźnie oznaczony jako `do sprawdzenia: nic nie sprawdzono`).
- **Przed wysłaniem (`pre_send`):** deterministyczne polskie kontrole higieny umowy i pisma przed wysyłką do klienta lub złożeniem do sądu — każda uwaga ma krótkie uzasadnienie **Dlaczego:** oraz klikalną kotwicę akapitu:
  - **Pozostałe puste pola szablonu** *(ostrzeżenie)*: m.in. `[…]`, `[...]`, `___`, `….`, `XX`, `[data]`, `[imię i nazwisko]`, `{{…}}`, `dd.mm.rrrr` (z ochroną przed fałszywymi alarmami dla liczb rzymskich takich jak `XX wieku` czy `Rozdział XX` oraz cytowań `[w:]`).
  - **Pary polskich pojęć mylących** *(ostrzeżenie „do sprawdzenia”, nigdy twardy błąd)*: `odstąpienie / wypowiedzenie`, `najemca / wynajmujący`, `zleceniodawca / zleceniobiorca`, `zamawiający / wykonawca` (przy konflikcie ze zdefiniowanymi rolami stron albo odwróceniu świadczeń) oraz `kara umowna / odszkodowanie` (w tym kara umowna za opóźnienie w płatności pieniężnej z art. 483 § 1 k.c.; poprawne klauzule odszkodowania uzupełniającego z art. 484 § 1 k.c. nie wywołują fałszywego alarmu).
  - **Podstawy polskiej typografii** *(informacja / niska waga)*: cudzysłowy proste `"..."` zamiast `„...”`, łącznik `-` zamiast półpauzy `–` między spacjami lub w zakresach liczbowych/czasowych (z pominięciem kodów pocztowych, NIP-ów i dat ISO), podwójne spacje oraz — po zaznaczeniu opcji **„Sprawdzaj spójniki (twarde spacje)”** — zgrupowana per akapit kontrola brakujących twardych spacji po jednoliterowych spójnikach i przyimkach (`a, i, o, u, w, z`).
  - **Hiperłącza i adresy URL** *(informacja / niska waga)*: uszkodzone hiperłącza (brak relacji, brak zakładki, link do pliku lokalnego na dysku, nieprawidłowy adres), nieaktywne hiperłącza bez adresu docelowego oraz adresy URL wpisane jako zwykły tekst.

Przyciski kategorii (**Wszystkie**, **Definicje**, **Odesłania**, **Cytowania**, **Przed wysłaniem**), pole **„Tylko do sprawdzenia”** oraz opcjonalny przełącznik **„Sprawdzaj spójniki (twarde spacje)”** (domyślnie wyłączony, aby nie tworzyć szumu) zawężają i dopasowują listę uwag. Kliknięcie dowolnej uwagi przewija dokument do odpowiedniego akapitu. Przycisk **„Uruchom audyt”** odświeża wynik dla bieżącego stanu dokumentu.

### Ograniczenia edycji w oknie

- **Treść główna i tabele** są w pełni edytowalne bezpośrednio na kartce.
- **Nagłówki, stopki i przypisy są tylko do odczytu.** Dwuklik na nagłówku, stopce lub przypisie nie otwiera edycji i podświetla wskazówkę nad paskiem formatowania na czerwono. Aby zmienić treść nagłówka, stopki lub przypisu (albo rozstrzygnąć w nich zmiany śledzone), edytuj oryginał w zewnętrznym edytorze przed otwarciem w TropWord.
- **Lista punktowana** jest wyłączona — zamiast niej korzystaj z **Listy numerowanej** (wpisanie `- ` lub `* ` na początku akapitu wstawia zwykły znak myślnika/gwiazdki ze spacją zamiast automatycznego punktora).
- **Gdy w trakcie Twojego pisania napłyną zmiany Asystenta:** wpisane znaki są chwilowo buforowane (pasek statusu pokazuje *„Wczytywanie zmian Asystenta… To, co teraz wpiszesz, pojawi się w tekście zaraz po wczytaniu”*) i dopisywane automatycznie po wczytaniu. Jeśli akapit, w którym pisałeś, zniknął albo zmienił się tak, że nie można bezpiecznie wstawić tekstu w to samo miejsce, program nie wpisuje go w przypadkowym miejscu — pokazuje go w czerwonym pasku do skopiowania.

---

## 4. Pliki w katalogu sprawy

Wszystkie pliki robocze i wynikowe powstają w katalogu sprawy obok oryginalnego dokumentu `X.docx` i przejmują jego nazwę bazową (`X`).

| Nazwa pliku | Co to jest | Czy TropWord go zmienia? | Czy wysyłać poza kancelarię? |
|---|---|---|---|
| `X.docx` | Oryginał dokumentu (np. od klienta) | **Nigdy** (100% tylko do odczytu) | Tylko jeśli to Twoja własna wersja bazowa |
| `X.asystent.docx` | Kopia robocza z propozycjami Asystenta i Twoimi poprawkami | Tak (zapis automatyczny i przycisk „Zapisz kopię”) | **Nie** (plik roboczy kancelarii) |
| `X.asystent.session.json` | Plik sesji: uzasadnienia zmian, flagi `verification`, komentarze wewnętrzne, potwierdzone aliasy własnego autora, pieczęć `workingSha256` i odciski treści zmian, historia operacji | Tak (aktualizowany razem z kopią roboczą) | **Nie** (wewnętrzne notatki i metadane) |
| `X.klient.docx` | Wersja ze śledzonymi zmianami dla drugiej strony (bez śladu „Asystenta”) | Zapisywany w oknie „Eksportuj dla klienta” | **Tak** (wersja redline do negocjacji) |
| `X.final.docx` | Wersja czysta, bez zmian śledzonych i komentarzy | Zapisywany w oknie „Eksportuj dla klienta” | **Tak** (wersja gotowa do podpisu) |
| `X.final.pdf` | Wersja czysta zapisana jako PDF | Zapisywany przyciskiem „Zapisz PDF” | **Tak** (gotowy PDF do podpisu / wysyłki) |
| `X.redline.docx` | Wynik porównania dwóch wersji dokumentu (lub sesji z wersją na dysku) | Zapisywany w oknie „Porównaj wersje” / „Porównaj z wersją na dysku (redline)” | Według potrzeb (np. załącznik z różnicami) |
| `X.kopia-RRRRMMDD-GGMMSS.docx` | Osobna kopia bieżącej sesji zapisana przy konflikcie z plikiem na dysku | Zapisywany przyciskiem „Zignoruj i zapisz jako kopię” (nigdy nie nadpisuje istniejącego pliku) | **Nie** (plik roboczy do porównania lub dalszej pracy) |

---

## 5. Współpraca z asystentem AI przez MCP

TropWord nie ma wbudowanego czatu AI. Zamiast tego udostępnia lokalny serwer **MCP (`stdio`)**, do którego podłączają się Twoje programy AI — **Claude Desktop**, **Codex** lub **T3 Code** (także kilka wątków jednocześnie, bez konfliktu portów). Wszystkie propozycje asystenta trafiają przez lokalny Hub do otwartego okna dokumentu i wymagają Twojej decyzji.

W oknie **„Połączenie z asystentem”** (górny pasek) możesz w dowolnej chwili sprawdzić **„Ostatnie zdarzenia w historii dokumentu”** (które narzędzie było wywołane i czy zostało zastosowane, czy odrzucone).

### 8 narzędzi MCP dostępnych dla asystenta

| Narzędzie | Co robi (w języku prawnika) |
|---|---|
| `open_document` | Otwiera wskazany dokument `.docx` z katalogu sprawy w oknie TropWord (oryginał pozostaje nietknięty; asystent nie może sam włączyć trybu „Własny projekt”). |
| `inspect_document` | Odczytuje treść dokumentu, tabele, komentarze oraz aktualny numer rewizji, aby asystent znał dokładny tekst akapitów przed zaproponowaniem poprawek. Gdy dokument używa czcionek spoza zestawu PDF, zwraca dodatkowo listę `missingFonts` (czcionka, ewentualne `altName` i rodzina zastępcza), aby asystent mógł ostrzec prawnika przed eksportem PDF. |
| `propose_edit` | Proponuje zmianę lub usunięcie konkretnego fragmentu tekstu w akapicie albo komórce tabeli jako zmianę śledzoną autora *Asystent* (z uzasadnieniem i podstawą prawną). Nie może edytować wewnątrz otwartej zmiany innego autora ani akapitu, w którym właśnie piszesz. |
| `propose_insert_paragraph` | Wstawia nowy akapit lub klauzulę po wskazanym akapicie jako zmianę śledzoną autora *Asystent*. |
| `propose_comment` | Dodaje komentarz do wybranego cytatu lub odpowiedź w istniejącym wątku komentarzy (bez zmieniania treści umowy). |
| `run_legal_audit` | Uruchamia lokalny, deterministyczny audyt definicji, odesłań, cytowań oraz kontroli przed wysłaniem (`pre_send`: puste pola szablonu, pary mylące, polska typografia, hiperłącza i zwykłe URL-e; opcjonalny parametr `includeOrphanSpaces` włącza kontrolę twardych spacji po spójnikach) i zwraca listę uwag. |
| `apply_typography` | Stosuje polskie reguły typograficzne (twarde spacje, cudzysłowy „…”, półpauzy). Dla całego dokumentu bez śledzenia zmian jest zablokowane, dopóki prawnik sam nie przełączy trybu na „Własny projekt”. |
| `save_working_copy` | Zapisuje na dysk kopię roboczą `X.asystent.docx` oraz plik sesji `X.asystent.session.json`. |

### Flaga „do sprawdzenia” (`verification`)

Jeśli propozycja lub komentarz asystenta powołuje się na przepis prawa, orzeczenie, akt UE lub interpretację, TropWord oznacza to miejsce etykietą **„do sprawdzenia”**. Flaga znika wyłącznie wtedy, gdy asystent (np. przez narzędzia weryfikujące z Tropu) przekaże niepustą listę sprawdzeń, w której każde sprawdzenie ma wynik pozytywny (rejestr: `found`, cytat: `checked_found`, obowiązywanie: `in_force`). W każdym innym przypadku flaga pozostaje widoczna i blokuje zbiorczą akceptację oraz przypomina o weryfikacji przed eksportem.

### Co się dzieje przy nieznanym wyniku wywołania

Jeżeli podczas wywołania narzędzia MCP połączenie z Hubem zostanie przerwane lub upłynie czas oczekiwania **po** wysłaniu żądania:
- Narzędzia bezpieczne dla treści (`inspect_document`, `run_legal_audit`, `open_document`) mogą zostać automatycznie ponowione raz.
- **Pięć narzędzi zmieniających dokument** (`propose_edit`, `propose_insert_paragraph`, `propose_comment`, `apply_typography`, `save_working_copy`) **nigdy nie jest ponawianych automatycznie**, aby uniknąć zdublowania poprawki lub komentarza.
- Zamiast ponawiać, TropWord zwraca asystentowi wyraźną odmowę:
  > *„Wynik wywołania „…” jest nieznany: … Nie ponowiono wywołania automatycznie. Wywołaj inspect_document, aby sprawdzić, czy zmiana została zastosowana, zanim spróbujesz ponownie.”*

---

## 6. Najczęstsze problemy i komunikaty programu

| Komunikat na ekranie lub w terminalu | Co oznacza i jak go rozwiązać |
|---|---|
| **„Nie można uruchomić sesji”** → *„Brak sesji z lokalnym Hubem MCP. Otwórz adres wypisany przez Hub przy starcie (z fragmentem #token=…) albo wypisz nowy poleceniem „lex-docx-mcp --print-url”.”* | Otwarto sam adres `http://127.0.0.1:<port>/` bez ważnego ciasteczka sesji albo użyto wygasłego (starszego niż 10 min) lub już zużytego tokena. Wygeneruj świeży adres poleceniem `lex-docx-mcp --print-url --no-open` i wklej go do przeglądarki. |
| *„Hub został uruchomiony ponownie i nie rozpoznaje tej karty (sesja przeglądarki wygasła). Otwórz nowy adres z #token=… wypisany przez Hub albo poleceniem „lex-docx-mcp --print-url”.”* | Sesja wygasła (po 12 godzinach) albo Hub został uruchomiony na innym katalogu spraw. Pobierz nowy jednorazowy adres poleceniem `lex-docx-mcp --print-url --no-open`. |
| *„Brak połączenia z Hubem TropWord; ponawiam połączenie i uwierzytelnienie. Zmiany z okna zapiszą się po odzyskaniu połączenia.”* | Hub został zamknięty lub chwilowo nie odpowiada. Uruchom Hub ponownie na tym samym porcie i katalogu spraw — karta sama odzyska połączenie. |
| *„Wykryto zewnętrzną zmianę / Nie zapisano: plik „…” zmienił się na dysku poza TropWord od ostatniego odczytu lub zapisu przez TropWord (sprawdzono rozmiar, czas modyfikacji i sumę sha256 pliku)…”* | Plik zmodyfikował inny program (np. Word lub WordCraft). TropWord celowo nic nie nadpisał. Na czerwonym banerze wybierz **„Przeładuj z dysku”**, **„Porównaj z wersją na dysku (redline)”** albo **„Zignoruj i zapisz jako kopię”**. |
| *„Eksport czysty (.final.docx) jest zablokowany: pozostały otwarte zmiany innych autorów…”* | W dokumencie zostały nierozstrzygnięte poprawki strony przeciwnej albo zmiany zapisane pod innym wariantem Twojego nazwiska / domyślną nazwą z innego edytora (np. `WordCraft User`). Dla cudzych zmian przyjmij lub odrzuć każdą zmianę (pojedynczo lub przyciskiem dla autora). Jeśli komunikat wskazuje wykryty alias Twojego nazwiska, kliknij **„Traktuj „…” jako własnego autora”** w banerze lub w oknie eksportu. |
| *„Wykryto autora „…” … Bez Twojego potwierdzenia TropWord traktuje te wpisy jak zmiany innego autora…”* | W dokumencie są otwarte zmiany lub komentarze podpisane domyślną nazwą innego edytora (np. `WordCraft User`, `Author`) albo wariantem Twojego nazwiska (np. bez tytułu `r.pr.`). Jeśli to Twoje poprawki, kliknij **„Traktuj „…” jako własnego autora”**, aby odblokować eksport czysty i przepisać je na Twoje nazwisko w `X.klient.docx`. Jeśli to wpisy innej osoby, zostaw je niepotwierdzone. |
| *„Plik „…” już istnieje w katalogu roboczym…”* | Zabezpieczenie przed przypadkowym nadpisaniem gotowego pliku wynikowego (`.klient.docx`, `.final.docx`, `.final.pdf` lub `.redline.docx`). Zaznacz pole **„Nadpisz istniejący plik …”** w oknie dialogowym i kliknij przycisk eksportu lub porównania ponownie. |
| *„Odmowa zapisu PDF: w wygenerowanym pliku brakuje … akapitu/akapitów z dokumentu (…). Plik PDF nie został zapisany.”* | Twarda odmowa: kontrola wykryła, że w wygenerowanym PDF zginął fragment tekstu. Tego komunikatu nie można obejść. Zapisz wersję czystą jako `X.final.docx` i wygeneruj PDF z zewnętrznego edytora, a następnie sprawdź wydruk. |
| *„Nie opuszczono dokumentu: poprawek z okna nie udało się zapisać w Hubie…”* lub czerwony pasek konfliktu z przyciskami **„Pobierz moją wersję (.docx)”** / **„Przenieś moje poprawki do nowej wersji”** / **„Wczytaj wersję z Hubu”** | W czasie Twojej edycji wersja w Hubie się zmieniła albo zapis nie dotarł do Huba. Skorzystaj z **„Przenieś moje poprawki do nowej wersji”**, a gdy zmiany dotyczą tego samego akapitu — pobierz kopię zapasową przyciskiem **„Pobierz moją wersję (.docx)”** i przepisz rozbieżny fragment ręcznie. |
| *„Hub na porcie … pracuje na katalogu „…”, a podano --workspace „…”.”* | Na wskazanym porcie działa już Hub dla innej sprawy. Uruchom drugi Hub na innym porcie (np. `--port 3105`) albo zamknij poprzedni Hub. |
| *„Nie znaleziono w pliku komentarzy oznaczonych jako wewnętrzne (liczba: …). Eksport dla drugiej strony jest zablokowany…”* | Komentarz oznaczony wcześniej jako wewnętrzny zniknął z pliku (np. po edycji poza TropWord). Kliknij **„Zdejmij oznaczenie”** w czerwonym komunikacie w prawym panelu i w razie potrzeby oznacz właściwy komentarz ponownie. |
| *„Wykryto zewnętrzną edycję kopii roboczej „…” między sesjami TropWord (porównano sumę sha256 pliku na dysku z polem workingSha256 w zapisie sesji)…”* | Kopia robocza `X.asystent.docx` była zapisana poza TropWord (np. w WordCraft). Program nie przypisał uzasadnień ani weryfikacji po przenumerowanych `w:id`, lecz dopasował je po treści zmian; zmiany niejednoznaczne lub bez odpowiednika zostały oznaczone jako **„do sprawdzenia”**. Przejrzyj oznaczone zmiany ręcznie, a po sprawdzeniu zapisz kopię przyciskiem **„Zapisz kopię”**, aby uaktualnić pieczęć `workingSha256`. |
