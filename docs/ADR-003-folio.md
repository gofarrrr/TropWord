# ADR-003: folio jako silnik .docx i okna edycji (wyniki rundy R0)

**Status:** decyzja kierunkowa zatwierdzona przez właściciela (`docs/DECYZJE-folio.md`, 2026-12-03); ten dokument zapisuje wyniki rundy R0 (bramka, niewiadome 1-10) i wnioski dla R1-R3. R0 nie zmienia ścieżki produkcyjnej: hub, MCP i okno działają jak przed rundą.

Oznaczenia: **SPRAWDZONE** = test w `tests/engine-gate` z wynikiem liczbowym (uruchom `npm run test:engine-gate`; liczby zapisują się do `out/engine-gate/*.json`), **ŹRÓDŁO** = odczytane z paczki w `node_modules`, **NIESPRAWDZONE** = wymaga przeglądarki albo Worda; podano, jak sprawdzi to późniejsza runda.

## 1. Decyzja

1. Silnikiem edycji .docx w LexDocx staje się `@stll/folio-core` (serwerowy `FolioDocxReviewer`), a oknem `@stll/folio-react` (`<DocxEditor>`). Hub, osiem narzędzi MCP, kontrakt Trop, strażnicy, audyt prawniczy i warstwa eksportu zostają (plan: `docs/PLAN-folio.md`).
2. Wersje przypięte dokładnie, bez `^`:
   - `@stll/folio-core` **0.89.0**, `@stll/folio-react` **0.42.8** (Apache-2.0),
   - przechodnie `@stll/*` przez `overrides`: `docx-core` 0.52.0, `folio-fonts` 0.1.0, `utf8-boundaries` 0.2.0, `template-conditions` 0.7.0, `conditions` 0.4.1,
   - peery wymagane przez folio zadeklarowane jawnie i przypięte: `yjs` 13.6.33, `y-protocols` 1.0.7, `use-intl` 4.15.1 oraz dziesięć pakietów `prosemirror-*` (wersje w `package.json`),
   - `react` i `react-dom` podniesione do `^19.2.0` (peer folio-react; zainstalowane 19.3.1).
3. Aktualizacja folio wyłącznie na osobnej gałęzi i na żądanie właściciela; każda zmiana wersji musi przejść `npm run test:engine-gate` (decyzja 11 właściciela).
4. Licencje: `THIRD-PARTY-NOTICES.md` w katalogu głównym (Apache-2.0 pakietów @stll, notka MIT Eigenpal z `NOTICE.md`, czcionki OFL-1.1, pozostałe licencje przechodnie).
5. `npm audit` zgłasza 1 lukę niskiego ryzyka w `esbuild` (odczyt plików na serwerze deweloperskim w Windows); występowała przed R0 i nie dotyczy tej rundy.

## 2. Bramka silnika

`npm run test:engine-gate` uruchamia `tests/engine-gate/*.test.ts` (29 testów, około 20 s). Jest też częścią `npm test`: pełny `npm test` trwa ok. 90 s, tyle samo co przed rundą w granicach rozrzutu (pomiary 81-101 s), więc nie wydłużył się o więcej niż 30 s.

Wejścia: fikstury zapisane w LibreOffice 26.8.3.1 (`tests/fixtures/edytor/`, opis i sumy sha256 w `OPIS.md`). Porównania kanoniczne: `src/core/canon-xml.ts` (port `canon.py` z sondy; reguły N1-N9 w komentarzu nagłówkowym, rozszerzenie: porównanie notatek i komentarzy per kontener z klejeniem przebiegów).

| Scenariusz (z sondy) | Wynik na folio-core 0.89.0 | Liczby (SPRAWDZONE) |
|---|---|---|
| T01 zapis bez edycji | TAK | 0 z 12 i 0 z 18 części różnych bajtowo; 0 kanonicznie |
| T02 propozycja + odrzucenie = oryginał (w sesji i po ponownym otwarciu) | TAK | 0 różnic kanonicznych, 0 utraconych elementów, 0 zmian Asystenta, 0 innych zmienionych części (a1, umowa) |
| T03 propozycja + przyjęcie zmienia tylko tekst | TAK | 0 różnic wobec oczekiwanego, 0 utraconych elementów, 0 pozostałych zmian |
| T04 sam komentarz | TAK | 0 różnic akapitów, 1 komentarz, kotwice 1/1/1, 0 innych zmienionych części |
| T05 zmiana Jana nienaruszona | TAK | 3/3 identyczne po propozycji i po odrzuceniu (z `w:id`, `w:date`, `w:author`), 3 z 3 propozycji zastosowane, w tym 2 w akapitach Jana |
| T06 decyzje selektywne | TAK | A przyjęta, B odrzucona, 0 zmian Asystenta, Jan 3/3 |
| T06b edycja w cudzej zmianie | TAK z opcją | z `existingRevisions: "refuse-cross-author"`: odmowa `existingRevisionConflict`, dokument kanonicznie bez zmian, Jan 3/3; **bez opcji** edycja zastosowana i zmiany Jana 2/3 identyczne |
| T07 wątek komentarzy | TAK | wątek odczytany (1 komentarz + 1 odpowiedź), odpowiedź z `w15:paraIdParent`, brak `[reply:`, cudze komentarze 2/2, 1 `commentReference` odpowiedzi, 0 błędów XML (recenzja-lo i plik generowany) |
| T08 numeracja i tabela | TAK | 0 różnic po odrzuceniu i po przyjęciu, `numbering.xml` bajtowo identyczny |
| T09 nagłówek | TAK z zastrzeżeniem | edycja treści: 0 z 6 części nagłówków/stopek zmienionych; zmiana w nagłówku zapisana (2 elementy `w:ins`/`w:del`), po odrzuceniu nagłówek kanonicznie równy oryginałowi; rozstrzygnięcie tylko dla całej historii (niewiadoma 9) |
| T10 polskie znaki, twarda spacja, „”, —, § | TAK | tekst zapisany co do znaku, 0 różnic kanonicznych, folio nie zmienia typografii (w przeciwieństwie do starego silnika) |
| Redline z otwartymi cudzymi zmianami (tylko obserwacja) | RYZYKO POTWIERDZONE | wejście: 3 otwarte zmiany Jana w obu plikach; wynik domyślnie (`final`): 1 zmiana, `verification: verified`, 0 zmian Jana, zmiany pod autorem z opcji, czyli cudze zmiany przyjęte po cichu; przy `original` też 0 zmian Jana (odrzucone po cichu). Blokada otwartych zmian w LexDocx to R6; test przypina to zachowanie, więc zmiana wersji folio, która je zmieni, zatrzyma bramkę |

Uwaga o procesie: testy kanonizacji i bramki zostały napisane przed uruchomieniem na folio, ale poszczególne asercje nie były osobno obserwowane na czerwono (wszystkie przeszły przy pierwszym poprawnym uruchomieniu po poprawkach składniowych); czułość na regresje zapewniają testy jednostkowe `src/core/canon-xml.test.ts` (CX1-CX15, w tym wykrywanie utraconego przypisu, zmienionego `w:id` i autora).

## 3. Niewiadome 1-10

| # | Pytanie | Wynik | Co z tego wynika |
|---|---|---|---|
| 1 | Cudze elementy bajtowo czy kanonicznie po pełnym przepisaniu | **SPRAWDZONE.** Kanonicznie: 3/3 w każdym scenariuszu (edycja w innym akapicie, w tym samym, komentarz, odpowiedź, nagłówek, pełny repack). Bajtowo: 3/3 dla edycji w innym akapicie i komentarzy, ale **2/3** przy edycji w akapicie z cudzą wstawką i **1/3** w akapicie z cudzym usunięciem i wstawką (folio zapisuje na nowo cały edytowany akapit, m.in. `<w:rPr></w:rPr>` → `<w:rPr/>`). Selektywny zapis zmienia po edycji bajty **wszystkich** akapitów (19/19): dopisuje `w14:paraId`/`w14:textId`; poza tymi atrybutami zmienia się 1 akapit (edytowany). Zapis bez edycji: 0 bajtów różnicy. Pełny repack (np. po `deleteComments`) zmienia też `[Content_Types].xml` i `document.xml.rels`. Po edycji w `document.xml` pojawiają się 3 wystąpienia `folio:` (deklaracja `xmlns:folio`, `mc:Ignorable`, atrybuty `folio:resolutionJoins`) | OBC-01 „bajt w bajt” da się spełnić tylko dla akapitów poza edytowanym. Strażnik cudzych zmian (R2) musi działać kanonicznie (id, data, autor, typ, tekst, `rPr` jako zbiór), zgodnie z decyzją 1 właściciela; strażnik zasięgu: zmiana kanoniczna tylko w akapitach operacji, `w14:paraId`/`textId` ignorowane (`canon-xml.ts` robi to). `folio:` do usunięcia przy eksporcie (R4) |
| 2 | Czy folio otwiera minimalne paczki z testów (sam `word/document.xml`) | **SPRAWDZONE.** 2 z 4 wariantów: sam `document.xml` i `document.xml` + `[Content_Types].xml` **nie otwierają się** (`Package relationships not found`); `document.xml` + `_rels/.rels` (z lub bez content types) otwiera się, edytuje i zapisuje | Testy huba z paczkami z jednym plikiem (`foreign-invariant.test.ts:14-18` i podobne) wymagają wspólnego pomocnika budującego poprawną paczkę (min. `_rels/.rels` i `[Content_Types].xml`) przed przepięciem na folio (R2/R5) |
| 3 | Trwałość `w:id` i `paraId` po zapisie i ponownym otwarciu | **SPRAWDZONE.** `paraId` nadawane przy pierwszej edycji wszystkim akapitom (19/19; fikstury LibreOffice nie mają `paraId`) i potem stabilne: 19/19 po ponownym zapisie i po ponownej edycji. `w:id` zmian: 7/7 stabilne po zapisie i po edycji, identyfikator w API (`getChanges().id`) równa się `w:id` w XML, 0 powtórzeń `w:id` | Stabilne kotwice z `paraId` i `changeId` z `w:id` (R2) są wykonalne. Kotwice `p_NNN` trzeba mapować na `paraId` dopiero po pierwszym zapisie (przed nim akapity mogą nie mieć `paraId` w pliku) |
| 4 | `refuse-cross-author` wobec zmian prawnika | **SPRAWDZONE.** Zmiana prawnika (autor „mec. Anna Nowak”, 2 elementy): edycja wewnątrz jej wstawki i edycja przecinająca granicę (tekst zwykły + wstawka) są odmówione (`existingRevisionConflict`), a tekst obok i inny akapit przechodzą. **Bez opcji** obie edycje przechodzą. Ręczna edycja prawnika bez śledzenia (0 znaczników w pliku): propozycja agenta nad tym tekstem przechodzi | Opcję trzeba ustawiać zawsze (domyślnie folio zmienia cudzą zmianę). Odmowa zmiany świeżo wpisanej bez śledzenia nie jest rolą silnika: musi ją wykryć hub (PROP-04, decyzja 6 właściciela: porównanie tekstu kotwicy z rewizją i odmowa) |
| 5 | Tabele i przypisy po edycji | **SPRAWDZONE w Node, NIESPRAWDZONE w oknie.** Edycja w komórce tabeli, w akapicie z odwołaniem do przypisu, w komórce tabeli zagnieżdżonej i obok rysunku/symbolu/pola/hiperłącza/zakładki: po odrzuceniu 0 różnic kanonicznych, 0 utraconych rodzajów elementów, 0 zmienionych innych części. Edycja treści przypisu: zastosowana, zapisana jako zmiana śledzona w `footnotes.xml`, po odrzuceniu `footnotes.xml` kanonicznie równy oryginałowi, 0 zmian Asystenta | Silnik utrzymuje tabele i przypisy. Zmiany w przypisie, jak w nagłówku, rozstrzyga się tylko dla całej historii (odrzucenie po id: 0/2). Edycja w samym oknie: sprawdzić w R3 (Playwright: wpisanie tekstu w komórce i w przypisie, zapis przez `ref.save()`, porównanie kanoniczne z hubem) |
| 6 | Ukrycie wbudowanych przycisków przyjmij/odrzuć | **ŹRÓDŁO; NIESPRAWDZONE w przeglądarce.** W typach `@stll/folio-react` nie ma żadnej właściwości dotyczącej przyjmowania/odrzucania (0 trafień). Istnieją: `showReviewControls` (ukrywa przełącznik śledzenia i wybór widoku znaczników, nie przyciski decyzji), `readOnly`, `reviewDisplayMode`, `customContextMenuItems` + `onCustomContextAction`, `showToolbar` | Pełne ukrycie przez właściwość jest mało prawdopodobne. R3: Playwright na `<DocxEditor>` z fiksturą recenzja-lo, lista wszystkich elementów z tekstem „Accept/Reject/Przyjmij/Odrzuć” (menu kontekstowe, panel komentarzy, pływające karty), a potem plan: CSS ograniczony do kontenera okna albo `readOnly` dla fragmentów; plan B z planu (hub wylicza decyzje z różnicy zbiorów zmian przy `editor-save` i odmawia zapisu, którego nie umie przypisać) pozostaje bezpiecznikiem |
| 7 | Zaznaczenie i cofanie po `loadDocumentBuffer` | **ŹRÓDŁO (tylko powierzchnia API); NIESPRAWDZONE zachowanie.** Są: `loadDocumentBuffer`, `loadDocument`, `hasPendingChanges`, `scrollToParaId`; zachowanie zaznaczenia i historii cofania nie jest opisane w typach | R3: Playwright: (a) zaznaczenie tekstu i kursor przed `loadDocumentBuffer`, po nim odczyt zaznaczenia; (b) Ctrl+Z po przeładowaniu; (c) pomiar czasu (sonda wcześniejsza: 83-114 ms na 6 stronach). Kryterium: przewinięcie przywrócone, brak utraty niezapisanych znaków (flush przed mutacją); utrata historii cofania akceptowalna, jeśli komunikat jest widoczny, w przeciwnym razie rozważyć wariant „pokój kanoniczny” z planu |
| 8 | Fonty i wasm lokalnie | **SPRAWDZONE statycznie; NIESPRAWDZONE w czasie działania.** `@stll/folio-fonts`: 240 plików (8 rodzin), 5,4 MB, `fonts.css` bez adresów zdalnych (0). Wasm: `text_shaper_bg.wasm` 584 KB (folio-core), `docx_kernel_bg.wasm` 333 KB (docx-core). W kodzie paczek brak żądań do hostów zewnętrznych poza odnośnikami w komentarzach i przestrzeniach nazw (`purl.oclc.org`, `learn.microsoft.com`, `wiki.archlinux.org`, `www.latofonts.com`). Wywołania `fetch` w 3 miejscach: `generated/text_shaper.js` i `docx-core/dist/projection.js` (ładowanie wasm po URL), `utils/runtimeJsonAsset.js` (zasoby JSON ładowane po URL poza `file:`: słowniki dzielenia wyrazów `layout-engine/measure/hyphenationDictionaries.js` i katalogi komunikatów `i18n/loadMessages.js`, czyli także katalog `pl`; R3 sprawdza, że oba trafiają do bundla lub są serwowane z huba) | R3: build Vite 8 z folio-react, test Playwright z rejestrem sieci (T-28): 0 żądań poza 127.0.0.1/::1 w pełnej sesji, wasm i JSON serwowane z bundla, fonty z `folio-fonts`. Rozmiar: bundle ok. 4,8 MB + fonty 5,6 MB (sonda UI), lokalnie bez znaczenia |
| 9 | Zmiana w nagłówku rozstrzygana pojedynczo | **SPRAWDZONE: NIE.** Nagłówek z 4 zmianami Asystenta i 2 zmianami innego autora: `rejectChange`/`acceptChange` po id 0 z 4 udanych, `getChanges()` nie obejmuje nagłówków; `resolveReviewedStory` rozstrzyga całą historię i **usuwa też zmiany innego autora** w niej (0 pozostałych, w tym 2 cudze) | Dla nagłówków, stopek i przypisów decyzja jest „wszystko albo nic”, także wobec cudzych zmian. Hub musi (R2/R6) albo odmawiać decyzji jednostkowej w tych historiach z komunikatem, albo odmawiać decyzji przy cudzych zmianach w tej historii (OBC-06), a agent powinien ograniczyć propozycje w nagłówku do dokumentów bez cudzych zmian w nim. Karta zmiany w nagłówku w `InspectorPanel` nie może obiecywać decyzji pojedynczej |
| 10 | Główna część pod inną nazwą (A32) | **SPRAWDZONE.** Pakiet z częścią główną `word/glowny.xml` (relacja `officeDocument`): folio otwiera (2 bloki), edytuje i **zapisuje pod standardową nazwą `word/document.xml`** (stara nazwa znika, 2 zmiany Asystenta w pakiecie). Stary silnik: odmowa „brak części word/document.xml” | A32 znika z podmianą silnika (potwierdzone testem). Konsekwencja: pierwszy zapis takiej paczki zmienia nazwę części głównej, więc strażnik zasięgu musi mapować części po relacji, nie po nazwie, a test „zapis bez edycji = 0 bajtów różnicy” nie dotyczy tego przypadku (R2) |

## 4. Dodatkowe ustalenia R0

- **Wydajność (niewiadoma nr 11, dodatkowa).** FX-7: 3000 akapitów, 300 cudzych zmian, pełny cykl (otwarcie, propozycja, zapis, ponowne otwarcie, odrzucenie, zapis) w jednym przebiegu ok. 7-8 s (otwarcie 1,4-1,7 s, propozycja 0,9-1,1 s, zapis 1,0-1,2 s, ponowne otwarcie 1,1-1,3 s, **odrzucenie 0,5-0,6 s**, zapis 1,7-2,1 s). Cudze zmiany: 300/300 identyczne bajtowo (propozycja w akapicie bez cudzych zmian), 0 różnic kanonicznych. Stary silnik: 13-19 s na samą decyzję. Pomiar to jeden przebieg na obciążonej maszynie, nie mediana z 5 (T-30 w R5).
- **Pełny repack jest rzadki.** Z 8 scenariuszy tylko `deleteComments` wymusił `full-repack` (powód `selectiveDeclined`); propozycje, komentarze, odpowiedzi, zmiany w nagłówku i decyzje zapisały się selektywnie. W R2 użyć `save({ repack: "refuse" })` dla mutacji agenta i świadomie przechodzić na `allow` tam, gdzie repack jest oczekiwany (usuwanie komentarzy).
- **Pliki pośrednie.** Test `npm test` zapisuje wyniki liczbowe do `out/engine-gate/` (katalog w `.gitignore`).

## 5. Konsekwencje dla R1-R3

R1 (szew silnika):
- eksport rozdzielony na „serializuj” i „obrób bajty”; pomocnik budujący poprawną paczkę (min. `_rels/.rels`) dla testów huba (niewiadoma 2),
- kanonizator `src/core/canon-xml.ts` jest gotowy do użycia przez `foreign-invariant.ts` w trybie kanonicznym.

R2 (silnik folio za flagą):
- `existingRevisions: "refuse-cross-author"` w każdej mutacji agenta (nr 4); sprawdzanie świeżości tekstu (PROP-04) po stronie huba,
- strażnik cudzych zmian i zasięgu: tożsamość kanoniczna z ignorowaniem `w14:paraId`/`textId`, `w:rsid*`; spodziewane różnice bajtowe w całym `document.xml` po pierwszej edycji (nr 1),
- kotwice `p_NNN` mapowane na `paraId` po pierwszym zapisie; `changeId` = `w:id` (nr 3),
- decyzje w nagłówkach, stopkach i przypisach: tylko całościowo, wraz z cudzymi zmianami w tej historii (nr 9, nr 5),
- strażnik mapuje części po relacji `officeDocument`, bo folio normalizuje nazwę części głównej (nr 10),
- czas decyzji przy 300 cudzych zmianach: ok. 0,5-0,6 s zmierzone w R0, do potwierdzenia medianą w T-30.

R3 (protokół i okno), do sprawdzenia w przeglądarce:
- nr 6 (przyciski decyzji), nr 7 (zaznaczenie i cofanie po `loadDocumentBuffer`), nr 8 (sieć i wasm w czasie działania), nr 5 (edycja w komórce i przypisie w oknie),
- test współbieżności: 100 powtórzeń „pisanie w oknie + `propose_edit` w trakcie”, 0 utraconych znaków.

R4 (eksport): czyszczenie atrybutów `folio:*`, `xmlns:folio` i tokenu `folio` w `mc:Ignorable` (3 wystąpienia w `document.xml` po jednej edycji); R6 (redline): blokada otwartych zmian przed `generateRedlineDocx`, bo domyślne widoki przyjmują lub odrzucają cudze zmiany po cichu.

## 6. Czego R0 nie sprawdził

- Pliki z Microsoft Word (brak Worda; R7), pole tekstowe w FX-5 (LibreOffice nie zapisał go z syntetycznego źródła), przeniesienia i zmiany formatu jako zmiany cudze (FX-2 z Worda), wynik `.klient.docx` w Wordzie i LibreOffice (R4/R7).
- Zachowanie w przeglądarce: niewiadome 6, 7, 8 oraz edycja w oknie z niewiadomej 5.
- Podmiana autora i skan wycieków na kopii roboczej folio (T11b/T12 sondy; warstwa eksportu bez zmian, test w R4).
