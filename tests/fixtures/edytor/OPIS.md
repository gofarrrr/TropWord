# Fikstury z edytora (runda R0)

Wszystkie pliki są syntetyczne (zero danych rzeczywistych). Pliki `*-lo.docx` zostały zapisane przez prawdziwy edytor, LibreOffice Writer, więc zawierają jego kształty XML (znaczniki `w:rPr` w każdym przebiegu, `w:start`/`w:end` zamiast `w:left`/`w:right`, style `Bold`, brak `w14:paraId`).

- Program: LibreOffice 26.8.3.1 (build 861effc5289d539f15c4c18d1ba8579ffd78728b), filtr `MS Word 2007 XML` (konwersja headless).
- System: macOS 13.7.8 (22H730), x86_64.
- Data zapisu: 2026-12-03 (znacznik w sondzie: 2026-12-03T10:05:55Z; `fx5-lo.docx`: 2026-12-03, ten sam program).
- Wersja Worda: brak. Pliki z Microsoft Word nie są objęte tą rundą (patrz R7 w `docs/PLAN-folio.md`).

| Plik | Odpowiednik z planu | Zawartość | Źródło | sha256 |
| --- | --- | --- | --- | --- |
| `a1-lo.docx` | A1 (fikstura z rundy Y), część FX-3 | 2 akapity numerowane: pogrubienie w środku, przypis dolny, tabulator, „10%”. | kopia `src/hub/fixtures/a1-libreoffice.docx` | `bdd0003db3fa9d5001e2e1f11c972476fd4da152ad5918c37637ef7e370497ad` |
| `umowa-lo.docx` | FX-3 | Umowa: lista numerowana, tabela harmonogramu, przypis, nagłówek i stopka z polem PAGE (3 warianty nagłówka), polskie znaki, twarda spacja w „1 000 zł”. | `zrodla/gen_src.py umowa` → LibreOffice (`zrodla/build_fixtures.sh`) | `738006c363bd8681e30d571e8d4374730fbdc58beea367d6f1dae4354572c2bf` |
| `recenzja-lo.docx` | FX-2 (odpowiednik z LibreOffice) | Ta sama umowa po recenzji: 3 zmiany śledzone „Jan Kowalski” (wstawka, usunięcie + wstawka w jednym akapicie), wątek komentarzy (komentarz „Recenzent Testowy” + odpowiedź Jana). | `zrodla/gen_src.py recenzja` → LibreOffice | `badc794f8516a03fc14e0f19abcaa470f4b959a8850009fee0e6b7ab997ee93c` |
| `p3000-lo.docx` | FX-7 (wydajność) | 3000 akapitów, 300 cudzych zmian śledzonych (wstawki Jana). | `zrodla/gen_src.py p3000` → LibreOffice | `e4e2d40373c9fc4a47b56c7b70828d63a2c3cd3b8b44253fcef7680cf6b0281f` |
| `fx5-lo.docx` | FX-5 (część rzadkich elementów) | Rysunek PNG w akapicie, symbol `w:sym`, łącznik nierozdzielający, hiperłącze, zakładka, kontrolka treści (`w:sdt`), wzór `m:oMath`, 2 przypisy, tabela zagnieżdżona. Brak pola tekstowego (LibreOffice nie zapisuje go z syntetycznego źródła w tej rundzie). | `zrodla/gen_fx5.py` → LibreOffice (`zrodla/build_fx5.sh`) | `56d78a44ec5e0d0744da45a98153145cf137c9ba34ed5f61ff8d5dd877dfb4cc` |
| `genb-gen.docx` | FX-6 [GEN] | Plik GENEROWANY skryptem (NIE zapisany przez edytor): akapit z przypisem i komentarzem, wątek komentarzy z odpowiedzią w `commentsExtended`, zmiana śledzona Jana (usunięcie + wstawka), element `customXml` ze znacznikiem. Drugi przypadek wątku komentarzy (T07). | sonda porównawcza (generator poza repozytorium) | `f0eebb2fbdc8b47f761ada5c5047a3671433e8bca5d2ad7880dab9b367406b48` |

## Odtworzenie

`sh zrodla/build_fixtures.sh` (umowa, recenzja, p3000) i `sh zrodla/build_fx5.sh` wymagają `/Applications/LibreOffice.app` i Pythona 3. Wynik nie jest bajtowo powtarzalny (LibreOffice zapisuje czasy), dlatego pliki są zamrożone w repozytorium, a sumy kontrolne powyżej identyfikują wersje używane przez testy. `zrodla/build_fixtures.sh` zapisuje do swojego katalogu (`*-lo.docx`) i zapisuje `LO-VERSION.txt`; po odtworzeniu trzeba skopiować pliki o oczekiwanych nazwach.

## Wierność

Fikstury mają tożsamość kanoniczną, nie bajtową, wobec źródła generatora; testy `tests/engine-gate` porównują wynik zapisu folio z TĄ fiksturą, nie ze źródłem.

## Pochodzenie plików bez pełnego odtworzenia (uzupełnienie 2026-12-08)

Uzupełnienie oparte wyłącznie na zawartości repozytorium (historia Git, metadane pakietów, istniejące opisy). Czego nie da się ustalić, jest oznaczone jako NIEZNANE.

### `genb-gen.docx`

- **Dodany:** commit `7f81583` (2026-12-03, runda R0), razem z pozostałymi plikami z tego katalogu. Wcześniejszej historii pliku w repozytorium nie ma.
- **Generator: NIEZNANY i spoza repozytorium.** W repozytorium nie ma skryptu, który go tworzy (przeszukano `tests/fixtures/edytor/zrodla/`, `tests/fixtures/gen/` i całe drzewo pod kątem nazwy generatora). Wiersz tabeli mówi tylko „sonda porównawcza”; sama sonda (katalog roboczy poza repozytorium) nie jest dostępna, więc pliku nie da się odtworzyć z kodu.
- **Co mówi sam plik:** `docProps/app.xml` ma `<Application>SyntheticGen</Application>`; `docProps/core.xml` ma tytuł „Test syntetyczny”, autora i ostatniego modyfikującego „Syntetyczny Autor” oraz datę utworzenia 2026-11-20T09:00:00Z (to dane wpisane przez generator, nie data zapisu w repozytorium). Autorzy komentarzy to „Recenzent Testowy” i „Autor Odpowiedzi”, a `customXml/item1.xml` zawiera znacznik testowy `zachowaj-mnie-synthetic-42`. Przejrzano `core.xml`, `app.xml`, `comments.xml` i `customXml`: wszystkie wartości są wyraźnie syntetyczne, nie znaleziono danych osobowych.
- **Autorstwo i licencja:** materiał własny projektu LexDocx, wytworzony w ramach własnej rundy rozwojowej (sonda porównawcza rundy R0), zawierający wyłącznie dane syntetyczne; podlega licencji projektu. Samego generatora nie ma w repozytorium — do zrobienia pozostaje odtworzenie generatora w `zrodla/` albo zastąpienie pliku fiksturą z `tests/fixtures/gen/` (tam generator jest w repozytorium).
- **Użycie:** testy `tests/engine-gate/comments-header.test.ts`, `tests/acceptance/r4-blockers.test.ts`, `tests/acceptance/r3o-b5-reply-anchor.test.ts`, `src/hub/r5e-workflow-matrix.test.ts` i testy e2e `r3h`/`r3k`. Suma kontrolna w tabeli powyżej zgadza się z plikiem (sprawdzone 2026-12-08).

### `a1-lo.docx` (i jego kopia `src/hub/fixtures/a1-libreoffice.docx`)

- **Oba pliki są identyczne bajt w bajt** (sha256 `bdd0003db3fa9d5001e2e1f11c972476fd4da152ad5918c37637ef7e370497ad`, sprawdzone 2026-12-08). Pierwszy raz dodano `src/hub/fixtures/a1-libreoffice.docx` (commit `e53e358`, 2026-12-03, runda Y1, razem z testem `src/hub/inline-fidelity.test.ts`); kopię `a1-lo.docx` dodano tego samego dnia w `7f81583` (R0).
- **Program:** `docProps/app.xml` podaje `LibreOffice/26.8.3.1$MacOSX_X86_64`, build `861effc5289d539f15c4c18d1ba8579ffd78728b`, czyli ten sam program co reszta plików `*-lo.docx` z tego katalogu. Pola `dc:creator` i `cp:lastModifiedBy` w `core.xml` są puste, język `pl-PL`.
- **Źródło treści:** według `docs/review/runda-y-a1.md` plik zapisano z „syntetycznego dokumentu Flat ODF”. **Tego dokumentu Flat ODF nie ma w repozytorium** i nie ma skryptu, który go tworzy; pliku nie da się więc odtworzyć z repozytorium (inaczej niż `umowa-lo`, `recenzja-lo`, `p3000-lo` i `fx5-lo`). Treść jest opisana w tabeli powyżej (2 akapity numerowane, pogrubienie, przypis, tabulator, „10%”).
- **Autorstwo i licencja:** materiał własny projektu LexDocx, wytworzony w ramach własnej rundy rozwojowej (runda Y1, zapisany przez LibreOffice z syntetycznego dokumentu Flat ODF), zawierający wyłącznie dane syntetyczne; podlega licencji projektu. Samego źródłowego dokumentu Flat ODF ani skryptu generującego nie ma w repozytorium.
- Ponieważ `docs/review/` może zostać przeniesione poza publiczne repozytorium, ta notka jest jedynym trwałym opisem pochodzenia; w `src/hub/fixtures/` jest krótki `OPIS.md` odsyłający tutaj.
