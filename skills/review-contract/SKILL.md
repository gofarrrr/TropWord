---
name: review-contract
description: Przegląd projektu umowy .docx pod kątem ryzyk prawnych i biznesowych za pomocą narzędzi MCP LexDocx.
---

# Przegląd umowy (Review Contract)

## Procedura pracy (wyłącznie narzędzia MCP — niezależne od klienta)

1. Otwórz wskazany dokument w trybie recenzji (`open_document` z `mode: "review"`).
2. Pobierz strukturę dokumentu wraz z tabelami (`inspect_document` z `includeTables: true`).
3. Przeanalizuj kluczowe obszary ryzyka:
   - Definicje i spójność oznaczeń Stron (np. Zamawiający vs Zleceniodawca).
   - Harmonogram i wynagrodzenie w tabelach (`tbl_X.r_Y.c_Z.p_W`).
   - Przeniesienie praw autorskich i pola eksploatacji.
   - Kary umowne, górny limit odpowiedzialności (cap) i siła wyższa.
   - Odesłania wewnętrzne (§, ust., Załączniki).
4. Wprowadzaj wyłącznie konkretne, uzasadnione propozycje:
   - Modyfikacje istniejącego tekstu: `propose_edit` (podaj `anchorId`, dokładny `oldText`, `newText`, `reason` oraz `legalBasis`). Nigdy nie dziel akapitu znakiem nowej linii w `propose_edit`.
   - Nowe klauzule (np. Siła Wyższa): `propose_insert_paragraph` po właściwym `afterAnchorId`.
   - Uwagi wymagające decyzji biznesowej lub wyjaśnienia: `propose_comment` (kategoria `risk` lub `question`).
5. Po zakończeniu serii zmian uruchom deterministyczny audyt (`run_legal_audit`) i zgłoś prawnikowi wykryte błędy definicji, odesłań `§` oraz cytowania oznaczone jako `do sprawdzenia`.
6. Zapisz stan roboczy (`save_working_copy`).
