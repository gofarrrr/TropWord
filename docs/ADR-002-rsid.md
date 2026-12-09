# ADR-002: Atrybuty `w:rsid*` i element `<w:rsids>` przy eksporcie

**Status:** przyjęta 2026-12-01 przez właściciela

## Decyzja

Atrybuty `w:rsid*` oraz element `<w:rsids>` są usuwane we wszystkich częściach eksportowanego pliku, poza wnętrzem elementów `w:ins`, `w:del`, `w:moveFrom`, `w:moveTo` i `w:comment` innych autorów oraz poza znacznikami `w:moveFromRangeStart`, `w:moveFromRangeEnd`, `w:moveToRangeStart` i `w:moveToRangeEnd` innych autorów. Te elementy zostają identyczne bajt w bajt.

Ten sam wyjątek obejmuje każdy element z autorem innym niż Asystent, razem z całym jego wnętrzem. Dotyczy to zmian właściwości (`w:rPrChange`, `w:pPrChange` i pozostałych elementów `*PrChange`), znaczników `w:customXmlInsRangeStart`, `w:customXmlDelRangeStart`, `w:customXmlMoveFromRangeStart` i `w:customXmlMoveToRangeStart`, znaczników początku przeniesienia oraz komentarzy.

## Odchylenie

To jest świadome odchylenie od zdania specyfikacji: „w:rsid* i <w:rsids> usunięte wszędzie”.

## Powód

Zmiany innych autorów muszą zostać zapisane bajt w bajt. Usunięcie `w:rsid*` z ich elementów zmieniłoby rewizję zapisaną przez innego autora.

## Konsekwencje

Wartości rsid innych autorów pozostają w pliku. Nie ujawniają niczego o sesjach LexDocx.

## Testy, które to wymuszają

- `F8 editing and exporting preserve foreign revision and comment bytes and allocate ids above package maximum` w `src/hub/hub-service.test.ts` — cudze `w:ins`, `w:del` i `w:comment` zostają bajt w bajt, razem z ich `w:rsid*`; poza tymi elementami oraz w `word/settings.xml` i `word/glossary/document.xml` atrybuty `w:rsid` i element `<w:rsids>` są usuwane.
- `G2 preserves foreign moves and their range markers when editing adjacent text` w `src/hub/hub-service.test.ts` — po edycji sąsiedniego tekstu cudze `w:moveFrom` i `w:moveTo` zostają w kopii roboczej bajt w bajt, w tym `w:rsidDel` i `w:rsidR`. Ten test nie wykonuje eksportu.
- `K6 redline export keeps another author move bytes and strips other rsids` w `src/hub/hub-service.test.ts` — eksport z rejestracją zmian zostawia cudze `w:moveFrom` i `w:moveTo` bajt w bajt, razem z `w:rsidDel` i `w:rsidR`, a poza tymi elementami usuwa `w:rsid`.
- `full-package export scrubs people.xml, commentsExtended, app.xml, customXml, w:rsid*, rounds ONLY Asystent w:date to minute, and passes universal ZIP leak audit` w `src/core/ooxml.test.ts` — ten eksport zawiera rewizję innego autora, ale ta rewizja nie ma atrybutów rsid; `word/document.xml` i `word/settings.xml` nie zawierają `w:rsid`.
