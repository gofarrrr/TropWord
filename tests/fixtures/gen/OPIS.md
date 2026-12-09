# Fikstury FX-6 [GEN] (zamrożone, R5)

Struktury rzadkie, których edytor nie zapisuje albo zapisuje rzadko (`docs/SPECYFIKACJA.md` §4, FX-6): zmiany bez autora, sprzeczni autorzy, zmiany zagnieżdżone na 2–3 poziomach, niesparowane przeniesienia, powtórzone `w:id`, tożsamość „Asystent” w `people.xml`, `docProps` i `customXml`. Dane wyłącznie syntetyczne.

Pliki powstają z generatora `cases.ts` (`npx tsx tests/fixtures/gen/build.ts`), ale w repozytorium są zamrożone jako pliki, żeby testy czytały te same bajty na każdej maszynie. Generator jest deterministyczny (stałe daty wpisów ZIP, stała kompresja), a test `tests/acceptance/r5-fx6-frozen.test.ts` sprawdza, że generator daje dokładnie te same bajty i że każda suma poniżej zgadza się z plikiem. Zmiana przypadku wymaga ponownego uruchomienia `build.ts` i wpisania nowych sum tutaj.

Pliki nie pochodzą z edytora, więc nie są oznaczone [EDYTOR]; nie dowodzą niczego o Wordzie ani LibreOffice. Każdy ma `[Content_Types].xml`, `_rels/.rels` i, gdy są części dodatkowe, `word/_rels/document.xml.rels` (pomocnik `tests/helpers/valid-package.ts`), żeby folio mogło je otworzyć.

| Plik | Co zawiera | SHA-256 |
|---|---|---|
| `fx6-authorless-revisions.docx` | Revisions with no w:author: insertion, deletion, format change, paragraph property change (a revision with no author is another author). | `fa9de2bd463eed054a7268716b486361d504bb27bff973a67b9fe9740bed425e` |
| `fx6-conflicting-authors.docx` | One revision and one comment that carry two different author attributes (w:author and w15:author): no single author. | `7f2088674d8b0843595128a29c324d3c5eb44891eea2bf3213a278716cff0cc6` |
| `fx6-nested-revisions.docx` | Nested revisions of two and three levels: a foreign deletion in an assistant insertion; assistant, Piotr and Anna one inside the other; a foreign insertion in an assistant paragraph property change. | `b50b170b889cba3bbf773f0b059d82ef791388c136d9d54b3581031389034a68` |
| `fx6-unpaired-move.docx` | A foreign w:moveFrom without its w:moveTo, and a w:moveTo without its source (Word writes them as a pair). | `81f8a4026fc0a4282be68a52fdf2ccf52b7a0c2a8dcc6b2f93e7b6699d99d26e` |
| `fx6-revisions-without-id.docx` | Nested revisions that have no w:id (the attribute is required in OOXML and Word always writes it): two foreign deletions in two assistant insertions, one authorless insertion with no id. | `6c516c2e1c762318ace9570fbcfb526255cf9cdd45a0dea68d337c0e57192e91` |
| `fx6-namespaced-author.docx` | A foreign format change whose author is written only as w15:author, next to text that the assistant edits (Word writes w:author; the guard must still see the author). | `63c84c59804d6e8b0ac2cc9d9569ccd40bc85c950bcb2c769ccd0fc36586e643` |
| `fx6-repeated-ids.docx` | The same w:id on revisions of different authors in the body, in a header and in a nested position. | `b4bae4e3bce2c55df16f381c30d12e6740a4d7e6d4ed8a04d044ef6762367b3a` |
| `fx6-assistant-identity-parts.docx` | The assistant identity (Asystent) in people.xml (a userId equal to it), docProps/app.xml and customXml, with the same words in the body text. | `1992c5e1da5a922c3ed4c84a292541ddcd0b18126034c8dce6fbbeedb73846c8` |
| `fx6-header-footer-changes.docx` | Foreign revisions in a header and a footer, one nested in an assistant insertion. | `b5186f5c11b7b6a0de40133b4c83f85f6ef3bff1e8eea09980fce8b5ab4b8eeb` |
| `fx6-table-structure.docx` | Structural revisions of a table: authorless table, row and cell property changes, a foreign cell insertion and a foreign grid change. | `29ba653de62ff74e587ae592911b8830c70323d461242c702e7dfd5353e56db3` |
| `fx6-foreign-comments.docx` | Foreign comments: one with an author and a range, one with initials only (no author), one inside an assistant insertion. | `3d5233d07177cbd8b698da2007617078e0f872d62d5e9e35b75344a678576ac5` |
| `fx6-content-controls.docx` | A content control with an unpaired w:customXmlInsRangeStart and a foreign insertion inside a content control. | `28c5c04edb75239b56d8c9f10dd8f606c8d3c728f03e7b6216401a4b4c5b3c5a` |
| `fx6-format-change-beside-edit.docx` | A foreign format change and a foreign deletion beside plain text that the assistant edits: the edit must leave both foreign elements as they are. | `6b6e79a73ca21dc6a40c63efd9ce92cd41f597da5efee7273ca078896d340ce2` |
| `fx6-mixed-own-and-foreign.docx` | Own (assistant, lawyer) and foreign insertions and deletions interleaved in one paragraph, with a bookmark, a field and a hyperlink. | `7ced4f3d06332191568c3e71311c0e941995b168626655d690b835d662b479ae` |
