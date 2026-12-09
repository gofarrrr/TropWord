# Fikstury testów huba

| Plik | Co to jest | sha256 | Użycie |
| --- | --- | --- | --- |
| `a1-libreoffice.docx` | Syntetyczny plik zapisany przez LibreOffice Writer 26.8.3.1 (macOS, x86_64): 2 akapity numerowane, pogrubienie w środku, przypis dolny, tabulator, „10%”. | `bdd0003db3fa9d5001e2e1f11c972476fd4da152ad5918c37637ef7e370497ad` | `src/hub/inline-fidelity.test.ts` |

Plik jest bajtowo identyczny z `tests/fixtures/edytor/a1-lo.docx`. Dodano go w rundzie Y1 (commit `e53e358`, 2026-12-03). Pełny opis pochodzenia (w tym brak źródłowego dokumentu Flat ODF i skryptu w repozytorium oraz wpis o autorstwie projektu) jest w `tests/fixtures/edytor/OPIS.md`, sekcja „Pochodzenie plików bez pełnego odtworzenia”.
