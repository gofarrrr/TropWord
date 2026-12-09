---
name: polish-and-verify
description: Weryfikacja spójności definicji, odesłań §, typografii polskiej i przygotowanie dokumentu .docx do eksportu dla klienta.
---

# Finalizacja i weryfikacja przed eksportem (Polish & Verify)

## Kroki MCP

1. Pobierz aktualny stan dokumentu (`inspect_document`).
2. Uruchom pełny audyt deterministyczny (`run_legal_audit` z `checks: ["definitions", "cross_refs", "citations"]`).
3. Dla każdego błędu z audytu:
   - Ujednolić warianty nazw stron (np. `Zleceniodawca` → `Zamawiający`) narzędziem `propose_edit`.
   - Popraw błędne odesłania do nieistniejących `§` lub `Załączników` przez `propose_edit` lub `propose_comment`.
   - Zwróć uwagę prawnika na wszystkie otwarte flagi `do sprawdzenia` przy cytowaniach przepisów i orzeczeń.
4. Nałóż polską typografię bezpiecznie:
   - W trybie `review`: użyj wyłącznie `apply_typography` ze `scope: "new_changes_only"`.
   - W trybie `draft` (własny czysty projekt): możesz użyć `scope: "full_clean_no_track_changes"`.
5. Zapisz kopię roboczą (`save_working_copy`) i poinformuj prawnika, że dokument jest gotowy do użycia funkcji **Eksportuj dla klienta** w edytorze.
