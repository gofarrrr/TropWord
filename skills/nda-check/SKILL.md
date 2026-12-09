---
name: nda-check
description: Szybki audyt umowy o zachowaniu poufności (NDA) według checklisty prawniczej z użyciem narzędzi MCP LexDocx.
---

# Audyt umowy NDA (NDA Check)

## Checklista i kroki MCP

1. Wywołaj `open_document` (tryb `"review"`) oraz `inspect_document` (`includeTables: true`).
2. Zweryfikuj 6 obowiązkowych punktów NDA:
   - **Zakres Informacji Poufnych**: czy zawiera wyłączenia standardowe (informacje publiczne, niezależnie opracowane, ujawnienie na żądanie sądu/organu).
   - **Okres obowiązywania**: unikaj zobowiązań bezterminowych (ryzyko wypowiedzenia z art. 365(1) k.c.) — proponuj 3–5 lat przez `propose_edit`.
   - **Wzajemność (mutual vs one-way)**: oceń symetrię obowiązków stron.
   - **Kary umowne**: sprawdź proporcjonalność kwoty oraz górny limit; ryzyka zgłoś przez `propose_comment` (`category: "risk"`).
   - **Zwrot/zniszczenie nośników**: w razie braku dodaj klauzulę przez `propose_insert_paragraph`.
   - **Osoby upoważnione**: zweryfikuj tabelę kontaktową i dopuszczalność ujawnienia doradcom prawnym/podatkowym.
3. Uruchom `run_legal_audit` i potwierdź zapis kopii roboczej (`save_working_copy`).
