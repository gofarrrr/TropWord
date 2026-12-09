# Fikstury regresyjne WordCraft (runda R-WC6)

Wszystkie pliki w tym katalogu są w 100% syntetyczne (zero danych rzeczywistych ani osobowych). Powstały z syntetycznej umowy `tests/fixtures/edytor/umowa-lo.docx`, zapisanej ponownie przez prawdziwe binarium **WordCraft CLI**, aby utrwalić w testach akceptacyjnych dokładne cechy XML produkowane przez WordCraft (m.in. `<Application>WordCraft</Application>`, brak `w14:paraId` w treści głównej, atrybut `w16du:dateUtc` na zmianach śledzonych, `w14:paraId` komentarzy w formacie `10000001`).

- **Program:** `wordcraft-cli 0.20.2` (`storytold/wordcraft`, wydanie `v0.20.2`, 2026-12-07; zweryfikowana suma paczki `wordcraft-cli-0.20.2-macos-universal.zip`: `fe1eb0b997a12a5d21b9c5b1d8f67254ef26345026ca778d6f15b28279368977`).
- **Uruchomienie:** `WORDCRAFT_NO_PREFS=1` (bez odczytu ani zapisu preferencji użytkownika).
- **Data zapisu:** 2026-12-09.
- **Walidacja `wordcraft-cli validate --json`:** oba pliki otrzymały werdykt `Pass`.

| Plik | Zawartość | Źródło i polecenia | sha256 |
| --- | --- | --- | --- |
| `umowa-wc-plain.docx` | Zwykła edycja bez Track Changes: tabela, numeracja, przypis, nagłówek/stopka z polem `PAGE`, polskie znaki, dopisany akapit na końcu (`lastModifiedBy: Radca Testowy`). | `umowa-lo.docx` → `wordcraft-cli run --author "Radca Testowy" --cmd 'caret.docEnd' --cmd 'text.newParagraph' --cmd 'text.insert={"text":"Postanowienie dopisane w WordCraft bez śledzenia zmian."}'` | `6f218e00608632678205c72bdb597f232e50519f5f6f833f1a8fdcb6d26c2e8c` |
| `umowa-wc-track-changes.docx` | Dokument ze zmianą śledzoną (`w:ins` z `w16du:dateUtc`) oraz komentarzem autora `Kontrahent Testowy` dodanymi w WordCraft. | `umowa-lo.docx` → `wordcraft-cli run --author "Kontrahent Testowy" --cmd 'review.trackChanges' --cmd 'caret.end' --cmd 'text.insert={"text":" — dopisek z WordCraft"}' --cmd 'review.newComment={"text":"Komentarz testowy dodany w WordCraft."}'` | `430ff0044540cf560fff984f0a9960b754aae3a5fff78269ae861feb99c67879` |

## Autorstwo i licencja

Pliki pochodne syntetycznej fikstury projektu LexDocx (`tests/fixtures/edytor/umowa-lo.docx`), zawierające wyłącznie dane syntetyczne; podlegają licencji projektu. Binarium `wordcraft-cli` nie jest dołączane do repozytorium.
