# TropWord — Lokalny edytor `.docx` ze śledzeniem zmian i serwerem MCP dla prawników

[![License: Apache-2.0](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](LICENSE)

Lokalne, w 100% offline narzędzie open-source (dawna nazwa robocza: *LexDocx*) łączące serwer **MCP (`stdio`)**, wspólny **lokalny Hub HTTP + WebSocket** (obsługa wielu wątków Claude Desktop, Codex, Claude Code i T3 Code bez konfliktu portów) oraz przeglądarkowy edytor `.docx` z natywnym śledzeniem zmian (**Track Changes**), komentarzami, porównywaniem wersji, deterministycznym audytem prawniczym i bezpiecznym eksportem dla klienta.

## Najważniejsze cechy
- **Zero kluczy API i zero zapytań do internetu:** lokalne fonty (`@stll/folio-fonts`, `@fontsource/source-serif-4`), lokalne moduły WebAssembly, zero telemetrii, zero wbudowanego czatu AI.
- **Oryginał 100% read-only:** plik klienta (`X.docx`) nigdy nie jest nadpisywany; automatyczne zapisy trafiają wyłącznie do `X.asystent.docx` + `X.asystent.session.json`.
- **Ochrona zmian drugiej strony i wykrywanie edycji z zewnątrz:** zmiany śledzone i komentarze innych autorów są chronione przed przypadkową modyfikacją, a pasywny strażnik pliku na dysku wykrywa równoległe edycje w Wordzie, WordCraft lub LibreOffice.
- **Porównywanie wersji i podgląd `.redline.docx`:** wbudowane porównywanie dwóch wersji dokumentu (`.redline.docx`) oraz bezpieczny podgląd pliku porównania tylko do odczytu w oknie programu.
- **Deterministyczny audyt prawniczy (bez AI):** definicje Wielką Literą, odesłania wewnętrzne (`§`, `Załącznik`), detektor cytowań prawnych (`do sprawdzenia`), polskie kontrole przed wysłaniem (puste placeholdery, role stron, hiperłącza, ukryty tekst) oraz bezpieczna polska typografia.
- **Bezpieczny eksport dla klienta:** wersja ze śledzonymi zmianami (`X.klient.docx`) z pełnym przemapowaniem autora `Asystent` → nazwisko prawnika we wszystkich częściach OOXML (przy zachowaniu autorów drugiej strony), wersja czysta (`X.final.docx`) oraz eksport do PDF (`X.final.pdf`, z ostrzeżeniem o czcionkach).

**Dokumentacja dla prawnika:**
- Procedura pracy (co robić, gdy klient przysyła dokument): **[docs/procedura-pracy.md](docs/procedura-pracy.md)**
- Instrukcja obsługi (mapa ekranu, przyciski, filtry, skróty i komunikaty): **[docs/instrukcja-obslugi.md](docs/instrukcja-obslugi.md)**

## Szybki start (Node.js 24+)
```bash
git clone https://github.com/gofarrrr/tropword.git
cd tropword
npm ci
npm run build          # buduje interfejs do dist/ (jednorazowo i po zmianach w kodzie)
npm start -- --workspace "/sciezka/do/spraw" --author "r.pr. Jan Kowalski"
```
Hub nasłuchuje wyłącznie na `127.0.0.1`, wypisuje **jednorazowy adres** `http://127.0.0.1:<port>/#token=…` i otwiera go w przeglądarce (`--no-open` wyłącza otwieranie). Adres działa raz i przez 10 minut; strona wymienia go na ciasteczko sesji, więc przeładowanie karty działa bez niego. Nowy adres wypisze `tropword --print-url` (lub zachowany alias `lex-docx-mcp --print-url`).

Hub serwuje wyłącznie zbudowany interfejs z `dist/` pakietu. Pliki z katalogu spraw, pliki sesji i token nie są dostępne przez HTTP. Token leży w `~/.lex-docx-mcp/hub-<port>.json` (prawa `0600`, katalog `0700`; zmiana: `LEX_HUB_STATE_DIR`) i znika po zamknięciu huba.

Tryb deweloperski (Vite, tylko do pracy nad kodem): `npm run dev -- --workspace "/sciezka/do/spraw"`.

Hub nie dopisuje do katalogu spraw plików przykładowych; zapisuje tylko wgrane przez użytkownika dokumenty i pliki pochodne (`.asystent.docx`, `.asystent.session.json`, `.klient.docx`, `.final.docx`, `.final.pdf`, `.redline.docx`). Trzy syntetyczne umowy próbne trafiają do **pustego** katalogu wyłącznie z jawnym `--demo` (albo `LEX_DEMO=1`).

## Serwer MCP (`stdio`)
Serwer działa uruchomiony z **dowolnego katalogu**, sam odnajduje działający hub (pliki `hub-<port>.json`) albo — gdy podano `--workspace` — uruchamia go przy pierwszym wywołaniu narzędzia. Wiele wątków na jednym porcie dzieli jeden hub (bez `EADDRINUSE`).

| Argument | Znaczenie |
|---|---|
| `--workspace <katalog>` | katalog spraw; hub na wskazanym porcie z innym katalogiem jest odrzucany z komunikatem |
| `--port <n>` | port huba (bez tego: dowolny wolny; istniejący hub dobierany po katalogu) |
| `--author <nazwa>` | nazwa prawnika dla nowego huba |
| `--no-open` | nie otwiera przeglądarki |
| `--print-url` | wypisuje świeży jednorazowy adres przeglądarki działającego huba i kończy |

Polecenie: `node /sciezka/do/tropword/bin/lex-docx-mcp.mjs …` (po `npm link` w katalogu projektu dostępne są polecenia `tropword …` oraz zgodny wstecznie alias `lex-docx-mcp …`).

## Konfiguracja klientów AI

### Claude Desktop (`claude_desktop_config.json`)
```json
{
  "mcpServers": {
    "tropword": {
      "command": "node",
      "args": ["/sciezka/do/tropword/bin/lex-docx-mcp.mjs", "--workspace", "/sciezka/do/spraw", "--port", "43123", "--author", "r.pr. Jan Kowalski"]
    }
  }
}
```

### Codex (`~/.codex/config.toml`)
```toml
[mcp_servers.tropword]
command = "node"
args = ["/sciezka/do/tropword/bin/lex-docx-mcp.mjs", "--workspace", "/sciezka/do/spraw", "--port", "43123", "--no-open", "--author", "r.pr. Jan Kowalski"]
```

### T3 Code (wiele wątków jednocześnie)
Wszystkie wątki podpinają się do jednego huba przez plik tokenu `0600` w `~/.lex-docx-mcp/` bez błędu `EADDRINUSE`:
```bash
node /sciezka/do/tropword/bin/lex-docx-mcp.mjs --workspace "/sciezka/do/spraw" --port 43123 --no-open --author "r.pr. Jan Kowalski"
```

## Silnik i okno
Domyślnie hub używa silnika **folio** i okna **folio** (`@stll/folio-core`, `@stll/folio-react`). Starszy silnik i starsze okno pozostają dostępne za flagą w środowisku huba: `LEXDOCX_ENGINE=ooxml` oraz `LEXDOCX_UI=sheet`. Hub podaje oba wybory w odpowiedzi na `/api/auth/exchange` i `/api/auth/bootstrap` (pola `engine` i `ui`).

Testy: `npm test` uruchamia cały zestaw na domyślnych wartościach (`folio`); testy akceptacyjne i losowe lecą na obu silnikach (`LEXDOCX_ACCEPTANCE_ENGINES=ooxml,folio` jest wartością domyślną). `npm run test:ooxml` uruchamia cały zestaw na starszym silniku.

## Przenośne skille MCP (`/skills`)
- `skills/review-contract/SKILL.md`
- `skills/nda-check/SKILL.md`
- `skills/polish-and-verify/SKILL.md`

## Licencja
Projekt **TropWord** jest udostępniany na licencji **[Apache License 2.0](LICENSE)** (zobacz także [NOTICE](NOTICE) oraz [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)). Dokumenty `.docx` tworzone i edytowane przez użytkowników pozostają w pełni ich własnością i nie podlegają licencji oprogramowania.

---

## English Summary

**TropWord** (formerly developed under the working name *LexDocx*) is a local, 100% offline open-source `.docx` workbench for lawyers combining a Model Context Protocol (**MCP**, `stdio`) server, a shared local **HTTP + WebSocket Hub** (loopback-only), and a browser editor with native Word **Track Changes**, comments, version comparison, deterministic legal checks, and safe client export.

### Architecture & Guarantees
- **Offline, no API keys:** Runs locally with bundled fonts (`@stll/folio-fonts`, `@fontsource/source-serif-4`, local subsets in `src/fonts/`) and WebAssembly modules (`@stll/folio-core`, `@stll/docx-core`, `docxodus`). No built-in AI chat, no telemetry, no outbound network requests.
- **Read-only originals:** Input `X.docx` files are never modified in place. Working checkpoints and decision logs are written atomically beside the original (`X.asystent.docx`, `X.asystent.session.json`), alongside client exports (`X.klient.docx` redline with assistant identity remapped to the lawyer's name, `X.final.docx` clean copy, `X.final.pdf` PDF export) and version-comparison output (`X.redline.docx` with in-app read-only preview).
- **Compatible with MS Word, WordCraft & LibreOffice:** Preserves third-party tracked changes and comments byte-for-byte unless explicitly decided by the lawyer, and passively detects external disk edits with safe recovery options.
- **Loopback-only Hub & multi-client MCP:** The Hub binds only to `127.0.0.1` (or `::1`), uses a one-time launch URL (`/#token=…`) exchanged for an `HttpOnly` session cookie plus `X-LexDocx-Token` on mutations, and stores its discovery file (`hub-<port>.json`, mode `0600`) in `~/.lex-docx-mcp/`. Multiple MCP clients (Claude Desktop, Codex, Claude Code, T3 Code) share one Hub without `EADDRINUSE` conflicts.
- **Editor engine:** Uses the **folio** engine and window by default (`@stll/folio-core`, `@stll/folio-react`), with the legacy `ooxml` engine / `sheet` UI selectable via `LEXDOCX_ENGINE=ooxml` and `LEXDOCX_UI=sheet`.
- **8 MCP tools:** `open_document`, `inspect_document`, `propose_edit`, `propose_insert_paragraph`, `propose_comment`, `run_legal_audit`, `apply_typography`, and `save_working_copy`.

### Quick Start (Node.js 24+)
```bash
git clone https://github.com/gofarrrr/tropword.git
cd tropword
npm ci
npm run build
npm start -- --workspace "/path/to/cases" --author "Lawyer Name"
```
To run the MCP `stdio` server from any directory:
```bash
node /path/to/tropword/bin/lex-docx-mcp.mjs --workspace "/path/to/cases" --port 43123 --no-open --author "Lawyer Name"
```
Run checks: `npm run lint`, `npm test` (full suite also uses `xmllint` and LibreOffice `soffice`), `npm run test:fuzz`, `npm run test:e2e` (Playwright Chromium).

### License & Project Documentation
- [LICENSE](LICENSE) & [NOTICE](NOTICE) — Apache License, Version 2.0
- [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md) — third-party dependency, WebAssembly, fixture, and font notices
- [CONTRIBUTING.md](CONTRIBUTING.md) — development setup, testing, and contribution rules (Polish with English summary)
- [SECURITY.md](SECURITY.md) — local-only threat model and private vulnerability reporting
- [docs/SPECYFIKACJA.md](docs/SPECYFIKACJA.md) — full technical specification (Polish)
