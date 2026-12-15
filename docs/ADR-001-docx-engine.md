# ADR-001: Wybór silnika OOXML `.docx` (Warstwa 2), łatanie w miejscu i architektura Huba

**Status:** Zaakceptowano (v1.1 — po przeglądzie zespołu i uzgodnieniu z Tropem)  
**Aktualizacja 2026-12-14 (D16):** własny silnik `OoxmlEditorAdapter` jako silnik sesji został usunięty; jedynym silnikiem jest `folio` (ADR-003). Moduł `src/core/docx-model.ts` (dawniej `ooxml-engine.ts`) został jako biblioteka OOXML współdzielona z folio, eksportem i porównaniem. Martwe metody modyfikujące adaptera i interfejs `EditorAdapter` zostały usunięte (2026-12-15); `src/core/editor-adapter.ts` zawiera już tylko `getStructuredSnapshot` (odczyt kotwic i zmian).  
**Kontekst:** PRD v2.1 — Faza 0: Bramka Decyzyjna Warstwy 2

## Problem
1. Warstwa 1 (serwer MCP `stdio`, lokalny Hub HTTP/WS, walidator kotwic, audytor prawniczy, pełny scrubber eksportu dla klienta) musi pozostać czystym pakietem MIT/Apache-2.0, całkowicie odizolowanym od silnika renderowania i edycji `.docx` (Warstwa 2) za stabilnym kontraktem `EditorAdapter`.
2. Przebudowywanie całego pliku `.docx` przy zapisie traci oryginalne style, sekcje, `numbering.xml`, motywy i metadane klienta.
3. Klient MCP (np. T3 Code / Codex / Claude Desktop) może pracować w tle bez otwartej karty przeglądarki — stan dokumentu nie może zależeć od obecności aktywnego WebSocketu przeglądarki.

## Analiza opcji Warstwy 2
1. **WordCraft (`storytold/wordcraft` @ `4daed0b5`)** — wymaga lokalnego toolchainu Rust/WASM (`cargo` + `trunk` + `CRAFT_I18N_DIR`) oraz ręcznej weryfikacji pliku `LICENSE` na przypiętym commicie. W v1 pozostaje opcją do przyszłego podpięcia za `EditorAdapter`.
2. **SuperDoc (`@superdoc-dev/superdoc`)** — licencja AGPL-3.0; w przypadku dystrybucji jednym pakietem `npx` granica licencyjna wymagałaby osobnej analizy prawnej.
3. **Własny silnik OOXML z łataniem w miejscu (`OoxmlEditorAdapter` + `src/core/docx-model.ts` (dawniej `ooxml-engine.ts`))** — 100% MIT, zero zewnętrznych zależności sieciowych, pełna kontrola nad:
   - **łataniem w miejscu (in-place OOXML patching):** nietknięte części pakietu ZIP (`styles.xml`, `numbering.xml`, `theme/*`, nagłówki, stopki, tabele) pozostają bajt w bajt identyczne; w `word/document.xml` podmieniane są wyłącznie zmodyfikowane lub nowo wstawione akapity (`dirtyAnchors`),
   - **twardym odrzuceniem edycji wewnątrz cudzej zmiany Track Change** (`nie zastosowano: kotwica wewnątrz zmiany innego autora (...)`),
   - **pełnym czyszczeniem metadanych przy eksporcie `.klient.docx`** (`people.xml`, `commentsExtended/Ids/Extensible.xml`, `docProps/app.xml`, `customXml/*`, usuwanie `w:rsid*` i `<w:rsids>`, zaokrąglanie `w:date` wyłącznie na zmianach Asystenta do minuty eksportu + uniwersalny skan wszystkich części ZIP).

## Decyzja architektoniczna (Hub jako Źródło Prawdy)
1. **Silnik Warstwy 2:** W v1 pozostajemy przy `OoxmlEditorAdapter` za interfejsem `EditorAdapter` z łataniem w miejscu na bazowym archiwum ZIP (`baseZipBytes`).
2. **Praca bez otwartej przeglądarki (headless MCP):** Lokalny Hub (`LexDocxHubService`) przechowuje kanoniczny stan dokumentu po stronie serwera. Klient MCP działa poprawnie zarówno z otwartą kartą przeglądarki (live sync przez WebSocket), jak i całkowicie bez niej — a otwarcie przeglądarki później pobiera aktualny stan z Huba.
3. **Atomowe, weryfikowane checkpointy:** Każdy zapis `.asystent.docx` przebiega w sekwencji `zapis pliku tymczasowego → fsync → odczyt i walidacja strukturalna OOXML → atomowe renameSync`. Uszkodzony zapis nigdy nie nadpisuje poprzedniej działającej kopii roboczej ani pliku oryginalnego.
4. **Dziennik decyzji prawnika:** Każde indywidualne oraz zbiorcze przyjęcie/odrzucenie zmian zapisuje jawny wpis `LawyerDecisionRecord` w `.asystent.session.json` (odpowiednik `dziennik.jsonl` w Tropie).
