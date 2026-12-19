---
name: review-contract
description: Przegląd projektu umowy .docx pod kątem ryzyk prawnych i biznesowych za pomocą narzędzi MCP TropWord.
---

# Przegląd umowy (Review Contract)

## Procedura pracy (wyłącznie narzędzia MCP — niezależne od klienta)

1. Otwórz wskazany dokument w trybie recenzji (`open_document` z `mode: "review"`).
2. Pobierz strukturę dokumentu wraz z tabelami (`inspect_document` z `includeTables: true`). Zapisz `docRevision` oraz stałe identyfikatory akapitów `stableId` (`pid_…`). Gdy odpowiedź zawiera `lawyerInstructions` albo `lawyerSelection`, odczytaj je i przy wywołaniach `propose_*` / `propose_batch` podaj `instructionIds` — wtedy powiązane zadanie automatycznie przechodzi ze stanu **Otwarte** na **Zaproponowane**.
3. Przeanalizuj kluczowe obszary ryzyka:
   - Definicje i spójność oznaczeń Stron (np. Zamawiający vs Zleceniodawca).
   - Harmonogram i wynagrodzenie w tabelach (`stableId` lub `tbl_X.r_Y.c_Z.p_W`).
   - Przeniesienie praw autorskich i pola eksploatacji.
   - Kary umowne, górny limit odpowiedzialności (cap) i siła wyższa.
   - Odesłania wewnętrzne (§, ust., Załączniki).
4. Wprowadzaj wyłącznie konkretne, uzasadnione propozycje (preferuj `stableId` zamiast kotwic pozycyjnych `p_NNN`, a przy **3 lub więcej niezależnych zmianach** użyj jednego atomowego wywołania **`propose_batch`**):
   - Modyfikacje istniejącego tekstu: `propose_edit` (podaj `anchorId` / `stableId`, dokładny `oldText`, `newText`, `reason` oraz `legalBasis`). Nigdy nie dziel akapitu znakiem nowej linii w `propose_edit` i nie wstawiaj emoji.
   - Nowe klauzule (np. Siła Wyższa): `propose_insert_paragraph` po właściwym `afterAnchorId` (`stableId`).
   - Uwagi wymagające decyzji biznesowej lub wyjaśnienia: `propose_comment` (kategoria `risk` lub `question`, jednoznaczny cytat `quote`).
   - W jednej partii `propose_batch` wykonuj najwyżej jedną operację na ten sam akapit lub wątek komentarza.
5. Po zakończeniu serii zmian uruchom deterministyczny audyt (`run_legal_audit`) i zgłoś prawnikowi wykryte błędy definicji, odesłań `§`, uwagi przed wysłaniem (`pre_send`) oraz cytowania oznaczone jako `do sprawdzenia`.
6. Zapisz stan roboczy (`save_working_copy`).
