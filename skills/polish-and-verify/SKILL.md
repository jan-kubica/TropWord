---
name: polish-and-verify
description: Weryfikacja spójności definicji, odesłań §, kontroli przed wysłaniem, typografii polskiej i przygotowanie dokumentu .docx do eksportu dla klienta w TropWord.
---

# Finalizacja i weryfikacja przed eksportem (Polish & Verify)

## Kroki MCP

1. Pobierz aktualny stan dokumentu (`inspect_document`), zwracając uwagę na `stableId` (`pid_…`) oraz ewentualną listę `missingFonts`. Gdy odpowiedź zawiera `lawyerInstructions` albo `lawyerSelection`, odczytaj je i przy wywołaniach `propose_*` / `propose_batch` podaj `instructionIds` — wtedy powiązane zadanie automatycznie przechodzi ze stanu **Otwarte** na **Zaproponowane**.
2. Uruchom pełny audyt deterministyczny (`run_legal_audit` z `checks: ["definitions", "cross_refs", "citations", "pre_send"]`).
3. Dla każdego błędu z audytu (przy 3 lub więcej niezależnych poprawkach użyj **`propose_batch`**):
   - Ujednolić warianty nazw stron (np. `Zleceniodawca` → `Zamawiający`) narzędziem `propose_edit`.
   - Popraw błędne odesłania do nieistniejących `§` lub `Załączników` przez `propose_edit` lub `propose_comment`.
   - Zwróć uwagę prawnika na otwarte flagi `do sprawdzenia` przy cytowaniach przepisów i orzeczeń oraz na ostrzeżenia `pre_send` (puste pola szablonu, znaki emoji, znaki sterujące / o zerowej szerokości). Ukryty tekst (`w:vanish`) nie jest znaleziskiem `run_legal_audit`: program sprawdza go i obsługuje w bramce eksportu (okno **Eksportuj dla klienta** / opcje eksportu).
4. Nałóż polską typografię bezpiecznie:
   - W trybie `review`: użyj wyłącznie `apply_typography` ze `scope: "new_changes_only"`.
   - W trybie `draft` (własny czysty projekt): możesz użyć `scope: "full_clean_no_track_changes"`.
5. Zapisz kopię roboczą (`save_working_copy`) i poinformuj prawnika, że dokument jest gotowy do użycia funkcji **Eksportuj dla klienta** (`.klient.docx`, `.final.docx`, `.final.pdf`) w edytorze.
