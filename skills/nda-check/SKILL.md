---
name: nda-check
description: Szybki audyt umowy o zachowaniu poufności (NDA) według checklisty prawniczej z użyciem narzędzi MCP TropWord.
---

# Audyt umowy NDA (NDA Check)

## Checklista i kroki MCP

1. Wywołaj `open_document` (tryb `"review"`) oraz `inspect_document` (`includeTables: true`). Preferuj stałe identyfikatory akapitów `stableId` (`pid_…`). Gdy odpowiedź zawiera `lawyerInstructions` albo `lawyerSelection`, odczytaj je i przy wywołaniach `propose_*` / `propose_batch` podaj `instructionIds` — wtedy powiązane zadanie automatycznie przechodzi ze stanu **Otwarte** na **Zaproponowane**.
2. Zweryfikuj 6 obowiązkowych punktów NDA (przy 3 lub więcej niezależnych poprawkach/komentarzach połącz je w jedno wywołanie **`propose_batch`**, najwyżej jedna operacja na akapit):
   - **Zakres Informacji Poufnych**: czy zawiera wyłączenia standardowe (informacje publiczne, niezależnie opracowane, ujawnienie na żądanie sądu/organu).
   - **Okres obowiązywania**: unikaj zobowiązań bezterminowych (ryzyko wypowiedzenia z art. 365(1) k.c.) — proponuj 3–5 lat przez `propose_edit`.
   - **Wzajemność (mutual vs one-way)**: oceń symetrię obowiązków stron.
   - **Kary umowne**: sprawdź proporcjonalność kwoty oraz górny limit; ryzyka zgłoś przez `propose_comment` (`category: "risk"`).
   - **Zwrot/zniszczenie nośników**: w razie braku dodaj klauzulę przez `propose_insert_paragraph`.
   - **Osoby upoważnione**: zweryfikuj tabelę kontaktową i dopuszczalność ujawnienia doradcom prawnym/podatkowym.
3. Uruchom `run_legal_audit` i potwierdź zapis kopii roboczej (`save_working_copy`).
