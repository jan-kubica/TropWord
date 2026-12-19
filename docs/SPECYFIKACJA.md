# LexDocx — specyfikacja przenośna (niezależna od silnika)

> **Specyfikacja bazowa / historyczna z 2026-12-03.** Ten dokument opisuje pierwotny kontrakt **8 narzędzi MCP** i stan sprzed eksportu PDF. Nie jest bieżącą pełną specyfikacją TropWord. Aktualny kontrakt ma **9 narzędzi** (addytywne `propose_batch`), stałe identyfikatory akapitów `stableId` (`pid_…`), opcjonalne `instructionIds`, plik `X.final.pdf`, prywatną kolejkę **Zadania dla Asystenta** oraz flagę `--bind-t3`. Bieżący opis programu i kontraktu: [README.md](../README.md), [docs/instrukcja-obslugi.md](instrukcja-obslugi.md), [docs/procedura-pracy.md](procedura-pracy.md) oraz [AGENTS.md](../AGENTS.md).

Wersja 1.0, 2026-12-03. Stan odniesienia: repozytorium LexDocx, gałąź `main` @ `cca2e15`. Runda Y (naprawa A1) leży poza `main`, w worktree `t3-46d47242…` (commity `e53e358` „Reproduce”, `71f991d` poprawka), i nie jest jeszcze scalona.

**Do czego służy ten dokument.** (a) Miara do oceny gotowych podstaw open source (SuperDoc, eigenpal docx-editor, safe-docx, WordCraft i inne). (b) Brief dla modelu, który buduje edytor od nowa na wybranej podstawie (sekcja 7 jest gotowa do wklejenia). Opisuje, CO system ma robić i JAK to sprawdzić. Nie opisuje obecnej implementacji, poza miejscami oznaczonymi „stan obecny”.

**Konwencja odnośników.** `plik:linia` oznacza plik w repozytorium projektu w punkcie odniesienia specyfikacji, chyba że podano inaczej. Historyczne notatki audytowe i robocze są zarchiwizowane poza publicznym repozytorium.

**Priorytety.** MUSI = warunek przyjęcia. POWINNO = odstępstwo wymaga pisemnej zgody właściciela. MOŻE = dodatek.

---

## Zasady właściciela (obowiązują każdego budowniczego i recenzenta)

| ID | Zasada |
|---|---|
| Z1 | **Dane wyłącznie syntetyczne albo publiczne** (np. wzory z BIP). Żadnych prawdziwych umów w repozytorium, w fiksturach, w promptach ani u delegatów (inne modele, usługi zewnętrzne). Test na prywatnych plikach wolno wykonać tylko lokalnie, za zgodą właściciela, a do repozytorium trafiają wyłącznie liczby (`docs/review/meldunek-przegladu.md:113-121`). |
| Z2 | **Zdanie widoczne dla prawnika mówi dokładnie, co kod sprawdził.** Każda liczba ma jednostkę („liczba zmian: 3”, „2 pliki”, „360 ms”). Dla każdego takiego zdania istnieje test, który pada, gdy zdanie jest fałszywe (np. panel sukcesu twierdzi „0 komentarzy”, a plik ma komentarz). Wzór: `src/hub/ui-x.test.ts:104-121`, `:122`. |
| Z3 | **Skan wycieków przy eksporcie zgłasza tylko to, czego nie było w oryginale.** Wyjątek: atrybut tożsamości (`author`, `initials`, `userId` i ich warianty z przestrzenią nazw) równy asystentowi po złożeniu (wielkość liter, odstępy, znaki niewidoczne, encje) blokuje zawsze, także gdy był w oryginale. Ta blokada jest pokazana z góry na ekranie eksportu, zanim prawnik kliknie (`docs/review/meldunek-przegladu.md:132`, `docs/review/runda-v-uwagi.md:33-43`). |
| Z4 | **Kod buduje jedna rodzina modeli, recenzuje inna.** Recenzent pisze sondy (testy, które mają złamać kod), nie tylko czyta. |
| Z5 | **Test-first.** Każda poprawka to para commitów: „Reproduce” (nowy test pada, wszystkie stare przechodzą) i poprawka (wszystko przechodzi). Każdy commit osobno przechodzi kompilację typów; stan po każdym commicie da się odtworzyć (`docs/review/meldunek-przegladu.md:57`, `docs/review/uwagi-historia-poprawki-2.md`). |
| Z6 | **Merge, push i usuwanie (gałęzi, plików, worktree) tylko za zgodą właściciela.** |

---

## 0. Streszczenie i słownik

### 0.1. Streszczenie

LexDocx to lokalny, działający bez internetu edytor plików `.docx` dla polskich prawników. Prawnik pracuje w przeglądarce, a agent AI (Claude Desktop, Codex, Claude Code, T3 Code) pracuje na tym samym dokumencie przez serwer MCP (`stdio`). Agent nie zmienia tekstu wprost: proponuje zmiany jako natywne śledzone zmiany Worda i komentarze autora „Asystent”; prawnik je przyjmuje lub odrzuca, a każda decyzja trafia do dziennika. Zmiany i komentarze innych autorów (druga strona) są nietykalne bajt w bajt, dopóki prawnik nie podejmie o nich decyzji. Oryginał nigdy nie jest zapisywany; praca trafia do kopii roboczej obok niego. Na końcu powstają dwa pliki: wersja ze śledzonymi zmianami dla drugiej strony (autor „Asystent” zamieniony na nazwisko prawnika, bez śladów AI w metadanych) i wersja czysta do podpisu. System dzieli folder sprawy, pole `verification` i nazwy narzędzi MCP z systemem research prawnego Trop; ten styk jest nienaruszalny (sekcja 1). Najważniejsza lekcja dotychczasowych rund: wierność treści (przypisy, tabulatory, formatowanie fragmentów) musi być sprawdzana na plikach zapisanych prawdziwym edytorem, nie tylko na XML z własnego generatora (AUDYT A1, „Dług testowy”).

### 0.2. Słownik

| Pojęcie | Znaczenie |
|---|---|
| Asystent | Stała nazwa autora wszystkich zmian i komentarzy zgłaszanych przez MCP (`src/hub/hub-service.ts:1386`). Agent nie może jej zmienić. |
| Prawnik | Użytkownik; nazwisko z konfiguracji (`--author`). Autor ręcznych edycji i decyzji. |
| Śledzona zmiana | Natywna rewizja Worda: `w:ins`, `w:del`, `w:moveFrom`/`w:moveTo`, `w:rPrChange`, `w:pPrChange`, `w:sectPrChange`, `w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`, `w:tblPrExChange`, `w:tblGridChange`, `w:numberingChange`, `w:cellIns`/`w:cellDel`, zakresy `w:customXml*Range*`. |
| Cudza zmiana | Zmiana lub komentarz autora innego niż Asystent i prawnik, także **bez zapisanego autora** i ze **sprzecznymi atrybutami autora** (`src/hub/foreign-o.test.ts:38`, `src/hub/foreign-r.test.ts:68`). |
| Własna zmiana | Zmiana Asystenta albo skonfigurowanego prawnika. |
| Zmiana zagnieżdżona | Zmiana wewnątrz innej zmiany (np. cudze `w:del` w `w:ins` Asystenta, cudze `w:ins` w `w:pPrChange` Asystenta). |
| Strażnik (cudzego XML) | Kontrola, że operacja nie zmieniła bajtów cudzych zmian i komentarzy; w razie naruszenia odmowa bez zapisu. |
| Kotwica | Stabilny identyfikator akapitu (`p_001`) lub akapitu w komórce tabeli (`tbl_0.r_1.c_2.p_0`) używany przez MCP. |
| `docRevision` | Licznik wersji dokumentu, rośnie przy każdej zatwierdzonej mutacji. |
| Folder sprawy | Katalog z `X.docx` i plikami pochodnymi (sekcja 1.1). |
| Oryginał | `X.docx` — plik wejściowy; tylko do odczytu. |
| Kopia robocza | `X.asystent.docx` — punkt kontrolny pracy. |
| Plik sesji | `X.asystent.session.json` — metadane propozycji, dziennik decyzji, log narzędzi. |
| Dziennik decyzji | Lista `decisions[]` w pliku sesji; odpowiednik `dziennik.jsonl` w Tropie (`docs/ADR-001-docx-engine.md:23`, `src/core/types.ts:364-375`). |
| Eksport klienta (ze zmianami) | `X.klient.docx` — śledzone zmiany i komentarze zostają, Asystent → nazwisko prawnika. W interfejsie: „Wersja ze śledzonymi zmianami (dla drugiej strony)” (`docs/review/runda-x-uwagi.md:15`). |
| Eksport czysty | `X.final.docx` — zmiany własne przyjęte, brak śledzonych zmian i komentarzy. |
| Skan wycieków | Kontrola pakietu wynikowego przed zapisem: tożsamość asystenta, identyfikatory modeli, ścieżki, `docId`. |
| Lista blokad | Zdania wyliczone przed eksportem, dla których przycisk danego eksportu jest wyłączony (`clientExportBlockers`, `cleanExportBlockers`, `src/core/types.ts:263-266`). |
| Flaga „do sprawdzenia” | Oznaczenie propozycji z powołaniem prawnym, którego nie zweryfikowano (reguła w 1.2). |
| Hub | Lokalny proces HTTP + WebSocket, jedno źródło prawdy o stanie dokumentu; obsługuje wiele klientów MCP. |
| Fikstura z edytora | Plik `.docx` zapisany przez Microsoft Word lub LibreOffice Writer, nie przez generator testowy. |

---

## 1. Kontrakt z Trop — NIENARUSZALNY

Zmiany w tej sekcji wolno wprowadzać wyłącznie **addytywnie** (nowe pola opcjonalne, nowe wartości dopisane do odczytu), za zgodą właściciela i po uzgodnieniu z Tropem. Nazwy plików, nazwy narzędzi, nazwy i znaczenie istniejących pól oraz wartości pozostają bez zmian (`docs/review/runda-x-uwagi.md:12`, `:15`; AUDYT „Część 3”, kolumna „Ryzyko dla Trop”).

### 1.1. Folder sprawy i nazwy plików

`X` = nazwa pliku oryginału bez rozszerzenia `.docx`. Wszystkie pliki pochodne leżą **w tym samym katalogu co `X.docx`** (`src/hub/hub-service.ts:325-330`, `deriveSidecarPath`). Przykład z testu: `Umowa_z_uwagami.docx` → `Umowa_z_uwagami.final.docx`, `Umowa_z_uwagami.klient.docx` (`src/hub/ui-x.test.ts:389-402`).

| Plik | Kto pisze | Semantyka | Stan obecny |
|---|---|---|---|
| `X.docx` | nikt (tylko użytkownik / Trop) | Oryginał. System **nigdy** go nie zapisuje, nie zmienia nazwy, nie usuwa. Przy otwarciu liczy SHA-256; eksport podaje, czy oryginał jest nietknięty. | SHA przy otwarciu `src/hub/hub-service.ts:488`, kontrola przy eksporcie `:1345-1346`. **Naruszenie:** wgranie pliku o tej samej nazwie nadpisuje oryginał (`:381`, AUDYT A4). |
| `X.asystent.docx` | edytor | Kopia robocza: pełny stan dokumentu (śledzone zmiany, komentarze). Zapis atomowy: plik tymczasowy → fsync → odczyt i walidacja XML → rename. Uszkodzony zapis nie nadpisuje poprzedniej kopii. Przy ponownym otwarciu `X.docx` ładowana jest kopia robocza. | `src/hub/hub-service.ts:924-1019`, `:476`, `:480-481`. **Brak:** kontroli, czy oryginał zmienił się od utworzenia kopii (AUDYT A4). |
| `X.asystent.session.json` | edytor | Plik sesji: metadane propozycji, dziennik decyzji, log narzędzi. Zapis atomowy. Uszkodzony plik → odmowa wznowienia, bez kasowania dziennika. | Kształt `src/hub/hub-service.ts:64-105`, zapis `:665-791`, kontrola `:151-167`. |
| `X.klient.docx` | edytor (eksport) | Wersja ze śledzonymi zmianami dla drugiej strony. Nadpisywana przy każdym eksporcie tego trybu. | `src/hub/hub-service.ts:1306-1310`, zapis `:1343`. |
| `X.final.docx` | edytor (eksport) | Wersja czysta do podpisu. Nadpisywana przy każdym eksporcie tego trybu. | j.w. |

Reguły dodatkowe:

- Listy oryginałów w folderze nie zawierają plików z przyrostkami `.asystent.docx`, `.klient.docx`, `.final.docx` (`src/hub/hub-service.ts:343-347`). Specyfikacja dodaje: plik z takim przyrostkiem **nie może** zostać otwarty jako oryginał (stan obecny tworzy `X.klient.asystent.docx`, AUDYT A26).
- Archiwa, wersje pośrednie, PDF itp. dostają nazwy **spoza** powyższych pięciu wzorców; wymagają uzgodnienia z Tropem (AUDYT „Część 3”: eksport PDF, historia wersji).

#### Kształt pliku `X.asystent.session.json` (stan przy `cca2e15`)

```ts
{
  docId: string;              // sha1(realpath oryginału).slice(0,12)  — src/hub/hub-service.ts:475
  fileName: string;           // "X.docx"
  originalSha256: string;     // SHA-256 oryginału przy otwarciu
  docRevision: number;
  mode: "review" | "draft";
  savedAt: string;            // ISO 8601 UTC
  changeReasons: Record<string, {
    reason: string; legalBasis: string[]; needsVerification: boolean;
    detectedCitations: string[]; verifications?: CitationVerification[] }>;
  commentMeta: Record<string, {
    quote: string; category: "risk" | "question" | "drafting"; legalBasis: string[];
    needsVerification: boolean; detectedCitations: string[];
    verifications?: CitationVerification[]; resolved?: boolean;
    replies?: Record<string, { legalBasis: string[]; needsVerification: boolean;
                               detectedCitations: string[]; verifications?: CitationVerification[] }> }>;
  decisions: LawyerDecisionRecord[];   // dziennik decyzji
  log: SessionLogEntry[];              // log narzędzi, najnowszy pierwszy (R4g B6: bez limitu, nic nie jest ucinane)
  internalComments?: Array<{ commentId: string; durableId?: string }>;  // R4g B5 (pole dodane, opcjonalne): własne komentarze prawnika oznaczone jako wewnętrzne; klucz = id komentarza w pakiecie (`c_<w:id>`) i, gdy pakiet ma, trwałe id; znacznik jest tylko tutaj, nie w docx
}
```

**R4g, zmiany addytywne kontraktu (nic nie usunięto, żadna wartość `action` nie doszła):**
- `decisions[].context?: "clean_export"` — opcjonalne; ma je każdy wpis zapisany przez eksport czysty (decyzja o zmianach „do sprawdzenia” przyjętych na potwierdzenie, `action: "accept"`, i wpis zbiorczy poniżej). Wpis zwykłej decyzji go nie ma. Stare pola (`id, timestamp, decidedBy, action, targetAuthor, count, changeIds`) bez zmian.
- Eksport czysty zapisuje po jednym wpisie `action: "accept_all_by_author"` na autora dla zwykłych zmian (bez flagi „do sprawdzenia”), które przyjął: `count` i `changeIds` tych zmian, `context: "clean_export"`. Eksport ze zmianami niczego nie rozstrzyga i nie zapisuje wpisu.
- `internalComments` (wyżej); `SessionLogEntry.tool` może mieć wartości `delete_comment_thread` i `mark_comment_internal` (pole `tool` jest tekstem; czytelnicy nieznający wartości ją pomijają).
- Odpowiedź `open_document` i snapshot okna mogą mieć pole `namespaceWarning` (zdanie, którym eksport odmawia pliku z nietypowymi prefiksami przestrzeni nazw); odpowiedź `inspect_document` może mieć `hiddenText` (`places`, `locations`, `message`, `fingerprint`). Pola są dodawane tylko, gdy jest o czym mówić.
- Opcje eksportu (HTTP i hub): `includeAssistantCommentIds` (które wątki komentarzy Asystenta jadą do drugiej strony; wyklucza `assistantComments`), `hiddenText: {action: "remove"|"keep", fingerprint}`. Wynik eksportu może mieć `otherCommentsExcluded` i `hiddenText: {action, places}`. Trasy HTTP: `POST /api/documents/:docId/comments/:commentId/delete-thread` (ciało `{confirm: true}`) i `POST …/comments/:commentId/internal` (ciało `{internal: boolean}`).

**R4h, zmiany addytywne kontraktu (nic nie usunięto, żadna wartość `action` nie doszła, nazwy narzędzi i plików bez zmian):**
- Plik sesji ma opcjonalne `commentIdentities?: Array<{ id: string; wid: string; author: string; textHash: string; durableId?: string; paraIds?: string[] }>` — trwała tożsamość komentarza w hubie (`id` = `cm_…`, `wid` = ostatni znany `w:id`), uzgadniana przy każdym zapisie po trwałym id z pakietu, potem po `w14:paraId` (unikalnym w pakiecie, poniżej 0x80000000) z tym samym autorem, potem po `w:id` z autorem i treścią, potem po autorze i treści; zapisywana tylko, gdy są znaczniki wewnętrzne. `internalComments[].commentId` przechowuje `id` tożsamości (w interfejsie `stableId`); stare pliki (z `c_<w:id>`) są czytane tak jak dotąd.
- W komentarzach z `inspect_document` i snapshotu: `stableId` (wątku i odpowiedzi) oraz `fingerprint` (SHA-256 autora, treści i odpowiedzi wątku). Opcja eksportu `includeAssistantCommentFingerprints: { [stableId]: fingerprint }` obowiązkowa razem z `includeAssistantCommentIds`; wątek zmieniony od chwili, gdy prawnik go widział, albo nieznany odcisk → odmowa zdaniem. Komentarz oznaczony jako wewnętrzny, którego po zapisie nie da się odnaleźć, blokuje eksport ze zmianami zdaniem (nie jest wysyłany).
- `inspect_document` ma opcjonalne `storyAnchors: Array<{ anchorId, partName, kind: "header"|"footer"|"footnote"|"endnote", locationLabel, visibleText }>` — akapity nagłówków, stopek i przypisów z nazwą części, tylko do odczytu; `anchors` (treść główna) bez zmian. `propose_edit`, `propose_insert_paragraph` i `propose_comment` na takiej kotwicy zwracają `{status:"rejected", reason:"nie zastosowano: …"}` z nazwą części.
- `hiddenText` w snapshocie ma dodatkowo `previews: string[]` (początek tekstu ukrytego z miejscem); wynik eksportu `hiddenText` ma dodatkowo `remaining` (liczba miejsc z ukrytym tekstem w pliku wynikowym, sprawdzona ponownie).
- Wpisy zbiorcze `accept_all_by_author` z `context: "clean_export"` obejmują też zmiany formatowania (`w:rPrChange`, `w:pPrChange`, `w:sectPrChange`, `w:tblPrChange` i pokrewne) prawnika i Asystenta przyjęte przez eksport czysty; ich `changeIds` mają postać `fmt:<część>:<element>:<w:id>`.
- **R4j:** tożsamość komentarza to jego `w14:paraId` (unikalny w pakiecie, poniżej 0x80000000); `commentIdentities[].paraIds` jest jedynym kluczem rozpoznawania (pozostałe pola informacyjne). Silnik folio nadaje takie identyfikatory przy otwarciu, silnik ooxml ich nie zapisuje, więc oznaczanie komentarzy jako wewnętrznych i wybór wątków do wysłania są tam odrzucane zdaniem. Snapshot i `inspect_document` mają opcjonalne `lostInternalMarks: Array<{ stableId, preview }>` (znaczniki wewnętrzne bez komentarza w pliku; `setCommentInternal(docId, stableId, false)` je zdejmuje).

Źródło: `src/hub/hub-service.ts:64-105`, `:776-787`. Klucze `changeReasons`/`commentMeta` są dziś zapisywane potrójnie (`<id>`, `c_<ooxmlId>`, `<kotwica>:<autor>`, `src/hub/hub-service.ts:771-773`); klucze pozycyjne są źródłem błędu A16 — nowy silnik **nie** jest związany tą konwencją kluczy, jest związany nazwami pól najwyższego poziomu i kształtem `decisions[]`.

```ts
interface LawyerDecisionRecord {            // src/core/types.ts:367-375
  id: string;                               // "dec_<base36 czas>_<4 znaki>"
  timestamp: string;                        // ISO 8601 UTC
  decidedBy: string;                        // skonfigurowane nazwisko prawnika
  action: "accept" | "reject" | "accept_all_by_author" | "reject_all_by_author";
  targetAuthor: string;                     // autor zmian; przy zbiorczym bez autora: "Wszyscy autorzy"
  count: number;                            // liczba rozstrzygniętych zmian
  changeIds: string[];                      // każda rozstrzygnięta zmiana, także powiązane
  context?: "clean_export";                 // R4g D7 (pole dodane, opcjonalne): wpis zapisał eksport czysty; brak przy zwykłej decyzji
}
interface SessionLogEntry {                 // src/core/types.ts:377-390
  id: string; timestamp: string; tool: string; status: "applied" | "rejected";
  anchorId?: string; summary: string; reason?: string; legalBasis?: string[];
  needsVerification?: boolean; detectedCitations?: string[];
  verifications?: CitationVerification[]; decision?: LawyerDecisionRecord;
}
```

Semantyka dziennika: jedna decyzja pojedyncza = jeden wpis z wszystkimi powiązanymi `changeIds` (np. para przeniesienia) (`src/hub/hub-service.ts:1106-1119`); decyzja zbiorcza = jeden wpis (`:1192-1199`, test `src/server/server.test.ts:133`). Decyzja zablokowana przez strażnika nie tworzy wpisu. Stan obecny: `log` jest ucinany do 100 wpisów (`src/hub/hub-service.ts:430`); `decisions` nie jest ucinany. Eksport czysty, który przyjmuje zmiany Asystenta, **nie** tworzy dziś wpisu (AUDYT A10) — patrz DEC-04.

### 1.2. Pole `verification` (`CitationVerification`)

Kształt dokładny (`src/core/types.ts:21-78`; schemat wejścia MCP `src/mcp/stdio-server.ts:91-122`):

```ts
interface CitationVerification {
  citation: {
    kind: "ruling" | "act" | "eu" | "interpretation";
    text: string;
    normalized?: Record<string, string>;
  };
  checks: Array<
    | { check: "register";
        registry: "SAOS" | "ELI" | "SN" | "CBOSA" | "EUR-Lex" | "EUREKA" | "TK";
        status: "found" | "not_found" | "mismatch" | "not_checkable" | "not_checked";
        reason?: string; url?: string; checked_at?: string }
    | { check: "quotation";
        status: "checked_found" | "not_found" | "not_checked";
        source_url?: string; source_sha256?: string }
    | { check: "in_force";
        status: "in_force" | "repealed" | "unknown";
        as_of?: string }
  >;
  words: string;                                  // zdanie weryfikatora, pokazywane dosłownie
  verifier?: { name: string; version: string };
}
```

Reguły (wszystkie MUSI):

1. **Skąd.** Wypełnia weryfikator po stronie Trop / agenta i przekazuje w parametrze `verifications` narzędzi `propose_edit`, `propose_insert_paragraph`, `propose_comment` (`src/mcp/stdio-server.ts:138`, `:157`, `:177`). Edytor dla każdego cytowania wykrytego sam tworzy wpis z `checks: []` i `words: ""` (`src/core/legal-audit.ts:38-51`). Wpis z zewnątrz łączy się z wykrytym po kluczu: tekst z odstępami złożonymi do jednej spacji, bez wielkości liter (`src/core/legal-audit.ts:84-86`); twarda spacja jest równoważna zwykłej (`src/core/anchor-validator.test.ts:217`, `src/core/legal-audit.test.ts:360`).
2. **Pusta lista `checks` = nic nie sprawdzono** (nie ma statusu „unverified”) (`src/core/legal-audit.ts:38-40`).
3. **Reguła flagi (zdanie dosłowne, musi być w opisie narzędzia MCP):** „Flaga „do sprawdzenia” znika tylko wtedy, gdy lista checks ma długość większą od 0 i każde sprawdzenie ma stan dodatni swojego rodzaju: register → found, quotation → checked_found, in_force → in_force. Inny stan, brak stanu albo nieznany rodzaj zostawia flagę. Pole words jest pokazywane dosłownie.” (`src/core/legal-audit.ts:66-67`, implementacja `:69-88`, testy `src/core/legal-audit.test.ts:119`, `:226`, `:289`).
4. **Aliasy wsteczne.** Wejście przyjmuje `checked-found` i `not-found` (myślniki) i zapisuje je w postaci kanonicznej z podkreśleniem (`src/core/legal-audit.ts:53-64`, `src/mcp/stdio-server.ts:102`, `:109`); stare pliki sesji są migrowane przy odczycie (`src/hub/hub-service.test.ts:329`).
5. **Wyświetlanie.** Puste `checks`: „do sprawdzenia: nic nie sprawdzono”, a pod spodem dosłowne `words`, jeśli niepuste. Niepuste `checks` i niepuste `words`: dosłowne `words`. Inaczej: zestawienie stanów (`src/core/legal-audit.ts:94-108`). Odpowiedzi MCP zawierające `verifications` dostają pole `verificationDisplay: string[]` (`src/hub/hub-service.ts:1387-1389`).
6. **Flagi nigdy nie trafiają jako tekst do `.docx`** (PRD:123).

### 1.3. Narzędzia MCP

Serwer `stdio`, nazwa `lex-docx-mcp` (`src/mcp/stdio-server.ts:59-62`). Dokładnie 8 narzędzi; nazwy nienaruszalne. Każda odpowiedź to jeden blok `text` z JSON (`src/mcp/stdio-server.ts:73`). Błąd transportu lub huba (HTTP ≠ 2xx) → `{ "status": "rejected", "reason": "<zdanie>" }` (`src/mcp/stdio-server.ts:48-55`). Odmowa walidacji → `{ "status": "rejected", "reason": "nie zastosowano: <powód>" }`. Nieznane narzędzie → `reason: 'nie zastosowano: nieznane narzędzie MCP "<nazwa>"'` (`src/hub/hub-service.ts:1707-1710`). Brak dokumentu → `nie zastosowano: brak otwartego dokumentu o docId="…". Najpierw wywołaj open_document.` (`:1423-1429`).

| Narzędzie | Parametry (wejście) | Odpowiedź (sukces) | Źródło |
|---|---|---|---|
| `open_document` | `filePath: string` (względna lub bezwzględna, wewnątrz `--workspace`); `mode?: "review" \| "draft"` | `{ docId, fileName, docRevision, mode, restoredFromCheckpoint: boolean, anchorCount, trackedChangesCount, commentsCount }` | `src/mcp/stdio-server.ts:64-75`; `src/hub/hub-service.ts:1401-1420` |
| `inspect_document` | `docId?: string` (domyślnie aktywny); `sectionFilter?: string` (podciąg tekstu, etykiety lub kotwicy, bez wielkości liter); `includeTables?: boolean` (domyślnie `true`) | `{ docId, fileName, docRevision, mode, anchors: SnapshotAnchor[], clientExportBlockers: string[], cleanExportBlockers: string[], trackedChanges: (TrackedChangeSummary & { verificationDisplay })[], comments: (CommentThread & { verificationDisplay?, replies[...] })[] }` | `src/mcp/stdio-server.ts:77-89`; `src/hub/hub-service.ts:1431-1472`; typy `src/core/types.ts:195-270` |
| `propose_edit` | `docId`, `anchorId`, `oldText`, `newText` (`""` = usunięcie; znak nowej linii zabroniony), `occurrence?: int ≥ 1`, `prefix?`, `suffix?`, `reason` (wymagane), `legalBasis?: string[]`, `verifications?: CitationVerification[]`; `author` — **obecność pola = odmowa** | `ApplyResult`: `{ status: "applied", changeId, relatedChangeIds?, anchorId, docRevision, needsVerification, detectedCitations, verifications, verificationDisplay }` | `src/mcp/stdio-server.ts:124-144`; `src/hub/hub-service.ts:1380-1385`, `:1475-1528`; `src/core/types.ts:351-362` |
| `propose_insert_paragraph` | `docId`, `afterAnchorId`, `text` (jedna linia, niepusty), `style?: "Normal" \| "Heading1" \| "Heading2" \| "ListParagraph"`, `reason`, `legalBasis?`, `verifications?`; `author` → odmowa | `ApplyResult` jw. (`anchorId` nowego akapitu) | `src/mcp/stdio-server.ts:146-163`; `src/hub/hub-service.ts:1530-1580` |
| `propose_comment` | `docId`, `anchorId`, `quote` (dosłowny cytat w kotwicy), `body` (niepusty), `replyToCommentId?`, `category?: "risk" \| "question" \| "drafting"`, `legalBasis?`, `verifications?`; `author` → odmowa | `ApplyResult` z `commentId` | `src/mcp/stdio-server.ts:165-183`; `src/hub/hub-service.ts:1582-1635` |
| `run_legal_audit` | `docId`, `checks?: ("definitions" \| "cross_refs" \| "citations")[]` (pusta/nieznane → wszystkie) | `LegalAuditReport`: `{ docId, docRevision, generatedAt, checksRun, crossRefSummary: { totalReferencesFound, checkedReferences, brokenReferences, uncheckedReferences, uncheckedAutoNumberedCount, summarySentence }, summary: { total, definitions, crossRefs, citations, openVerificationFlags }, findings: LegalAuditFinding[] }` | `src/mcp/stdio-server.ts:185-196`; `src/hub/hub-service.ts:1637-1653`; `src/core/types.ts:392-430` |
| `apply_typography` | `docId`, `scope: "new_changes_only" \| "full_clean_no_track_changes"` | `{ status: "applied" \| "rejected", reason?, updatedSegments: number, docRevision }`; `full_clean_no_track_changes` w trybie `review` → `rejected` | `src/mcp/stdio-server.ts:198-209`; `src/core/legal-audit.ts:885-904`; `src/hub/hub-service.ts:1655-1686` |
| `save_working_copy` | `docId` | `{ workingFileName, workingPath, sessionPath, savedAt, docRevision, verified: true }`; naruszenie strażnika → `{ status: "rejected", reason }` | `src/mcp/stdio-server.ts:211-221`; `src/hub/hub-service.ts:932-939`, `:1688-1705` |

Kształty pomocnicze (stan obecny, `src/core/types.ts`):

- `SnapshotAnchor` (`:245-256`): `{ anchorId, kind: "paragraph" | "table_cell", style, locationLabel, visibleText, hasTrackedChanges, hasAutoNumbering?, tableId?, rowIndex?, colIndex? }`.
- `TrackedChangeSummary` (`:195-214`): `{ changeId, anchorId, locationLabel, partName?, resolutionMessage?, unsupportedActions?: ("accept"|"reject")[], canAcceptOnCleanExport?, kind: "edit" | "insert_paragraph" | "delete", author, date, oldText, newText, reason, legalBasis, needsVerification, detectedCitations, verifications }`.
- Zdania odmowy walidatora kotwic (wszystkie zaczynają się od „nie zastosowano:”): `src/core/anchor-validator.ts:102-449`.

Wymagania kontraktowe (MUSI): nazwy narzędzi i parametrów bez zmian; nowe parametry tylko opcjonalne (np. `offset`/`limit` w `inspect_document`, `expectedDocRevision` w mutacjach — AUDYT opt. 2, A16); pola odpowiedzi tylko dopisywane; autor propozycji MCP zawsze „Asystent”, nadawany przez serwer.

Poza kontraktem Trop (wolno zmieniać): API HTTP przeglądarki (`server.ts:203-397`), kształt `doc:state`, układ interfejsu.

---

## 2. Wymagania funkcjonalne

Format: **ID — priorytet — wymaganie.** *Sprawdzenie:* test z sekcji 4 lub lekcja z sekcji 3.

### 2.1. Dokument i wierność OOXML (DOC)

- **DOC-01 — MUSI — Oryginał nietknięty.** Żadna operacja (otwarcie, edycja, zapis, eksport, reset, wgranie pliku) nie zmienia bajtów `X.docx`. *Sprawdzenie:* T-01, L-A4.
- **DOC-02 — MUSI — Zapis bez edycji jest bajtowo neutralny.** Otwarcie i zapis kopii roboczej bez zmian daje 0 zmienionych części ZIP (dopuszczalna tylko różnica kontenera ZIP, nie treści części) (`src/core/ooxml.test.ts:88`; `docs/review/meldunek-przegladu.md:117`). *Sprawdzenie:* T-02.
- **DOC-03 — MUSI — Edycja zmienia tylko dotknięty akapit.** Części pakietu i akapity nietknięte pozostają bajt w bajt. *Sprawdzenie:* T-02.
- **DOC-04 — MUSI — Propozycja + odrzucenie = oryginał.** Dla dowolnego akapitu, który system zgodził się edytować: propozycja, a potem odrzucenie (także po ponownym otwarciu kopii roboczej) daje akapit kanonicznie równy oryginałowi: ta sama kolejność elementów nietekstowych (`w:footnoteReference`, `w:endnoteReference`, `w:tab`, `w:br` w tym łamanie strony, `w:drawing`, `w:sym`, `w:noBreakHyphen`, `m:oMath`, zakładki, pola, hiperłącza, zakresy komentarzy) i ten sam tekst z tym samym `w:rPr` w każdym fragmencie. Równoważność kanoniczna dopuszcza wyłącznie podział przebiegu na sąsiednie przebiegi o identycznych właściwościach (RUNDA-Y:7). *Sprawdzenie:* T-03, L-A1.
- **DOC-05 — MUSI — Propozycja + przyjęcie zachowuje wszystko poza zmienionym tekstem.** Nowy tekst dziedziczy format fragmentu, w którym zaczyna się zakres (RUNDA-Y:3). *Sprawdzenie:* T-03.
- **DOC-06 — MUSI — Komentarz nie zmienia przebiegów.** Dodanie komentarza zmienia tylko znaczniki zakresu komentarza i `comments.xml` (AUDYT A1, sonda `fmt2.ts`). *Sprawdzenie:* T-04.
- **DOC-07 — MUSI — Strażnik stratności.** Jeśli silnik nie umie odtworzyć akapitu bez straty, odmawia operacji zdaniem nazywającym element (np. „zakres edycji obejmuje w:footnoteReference”) i nie zapisuje niczego. Zakres przecinający chroniony element jest odrzucany; zakres kończący się przy nim — dozwolony (RUNDA-Y:5; worktree `src/hub/inline-fidelity.test.ts:146`, `:175`). *Sprawdzenie:* T-05.
- **DOC-08 — MUSI — Kotwice.** Każdy akapit treści głównej, akapit w komórce tabeli (także w kontrolce treści w komórce) ma deterministyczną kotwicę; pola tekstowe nie są kotwicami (`src/core/ooxml.test.ts:189`, `src/hub/hub-service.test.ts:724`, `:1728`). *Sprawdzenie:* T-06.
- **DOC-09 — POWINNO — Kotwice stabilne między sesjami.** Kotwica i metadane propozycji (flaga, uzasadnienie) nie przenoszą się na inną zmianę po restarcie (AUDYT A16). *Sprawdzenie:* T-17.
- **DOC-10 — MUSI — Identyfikatory zmian niezależne od przesunięć bajtowych.** Identyfikator zmiany nie zmienia się po edycji wcześniejszego tekstu (`src/hub/foreign-u.test.ts:132-191`). *Sprawdzenie:* L-U2.
- **DOC-11 — MUSI — Nowe identyfikatory `w:id` powyżej maksimum pakietu;** cudze `w:id` bez zmian (`src/hub/hub-service.test.ts:282`).
- **DOC-12 — MUSI — Pliki z edytora otwierają się, zapisują i eksportują:** nagłówki, stopki, przypisy, `mc:AlternateContent` w komórkach, numeracja automatyczna, pola PAGE (`src/hub/hub-service.test.ts:2300`). *Sprawdzenie:* T-02, T-20.
- **DOC-13 — MUSI — Wynik otwiera się w Microsoft Word bez komunikatu o naprawie i w LibreOffice bez błędu** (PRD:38, PRD:189). *Sprawdzenie:* T-20 (ręcznie, lista `docs/review/word-lista.md`).
- **DOC-14 — POWINNO — Ping-pong.** Plik eksportu zapisany w Wordzie bez zmian otwiera się ponownie w edytorze z tymi samymi zmianami i komentarzami (`docs/review/word-lista.md:19`). *Sprawdzenie:* T-21.
- **DOC-15 — POWINNO — Wstawiony akapit dziedziczy styl, numerację i wcięcia sąsiada;** styl podany nazwą (`Heading1`) jest mapowany na identyfikator stylu w szablonie (polski Word: np. `Nagwek1`) (AUDYT A14). *Sprawdzenie:* T-07.
- **DOC-16 — POWINNO — Treść niewidoczna dziś jest widoczna dla AI i audytu:** tabele zagnieżdżone, przypisy, nagłówki, stopki w `inspect_document` (AUDYT A15). *Sprawdzenie:* T-06.
- **DOC-17 — MUSI — Wykrycie nowej wersji oryginału.** Przy otwarciu SHA-256 oryginału jest porównywane z `originalSha256` w pliku sesji; przy różnicy system nie ładuje cicho starej kopii, tylko pyta (nowa wersja / zachowaj kopię roboczą jako archiwum pod nazwą spoza 1.1) (AUDYT A4). *Sprawdzenie:* T-16.
- **DOC-18 — MUSI — Kopia robocza zmieniona poza edytorem** (np. poprawka w Wordzie do `X.asystent.docx`) nie jest cicho nadpisywana; dwa huby na jednym folderze nie gubią sobie zmian (blokada lub kontrola mtime/sha) (AUDYT A13). *Sprawdzenie:* T-16.
- **DOC-19 — MOŻE — Główna część pakietu o nazwie innej niż `word/document.xml`** (odczyt przez relacje) (AUDYT A32).

### 2.2. Propozycje asystenta (PROP)

- **PROP-01 — MUSI — Każda propozycja MCP to natywna śledzona zmiana lub komentarz autora „Asystent”.** Pole `author` w wywołaniu MCP → odmowa (`src/hub/hub-service.test.ts:97`). *Sprawdzenie:* T-08, L-F2.
- **PROP-02 — MUSI — Dopasowanie `oldText` na znormalizowanym tekście akapitu** (sklejone przebiegi, bez znaczników technicznych). *Sprawdzenie:* T-08.
- **PROP-03 — MUSI — Niejednoznaczność.** Wielokrotne wystąpienie bez `occurrence`/`prefix`/`suffix` → odmowa „niejednoznaczne dopasowanie (znaleziono N wystąpień)” z poprawną odmianą liczebnika (`src/core/anchor-validator.test.ts:35`). *Sprawdzenie:* T-08.
- **PROP-04 — MUSI — Nieaktualna kotwica.** Gdy prawnik zmienił fragment, propozycja jest odrzucana, edycja prawnika zostaje (`src/core/anchor-validator.test.ts:100`). *Sprawdzenie:* T-09.
- **PROP-05 — MUSI — `newText: ""` usuwa fragment jako śledzone usunięcie; znak nowej linii → odmowa** (`src/core/anchor-validator.test.ts:71`).
- **PROP-06 — MUSI — `reason` wymagane;** zapisywane w pliku sesji, **nigdy** w `.docx` (AUDYT A24: „Uzasadnienia nie wyciekają”).
- **PROP-07 — MUSI — Mutacje jednego dokumentu wykonywane szeregowo (FIFO);** każda waliduje kotwicę na stanie po poprzedniej (`src/hub/hub-service.ts:392-397`; PRD:79).
- **PROP-08 — POWINNO — Warunek wersji:** opcjonalny parametr `expectedDocRevision`; niezgodność → odmowa (AUDYT A16, opt. 2).
- **PROP-09 — MUSI — Znaki niedozwolone w XML 1.0** (np. U+0001, samotny surogat) → odmowa walidatora; błąd zapisu przywraca stan sprzed operacji, kolejne poprawne operacje działają (AUDYT A6). *Sprawdzenie:* T-10.
- **PROP-10 — MUSI — Twarda spacja w dokumencie dopasowuje się do zwykłej spacji w `oldText`** (i odwrotnie), bez zmiany zapisanych bajtów (AUDYT A23; analogicznie cytowania `src/core/anchor-validator.test.ts:217`). *Sprawdzenie:* T-08.
- **PROP-11 — MUSI — Agent nie może sam przełączyć trybu na `draft` ani zastosować typografii do całego dokumentu bez śledzenia;** zmiana trybu tylko decyzją prawnika w interfejsie (AUDYT A20). *Sprawdzenie:* T-11.
- **PROP-12 — MUSI — Wykrywanie cytowań prawnych w propozycjach** (art., ustawy, sygnatury SN/NSA/TK/SA/SO, KIO, C-xxx/yy, rozporządzenia UE, Dz.U., interpretacje) → flaga „do sprawdzenia” (PRD:123; braki AUDYT A21). *Sprawdzenie:* T-12.
- **PROP-13 — MUSI — Akcje testowe/diagnostyczne nie zapisują do prawdziwego dokumentu** (AUDYT A22).
- **PROP-14 — POWINNO — Wyszukaj i zamień ze śledzeniem** (AUDYT „Część 3”).

### 2.3. Cudze zmiany i strażnik (OBC)

- **OBC-01 — MUSI — Bajty cudzych zmian i komentarzy (z ich `w:rsid*`, `w:date`, `w:id`) są niezmienne** w kopii roboczej i w obu eksportach, dopóki prawnik o nich nie zdecyduje (`src/hub/hub-service.test.ts:282`, ADR-002). *Sprawdzenie:* T-13.
- **OBC-02 — MUSI — Edycja przecinająca lub wewnątrz cudzej zmiany (także cudzego usunięcia i przeniesienia) → odmowa** bez zmiany bajtów kopii roboczej (`src/core/anchor-validator.test.ts:153`, `src/hub/hub-service.test.ts:256`). *Sprawdzenie:* T-13.
- **OBC-03 — MUSI — Zmiana bez zapisanego autora i zmiana ze sprzecznymi atrybutami autora są traktowane jak cudze** i nie mają przycisków decyzji, gdy decyzja jest niemożliwa (`src/hub/foreign-o.test.ts:38`, `src/hub/foreign-r.test.ts:68`). Brak autora ≠ autor dosłownie nazwany „Nieznany” (`src/hub/foreign-q.test.ts:99`, `:316`).
- **OBC-04 — MUSI — Autor odczytywany także z atrybutów z przestrzenią nazw** (`w15:author` itp.); porównanie nazw z normalizacją Unicode (NFC), odstępów, wielkości liter i znaków niewidocznych (`src/core/author-name.ts:7-14`, `src/hub/foreign-p.test.ts:254`, `:296`).
- **OBC-05 — MUSI — Strażnik działa we wszystkich częściach pakietu** (treść, nagłówki, stopki, przypisy, komentarze, glosariusz, `customXml/`, `docProps/`) (`src/hub/foreign-o.test.ts:125`). Naruszenie → odmowa zapisu, stan sprzed operacji.
- **OBC-06 — MUSI — Cudze zmiany w nagłówkach, stopkach i przypisach są widoczne i rozstrzygalne pojedynczo i zbiorczo** (`src/hub/hub-service.test.ts:423`).
- **OBC-07 — MUSI — Przeniesienie (`moveFrom`+`moveTo`) rozstrzygane jako jedna decyzja;** niesparowane → blokada z miejscem (`src/hub/hub-service.test.ts:479`, `src/hub/foreign-s.test.ts:125`).
- **OBC-08 — MUSI — Zmiana zagnieżdżona:** rozstrzygnięcie zewnętrznej zostawia wewnętrzną bajt w bajt; gdy decyzja bezpośrednia jest niemożliwa, interfejs wyjaśnia dlaczego, nazywając prawdziwych autorów obu zmian, i nie pokazuje niedostępnych przycisków (`src/hub/foreign-o.test.ts:175`, `src/hub/foreign-w.test.ts:59`, `src/hub/foreign-v.test.ts:186`).
- **OBC-09 — MUSI — Pola Worda (PAGE, REF), hiperłącza, zakładki, kontrolki treści, znaczniki pisowni zachowane przy edycji sąsiedniego tekstu;** edycja wewnątrz wstawki zawierającej pole lub link → odmowa (`src/hub/hub-service.test.ts:843`, `:1513`).
- **OBC-10 — MUSI — Kontrolki treści: bezpieczny podzbiór.** Edytor wykonuje tylko przyjęcie wstawionej kontrolki; usunięcie, przeniesienie i odrzucenie kontrolki wymagają Worda i blokują eksport czysty ze zdaniem wyjaśniającym (`docs/review/meldunek-przegladu.md:131`, `src/hub/hub-service.test.ts:2134`).
- **OBC-11 — MUSI — Każda zmiana, której edytor nie umie rozstrzygnąć, jest wyliczona przed eksportem czystym** (z miejscem i powodem), a nie dopiero po kliknięciu (`src/hub/foreign-o.test.ts:270`, `src/hub/foreign-v.test.ts:91`).

### 2.4. Komentarze i wątki (KOM)

- **KOM-01 — MUSI — Komentarz kotwiczony na dosłownym cytacie;** cytat nieobecny → odmowa (`src/core/anchor-validator.ts:449`).
- **KOM-02 — MUSI — Odpowiedź to natywny wątek Worda** (`commentsExtended.xml`, `w15:paraIdParent`), z `commentReference`; nigdy znacznik tekstowy w treści komentarza (stan obecny `[reply:N]`, AUDYT A9). *Sprawdzenie:* T-14.
- **KOM-03 — MUSI — Istniejące wątki Worda czytane jako wątki** (odpowiedzi pod rodzicem). *Sprawdzenie:* T-14.
- **KOM-04 — POWINNO — Stan „rozwiązany” zapisany w pliku `.docx`** (`w15:done="1"`), nie tylko w pliku sesji (AUDYT A9).
- **KOM-05 — POWINNO — Wybór komentarzy do eksportu ze zmianami** (wewnętrzne / dla drugiej strony); domyślnie komentarze Asystenta są oznaczone jako wewnętrzne i ekran eksportu podaje ich liczbę (AUDYT A24). *Sprawdzenie:* T-15.
- **KOM-06 — MOŻE — Edycja i usuwanie własnych komentarzy.**

### 2.5. Decyzje prawnika i dziennik (DEC)

- **DEC-01 — MUSI — Przyjęcie/odrzucenie pojedyncze i zbiorcze per autor;** każda udana decyzja = jeden wpis `LawyerDecisionRecord` (1.1). *Sprawdzenie:* T-18.
- **DEC-02 — MUSI — Komunikat decyzji zbiorczej podaje „Liczba przyjętych zmian: X z N”** oraz liczbę i miejsca nierozstrzygniętych (`src/hub/hub-service.ts:1182-1190`).
- **DEC-03 — MUSI — Przyjęcie zbiorcze nie przyjmuje niczego, gdy któraś z wybranych zmian ma otwartą flagę „do sprawdzenia”;** komunikat podaje liczbę takich zmian. Odrzucenie zbiorcze działa (`docs/review/runda-x-uwagi.md:14`, `src/hub/ui-x.test.ts:221`).
- **DEC-04 — MUSI — Eksport czysty nie przyjmuje po cichu zmian z otwartą flagą** — wymaga jawnego potwierdzenia przekazanego do huba (nie tylko pola wyboru w oknie) i zapisuje w dzienniku wpis „przyjęto przy eksporcie: N” (AUDYT A10). Nowy rodzaj `action` dopisywany addytywnie (uzgodnić z Trop). *Sprawdzenie:* T-19.
- **DEC-05 — MUSI — Nieznana akcja decyzji → błąd 400**, nigdy domyślne przyjęcie (AUDYT A19).
- **DEC-06 — MUSI — Uszkodzony plik sesji lub kopia robocza → odmowa wznowienia z polskim komunikatem;** dziennik nie jest kasowany, SHA obu plików bez zmian (`src/hub/hub-service.test.ts:381`).
- **DEC-07 — MUSI — „Przywróć oryginał” wymaga potwierdzenia i nie kasuje kopii przed sprawdzeniem, że oryginał jest czytelny** (`src/hub/hub-service.test.ts:752`; AUDYT A28).
- **DEC-08 — POWINNO — Dziennik nie jest ucinany;** jeśli log jest ucinany, licznik ucięć jest zapisany (stan: 100 wpisów, `src/hub/hub-service.ts:430`).
- **DEC-09 — POWINNO — Ręczna edycja prawnika w trybie `review` jest śledzona pod jego nazwiskiem;** dwie odległe poprawki to dwie zmiany, nie jedno duże skreślenie (`src/server/server.test.ts:263`; AUDYT A23).
- **DEC-10 — MOŻE — Cofnij/ponów i historia wersji kopii roboczej** (nazwy archiwów spoza 1.1).

### 2.6. Eksport klienta i czysty; skan wycieków (EKS, WYC)

- **EKS-01 — MUSI — Dwa tryby, dokładne wartości `redline` i `clean`;** każda inna wartość → odmowa (`src/hub/hub-service.test.ts:139`).
- **EKS-02 — MUSI — Eksport ze zmianami zamienia autora „Asystent” na nazwisko prawnika we wszystkich częściach pakietu** (`document.xml`, nagłówki, stopki, przypisy, `comments*.xml`, `people.xml`, glosariusz, `docProps/core.xml`, `app.xml`, `custom.xml`, `customXml/`), także `w:initials` i `w15:userId`; zmiany i komentarze innych autorów bez zmian (`src/core/ooxml.test.ts:40`, `src/hub/hub-service.test.ts:180`).
- **EKS-03 — MUSI — Daty zmian Asystenta = czas eksportu obcięty do pełnej minuty (UTC);** daty cudzych zmian bez zmian (`src/core/docx-model.ts` (dawniej `ooxml-engine.ts`); `docs/review/runda-x-uwagi.md:15`). Interfejs mówi „obcina sekundy”, nie „zaokrągla”.
- **EKS-04 — MUSI — `w:rsid*` i `<w:rsids>` usunięte wszędzie poza wnętrzem elementów innych autorów** (ADR-002, `docs/ADR-002-rsid.md:7-9`).
- **EKS-05 — MUSI — Nazwa eksportu nie może być „Asystent” ani jej odmianą** (wielkość liter, odstępy, miękki łącznik, znaki niewidoczne) ani nazwiskiem innego autora dokumentu (`src/core/author-name.ts:17-22`, `src/hub/hub-service.ts:1257-1269`, `src/hub/foreign-u.test.ts:287`, `src/hub/foreign-o.test.ts:380`).
- **EKS-06 — MUSI — Eksport czysty:** przyjmuje zmiany Asystenta i prawnika, usuwa wszystkie komentarze (z odpowiedziami i rozwiązanymi) we wszystkich częściach, nie zostawia żadnej śledzonej zmiany (także w przypisach) (`src/core/ooxml.test.ts:72`, `:229`).
- **EKS-07 — MUSI — Eksport czysty zablokowany, gdy zostaje otwarta cudza zmiana lub zmiana nierozstrzygalna;** komunikat podaje liczbę zmian, autorów i miejsca poza treścią główną (`src/hub/hub-service.ts:1271-1304`). Podanie nazwiska drugiej strony jako nazwy eksportu nie omija blokady (`src/hub/hub-service.test.ts:124`).
- **EKS-08 — MUSI — Listy blokad obu eksportów są liczone tą samą analizą co sam eksport:** przycisk aktywny ⇔ eksport się uda. Żaden przypadek „przycisk aktywny, odmowa po kliknięciu” (`docs/review/runda-u-triage.md:3`, `src/hub/foreign-v.test.ts:485`). Listy są dostępne po odświeżeniu strony i w `inspect_document` (`src/hub/foreign-t.test.ts:72`). *Sprawdzenie:* T-22.
- **EKS-09 — MUSI — Plik wynikowy jest zapisywany dopiero po pozytywnym skanie, walidacji XML i kontroli strażnika;** odmowa → plik nie powstaje (`src/hub/hub-service.ts:1331-1343`; test O2 wg `docs/review/runda-u-triage.md:31`).
- **EKS-10 — MUSI — Pobranie eksportu działa dla nazw z polskimi znakami, dla dokumentów w podfolderach i nigdy nie oddaje pliku innej sprawy;** nagłówek `filename*=UTF-8''…`, identyfikacja po `docId` i trybie (AUDYT A3). *Sprawdzenie:* T-23.
- **EKS-11 — MUSI — Raport eksportu mówi tylko to, co eksport zapisał** (zamiana autora i data tylko, gdy wystąpiły; „plik nie zawiera zmian ani komentarzy” na podstawie zawartości gotowego pliku) (`src/hub/ui-x.test.ts:104-159`; AUDYT A30).
- **EKS-12 — MUSI — Ostrzeżenie o otwartych flagach podaje liczbę miejsc i rodzaje cytowań; potwierdzenie resetuje się, gdy flag przybywa** (`src/hub/ui-x.test.ts:349`; AUDYT A30).
- **EKS-13 — POWINNO — Nazwa wgrywanego pliku zachowuje polskie litery, półpauzy, `§`, nawiasy** (AUDYT A18); wgranie na istniejącą nazwę → odmowa albo jawne potwierdzenie (AUDYT A4).
- **EKS-14 — MOŻE — Eksport PDF** pod nazwą uzgodnioną z Tropem.
- **WYC-01 — MUSI — Skan obejmuje wszystkie części `.xml` i `.rels` pakietu wynikowego.** Wzorce: tożsamość asystenta, identyfikatory modeli (`claude-`, `gpt-4`, `gpt-5`, `gemini-`), ścieżka i nazwa katalogu roboczego, `docId` (stan `src/hub/hub-service.ts:1312-1320`).
- **WYC-02 — MUSI — Reguła Z3:** zgłaszane jest tylko to, czego liczba wystąpień w danej klasie miejsca (autor, styl, tekst, metadane) wzrosła względem oryginału (`src/core/types.ts:440-454`; `src/hub/foreign-u.test.ts:329`). Wyjątek: atrybut tożsamości równy asystentowi po złożeniu → zawsze blokada, pokazana z góry (`src/hub/foreign-v.test.ts:339`).
- **WYC-03 — MUSI — Komunikat odmowy nazywa część pakietu, rodzaj miejsca, wzorzec i liczby** („liczba wystąpień w eksporcie: N, w otwartym oryginale: M”; dla atrybutu tożsamości jego własna liczba, nigdy „0”) (`src/hub/hub-service.ts:129-147`, `src/hub/foreign-v.test.ts:379`).
- **WYC-04 — MUSI — Treść umowy nie blokuje eksportu w sposób, z którego prawnik nie ma wyjścia:** słowo „Asystent” w tekście (np. „Asystent Zarządu”), nazwa folderu sprawy będąca zwykłym słowem („Umowy”, „Kowalski”), klauzula o modelach AI. Wzorce ścieżki porównywane jako ścieżka, nie jako słowo (AUDYT A5). Rozstrzygnięcie, czy tekst w `w:t` jest skanowany (blokada) czy tylko raportowany (ostrzeżenie) — **decyzja właściciela** (sekcja „Czego nie ustalono”). *Sprawdzenie:* T-24.
- **WYC-05 — MUSI — Dane wewnętrzne (plik sesji, `reason`, flagi, `docId`) nie trafiają do żadnego eksportu** (PRD:140).
- **WYC-06 — MUSI — Metadane `people.xml`, `commentsExtended/Ids/Extensible.xml`, `docProps/app.xml`, `customXml/*` są czyszczone z tożsamości asystenta** (`docs/ADR-001-docx-engine.md:17`, `src/core/ooxml.test.ts:131`).

### 2.7. Hub i bezpieczeństwo lokalne (BEZ)

- **BEZ-01 — MUSI — Nasłuch wyłącznie na pętli zwrotnej (127.0.0.1/::1);** brak wildcard CORS; kontrola `Host` i dokładnego `Origin` (`server.ts:70-76`, `:106-119`, `src/server/server.test.ts:27`, `:201`).
- **BEZ-02 — MUSI — Żaden plik z folderu sprawy, plik tokenu ani plik sesji nie jest serwowany bez uwierzytelnienia;** w trybie użytkowym serwowany jest zbudowany interfejs z katalogu pakietu, serwer deweloperski tylko pod flagą (AUDYT A2). *Sprawdzenie:* T-25.
- **BEZ-03 — MUSI — Token nie jest wydawany na podstawie samego nagłówka `Origin`;** przeglądarka dostaje jednorazowy token we fragmencie URL wymieniany na ciasteczko `HttpOnly; SameSite=Strict` (PRD:152; AUDYT A12). *Sprawdzenie:* T-25.
- **BEZ-04 — MUSI — Plik tokenu z prawami `0600`, poza katalogiem serwowanym, usuwany przy zamknięciu** (README:45; AUDYT A2).
- **BEZ-05 — MUSI — Mutacje HTTP wymagają nagłówka z tokenem; samo ciasteczko nie wystarcza** (`server.ts:164-200`, `src/server/server.test.ts:57`). WebSocket: dokładny `Origin` + ciasteczko przypisane do portu, bez tokenu w URL (`src/server/server.test.ts:172`).
- **BEZ-06 — MUSI — Piaskownica ścieżek:** `realpath` wewnątrz `--workspace`, blokada `..` i dowiązań wychodzących (PRD:153).
- **BEZ-07 — MUSI — Serwer MCP działa uruchomiony z dowolnego katalogu;** sam odnajduje lub uruchamia hub; respektuje `--workspace`, `--port`, `--author`, `--no-open`; wiele wątków na jednym porcie bez `EADDRINUSE` (PRD:81; AUDYT A11). *Sprawdzenie:* T-26.
- **BEZ-08 — MUSI — Praca bez otwartej przeglądarki (headless):** stan w hubie; późniejsze otwarcie karty pobiera aktualny stan (`docs/ADR-001-docx-engine.md:21`).
- **BEZ-09 — MUSI — Zdarzenia WebSocket filtrowane po `docId`;** edycja dokumentu B nie podmienia widoku A (AUDYT A7). *Sprawdzenie:* T-27.
- **BEZ-10 — MUSI — Zero zapytań sieciowych poza pętlę zwrotną:** fonty, skrypty, ikony lokalnie; zero telemetrii (PRD:154). *Sprawdzenie:* T-28.
- **BEZ-11 — MUSI — Hub nie wpisuje przykładowych umów do folderu sprawy** (AUDYT A17).
- **BEZ-12 — POWINNO — Lista dokumentów obejmuje podfoldery** bez zmiany położenia plików względem `X.docx` (AUDYT „Część 3”).

### 2.8. Interfejs prawnika i język komunikatów (UI)

- **UI-01 — MUSI — Każde zdanie dla prawnika po polsku, bez nazw znaczników XML i narzędzi** (wyjątek: odmowa strażnika DOC-07 może podać nazwę elementu OOXML w nawiasie), z poprawną odmianą liczebników dla 0, 1, 2–4, 5, 12–14, 22 (`src/core/polish.test.ts:5`, `:17`; `src/hub/hub-service.test.ts:2429`; `src/hub/lawyer-copy.test.ts:52`).
- **UI-02 — MUSI — Reguła Z2:** każde zdanie o wyniku sprawdzenia ma test, który pada, gdy zdanie jest fałszywe. *Sprawdzenie:* przegląd pokrycia (sekcja 6).
- **UI-03 — MUSI — Odmowa wygląda jak odmowa** (kolor błędu, ikona błędu), nie znika sama przed przeczytaniem, nie jest ucinana do jednej linii (AUDYT A27).
- **UI-04 — MUSI — Utrata połączenia lub restart huba:** widoczny stan w każdej szerokości panelu (także wąski panel T3), automatyczne ponowne uwierzytelnienie, każdy błąd akcji pokazany (AUDYT A8, A25). *Sprawdzenie:* T-27.
- **UI-05 — MUSI — Szkic ręcznej edycji nie ginie po Esc, kliknięciu innego akapitu ani odświeżeniu** (autozapis lub ostrzeżenie `beforeunload`) (AUDYT A29; PRD:80).
- **UI-06 — MUSI — Karta zmiany: autor, miejsce, tekst przed i po, uzasadnienie, flaga „do sprawdzenia” z treścią `verificationDisplay`;** kliknięcie przewija do miejsca (`docs/review/runda-x-uwagi.md:11`; PRD:131).
- **UI-07 — MUSI — Liczniki zakładki „Zmiany” obejmują wszystkich autorów; filtr „Asystent” ma własny licznik** (`src/hub/ui-x.test.ts:280`).
- **UI-08 — MUSI — Przycisk nieaktywny jest natywnie `disabled` i ma widoczny powód** (`src/hub/ui-x.test.ts:207`; `src/hub/foreign-q.test.ts:303`).
- **UI-09 — MUSI — Daty w lokalnym czasie i polskim formacie** (`src/hub/ui-x.test.ts:337`).
- **UI-10 — POWINNO — Wyświetlanie numeracji automatycznej Worda** (§ 1, 1., a)) (AUDYT „Część 3”).
- **UI-11 — POWINNO — Nawigacja klawiaturą:** następna/poprzednia zmiana, skróty przyjmij/odrzuć, pułapka fokusu w oknach, kontur fokusu 2 px (`docs/review/wyglad-trop.md:46`; AUDYT „Część 3”).
- **UI-12 — POWINNO — Wygląd rodziny Trop:** paleta, Rubik/IBM Plex Mono lokalnie, kontrast tekstu ≥ 4,5:1 (`docs/review/wyglad-trop.md:5-76`).
- **UI-13 — MOŻE — Tryb ciemny; widoki „oryginał / po przyjęciu zmian”; zoom; druk.**

### 2.9. Audyt prawniczy i typografia (AUD)

- **AUD-01 — MUSI — Audyt deterministyczny (bez AI):** definicje Wielką Literą (niezdefiniowane, nieużyte, warianty oboczne), odesłania wewnętrzne (§, ust., pkt, lit., Załącznik), cytowania (`src/core/legal-audit.test.ts:25`).
- **AUD-02 — MUSI — Audyt odesłań mówi dokładnie, co sprawdził:** liczby znalezionych, sprawdzonych, błędnych, niesprawdzonych (w tym przy numeracji automatycznej) z powodem; nigdy „0 błędnych” o odesłaniach niesprawdzonych (`src/core/types.ts:406-414`; `src/core/legal-audit.test.ts:86`, `:161`, `:188`).
- **AUD-03 — MUSI — Typografia** (twarde spacje po w/z/i/a/o/u, przed zł/%/r., „…”, półpauzy) tylko na nowym tekście albo na żądanie prawnika w trybie `draft`; w trybie `review` dla całego dokumentu → odmowa (`src/core/legal-audit.ts:874-904`).
- **AUD-04 — POWINNO — Audyt odesłań obsługuje numerację automatyczną i pola REF** (AUDYT „Część 3”).
- **AUD-05 — POWINNO — Mniej fałszywych alarmów definicji** („Stycznia”, „Roboczy”) (AUDYT „Część 3”).

### 2.10. Wydajność (WYD)

Plik odniesienia: syntetyczna umowa 3000 akapitów (~200 stron, `document.xml` ok. 1,6 MB), 300 cudzych zmian. Pomiar na laptopie klasy właściciela, mediana z 5 przebiegów. Liczby docelowe poza WYD-01 to **propozycja do zatwierdzenia przez właściciela**; stan obecny z AUDYT „Pomiary”.

| ID | Prio | Operacja | Cel | Stan obecny |
|---|---|---|---|---|
| WYD-01 | MUSI | propozycja MCP widoczna w edytorze (`propose_edit`, komentarz, akapit) | < 1 s (PRD:186) | 0,36–0,87 s / 0,70 s / 0,80 s |
| WYD-02 | MUSI | pojedyncza decyzja przy 300 cudzych zmianach | < 1 s | 7,2 s |
| WYD-03 | POWINNO | odrzucenie zbiorcze 30 zmian | < 2 s | 3,7 s |
| WYD-04 | POWINNO | eksport (każdy tryb) | < 3 s | 2,8 / 3,2 s |
| WYD-05 | POWINNO | otwarcie dokumentu | < 2 s | 0,73 s |
| WYD-06 | MUSI | `inspect_document`: stronicowanie (`offset`/`limit` lub zakres kotwic); jedna strona odpowiedzi | ≤ 20 000 tokenów | 1,82 MB na całość |
| WYD-07 | POWINNO | pamięć procesu huba po sesji | < 300 MB | 480 MB |
| WYD-08 | POWINNO | koszt decyzji liniowy względem liczby zmian (nie kwadratowy) | test: 30 vs 300 zmian, stosunek czasu < 15× | 592 ms vs 6367 ms (AUDYT opt. 1) |

---

## 3. Katalog lekcji (przypadki akceptacyjne z realnych błędów)

Każdy wiersz to błąd, który wystąpił w LexDocx (rundy F–Y lub audyt Fable). Dane wyłącznie syntetyczne. „Źródło” wskazuje miejsce opisu lub testu. Pominięto pozycje czysto implementacyjne (np. klasy Tailwind, nazwy plików testów), chyba że uczą czegoś ogólnego.

### 3.1. Wierność treści (najważniejsze)

| ID | Scenariusz (dane syntetyczne) | Oczekiwany wynik | Źródło |
|---|---|---|---|
| L-A1a | Akapit „…karę umowną[przypis 1] w wysokości:⇥10% wynagrodzenia⏎płatną w terminie 7 dni.” (przypis, tabulator, łamanie wiersza, „10%” pogrubione). AI: `propose_edit` „10%”→„20%”. Prawnik odrzuca. | Akapit kanonicznie równy oryginałowi (DOC-04): przypis, tabulator, łamanie, pogrubienie tylko na „10%”. `.klient.docx` = 0 nieoznaczonych różnic względem oryginału. | AUDYT A1 (sondy `fmt.ts`, `reject.ts`, `lo.ts`) |
| L-A1b | Ten sam akapit; AI dodaje tylko komentarz na „karę umowną”. | Przebiegi akapitu bez zmian; przypis i tabulator zostają; nic nie jest pogrubione dodatkowo. | AUDYT A1 (`fmt2.ts`) |
| L-A1c | Ten sam akapit zawiera cudzą wstawkę; prawnik ją przyjmuje / odrzuca. | Reszta akapitu bez straty formatowania i elementów. | AUDYT A1 |
| L-A1d | 13 wariantów akapitu: przypis dolny, przypis końcowy, `w:tab`, `w:br`, łamanie strony, `w:drawing` bez pola tekstowego, `w:sym`, `w:noBreakHyphen`, `m:oMath`, dwa różne `rPr`, podkreślenie w środku, wyróżnienie na końcu, zakładka po obu stronach zakresu. Każdy: propozycja → odrzucenie; propozycja → przyjęcie; propozycja → zapis → ponowne otwarcie → odrzucenie. | Odrzucenie = oryginał (DOC-04); przyjęcie = oryginał z podmienionym tekstem, nowy tekst w formacie początku zakresu. | AUDYT A1; RUNDA-Y:3-7 |
| L-Y1a | Zakres `oldText` przecina odwołanie do przypisu. | Odmowa ze zdaniem nazywającym `w:footnoteReference`; kopia robocza bez zmian. Zakres kończący się tuż przed przypisem → dozwolony. | RUNDA-Y:5; worktree `src/hub/inline-fidelity.test.ts:175` |
| L-Y1b | Akapit z elementem, którego model nie obsługuje (`w:ptab`, `w:smartTag`, `w:dir`). | Odmowa z nazwą elementu i przyczyną; eksport czysty, który nie przepisuje akapitu, wolno wykonać. | RUNDA-Y:5; `inline-fidelity.test.ts:146`, `:218` |
| L-Y1c | Typografia na akapicie, w którym „w” kończy pogrubiony fragment, a następne słowo jest zwykłe. | Twarda spacja wstawiona; format obu fragmentów bez zmian. | `inline-fidelity.test.ts:206` |
| L-F4 | Pole tekstowe (`w:txbxContent`) w akapicie treści i w komórce tabeli; edycja akapitu. | XML poprawny; pole tekstowe nie jest kotwicą i zostaje. | `docs/review/meldunek-przegladu.md:67`; `src/core/ooxml.test.ts:189` |
| L-G6 | Edycja tekstu obok pola PAGE, hiperłącza, zakładki, zakresu komentarza, `w:proofErr`. | Wszystkie znaczniki zostają. | `src/hub/hub-service.test.ts:843` |
| L-F19 | Pole PAGE wstawione/usunięte jako zmiana w treści, stopce i przypisie; pole rozdzielone między dwa akapity. | Rozstrzygane jako całość; pole rozdzielone → odmowa bez naruszania sąsiedniego tekstu i cudzej zmiany. | `src/hub/hub-service.test.ts:584-710` |
| L-F19c | Wstawiony/usunięty znak akapitu (scalenie akapitów) przez innego autora. | Rozstrzygalny; scalenie przy tabeli, kontrolce lub `sectPr` zablokowane. | `src/hub/hub-service.test.ts:1189`; meldunek :82 |
| L-A14 | Polski szablon Worda (style `Nagwek1`, `Akapitzlist`); `propose_insert_paragraph` z `style: "Heading1"` po akapicie numerowanym. | Nowy akapit ma styl nagłówka z szablonu; po akapicie listy dziedziczy numerację i wcięcia. | AUDYT A14 |
| L-A15 | Tabela zagnieżdżona w komórce z tekstem „Wewnętrzna kara 10%”; przypis z treścią. | Tekst ma kotwicę i jest w `inspect_document`; przypis widoczny dla AI i audytu. | AUDYT A15 |
| L-A32 | Pakiet z główną częścią `word/document2.xml` (relacja `officeDocument`). | Otwiera się albo jasna odmowa z nazwą przyczyny. | AUDYT A32 |
| L-M5 | Pusta komórka tabeli obecna w oryginale; identyfikator rewizji się zmienia. | Nie blokuje eksportu. | `src/hub/hub-service.test.ts:2563` |

### 3.2. Propozycje, kotwice, stan

| ID | Scenariusz | Oczekiwany wynik | Źródło |
|---|---|---|---|
| L-F2 | MCP `propose_edit` z `author: "r.pr. Jan Kowalski"` albo nazwiskiem drugiej strony. | Odmowa; bez pola → autor „Asystent”. | meldunek :65; `src/hub/hub-service.test.ts:97` |
| L-A6 | `propose_edit` z `newText` zawierającym U+0001; potem poprawna edycja innego akapitu. | Pierwsza: odmowa walidatora. Druga: zastosowana. Stan w pamięci = stan na dysku. To samo dla samotnego surogatu. | AUDYT A6 |
| L-A16 | Dokument z wstawionym akapitem z flagą; restart huba; ponowne otwarcie. | Flaga przy tej samej zmianie; `propose_insert_paragraph` ze starą kotwicą → odmowa (warunek wersji lub kontrola tekstu), nie wstawienie w złe miejsce. | AUDYT A16 |
| L-A20 | AI wywołuje `open_document` z `mode: "draft"` i `apply_typography` `full_clean_no_track_changes`. | Tryb nie zmienia się bez decyzji prawnika; typografia całości → odmowa. | AUDYT A20 |
| L-A21 | Propozycja z „C-311/18”, „rozporządzenia 2016/679”, „KIO 1234/22”, „Dz.U. 2023 poz. 1610”, „art. 15 ust. 1 pkt 2 ustawy o VAT”, sygnatura interpretacji indywidualnej. | Każde powołanie wykryte, flaga „do sprawdzenia”, `kind` odpowiednio `eu`/`ruling`/`act`/`interpretation`. | AUDYT A21 |
| L-A22 | Kliknięcie „testowego wywołania MCP” w oknie połączenia. | Nie zmienia otwartego dokumentu (albo działa na kopii testowej). | AUDYT A22 |
| L-A23 | Dokument: „w terminie 7 dni” z twardą spacją; `oldText` ze zwykłą spacją. Ręczna edycja dwóch słów oddalonych o zdanie. | Dopasowanie się udaje; ręczna edycja daje dwie zmiany. | AUDYT A23 |
| L-F11 | Ucięty `X.asystent.docx` lub `X.asystent.session.json`; ponowne otwarcie. | Polska odmowa; oba pliki bajtowo bez zmian; dziennik nie skasowany przy następnym zapisie. | meldunek :74; `src/hub/hub-service.test.ts:381` |
| L-F5 | Zapis kopii roboczej z niepoprawnym XML w części lub relacji. | Odmowa przed zapisem; poprzednia kopia nietknięta. | `src/hub/hub-service.test.ts:153` |
| L-G3 | „Przywróć oryginał”, gdy oryginał jest uszkodzony. | Kopia robocza i dziennik zostają. | `src/hub/hub-service.test.ts:752` |
| L-O6 | Zapis odrzucony przez strażnika. | Kotwice z ostatniego punktu kontrolnego zostają. | `src/hub/foreign-o.test.ts:350` |
| L-G9 / J12 | Edycja prawnika w oknie w trybie `review`; łamanie wiersza (Enter) w środku akapitu; `propose_edit` z łamaniem wiersza w `newText`. | Edycja śledzona pod nazwiskiem prawnika, Enter zapisany jako podział akapitu; `propose_edit` z łamaniem → odmowa. (Ścieżka hubowa `/manual-edit` została usunięta 2026-12-15: od przejścia na folio zawsze odmawiała.) | `tests/acceptance/r3c-window-edits.test.ts`; `src/core/anchor-validator.test.ts` |
| L-A4 | Oryginał podmieniony na „WERSJA DRUGA od kontrahenta”; restart; otwarcie. Osobno: wgranie pliku o nazwie istniejącego oryginału. | Pytanie o nową wersję, nie cicha stara kopia; eksport nie twierdzi `originalIntact=true` dla starej treści. Wgranie nie nadpisuje oryginału bez potwierdzenia. | AUDYT A4 |
| L-A13 | Prawnik poprawia `X.asystent.docx` w Wordzie; następnie AI proponuje zmianę. Osobno: dwa huby na jednym folderze. | Poprawka z Worda nie ginie (wykrycie i pytanie); żaden hub nie gubi zmian drugiego. | AUDYT A13 |
| L-A26 | `open_document` na `X.klient.docx`. | Odmowa albo otwarcie tylko do odczytu; nie powstaje `X.klient.asystent.*`. | AUDYT A26 |
| L-A17 | Pusty folder sprawy. | Hub nie wpisuje przykładowych umów. | AUDYT A17 |
| L-A18 | Wgranie „Umowa o współpracy – wzór (§ 3).docx”. | Nazwa zachowana; eksporty `… .klient.docx` z tą samą nazwą. | AUDYT A18 |

### 3.3. Cudze zmiany

| ID | Scenariusz | Oczekiwany wynik | Źródło |
|---|---|---|---|
| L-F7 | AI edytuje zakres przecinający cudze usunięcie. | Odmowa; bajty kopii bez zmian. | `src/hub/hub-service.test.ts:256` |
| L-F8 | Edycja i eksport dokumentu z cudzymi `w:ins`/`w:del`/`w:comment` z `w:rsid*`. | Cudze elementy bajt w bajt (z `w:id` i rsid); nowe `w:id` powyżej maksimum. | `src/hub/hub-service.test.ts:282`; ADR-002 |
| L-G2 | Cudze przeniesienie; edycja sąsiedniego tekstu. | `moveFrom`/`moveTo` i znaczniki zakresu bajt w bajt. | `src/hub/hub-service.test.ts:798` |
| L-F18 | Cudze zmiany w nagłówku, stopce i przypisie. | Wyliczone, rozstrzygalne pojedynczo i zbiorczo, także po punkcie kontrolnym. | `src/hub/hub-service.test.ts:423` |
| L-O1 | Rewizja lub komentarz bez atrybutu autora. | Traktowane jak cudze; rozstrzygnięcie jej nie usuwa po cichu. | `src/hub/foreign-o.test.ts:38`, `:427` |
| L-Q2/Q10 | Autor zapisany dosłownie jako „Nieznany” vs brak autora vs autor z samych spacji; prawnik skonfigurowany jako „Nieznany”. | Dosłowny „Nieznany” rozstrzygalny; brak autora chroniony; spacje wyświetlane jako „Nieznany”; konfiguracja nie daje praw do zmian bez autora. | `src/hub/foreign-q.test.ts:99-132`, `:316`, `:329` |
| L-R2 | `w:author="Anna Nowak" w15:author="Piotr Zieliński"` na jednej rewizji. | Brak decyzji; oba eksporty blokowane z góry z miejscem; komunikat „sprzeczne atrybuty autora”, nie „bez autora”. | `src/hub/foreign-r.test.ts:68-94`; `docs/review/runda-v-uwagi.md:49` |
| L-P4/P8/R3/S6 | Nazwa eksportu = nazwisko drugiej strony w innej wielkości liter, z NBSP, w postaci NFD, z U+200B, U+034F, U+FE0F, miękkim łącznikiem. | Odmowa (kolizja z innym autorem); zapisane bajty nazwisk bez zmian. | `src/hub/foreign-p.test.ts:194`, `:296`; `src/hub/foreign-r.test.ts:112`; `src/hub/foreign-s.test.ts:228` |
| L-O3 | Cudza zmiana zagnieżdżona w wstawce Asystenta; prawnik przyjmuje wstawkę. | Zagnieżdżona zostaje bajt w bajt i dalej jest na liście. | `src/hub/foreign-o.test.ts:175`; `src/hub/foreign-p.test.ts:134` |
| L-U1/V1 | Cudze `w:ins`/`w:del` w `w:pPrChange`/`w:rPrChange`/`w:sectPrChange`/`w:tblPrChange`/`w:tblGridChange` Asystenta (głębokość 1–3). | Wyliczone przed eksportem czystym (przycisk nieaktywny z powodem); w eksporcie ze zmianami bajty cudzego elementu bez zmian. | `src/hub/foreign-u.test.ts:83`; `src/hub/foreign-v.test.ts:91` |
| L-V3/V10 | Cudza wstawka w zmianie formatu prawnika; wstawka bez autora w zmianie Asystenta. | Zdanie nazywa prawdziwego właściciela zewnętrznej zmiany i autora wewnętrznej („bez zapisanego autora”, nie „Nieznany”). | `src/hub/foreign-v.test.ts:186`, `:406`, `:427` |
| L-W1/V11 | W nagłówku: cudze `w:del` w cudzej `w:ins`; cudza zmiana w cudzej `w:tblGridChange`. | Brak przycisków Przyjmij/Odrzuć, zdanie wyjaśnia zagnieżdżenie; samodzielna zmiana w nagłówku nadal rozstrzygalna. | `src/hub/foreign-w.test.ts:59`, `:75`; `src/hub/foreign-v.test.ts:443`, `:471` |
| L-S3/V8 | Niesparowane `w:moveFrom` (bez `w:moveTo`) w treści, nagłówku, przypisie, także w zmianie właściwości. | Eksport czysty zablokowany z góry; przycisk nieaktywny. | `src/hub/foreign-s.test.ts:125`; `src/hub/foreign-v.test.ts:309` |
| L-O4/P1 | Otwarta zmiana tabeli (`w:tblPrExChange`, `w:cellIns`) lub numeracji. | Eksport czysty zablokowany z góry; nie trafia do pliku czystego. | `src/hub/foreign-o.test.ts:270`; `src/hub/foreign-p.test.ts:65` |
| L-L1 | Kontrolka treści wstawiona / usunięta / przeniesiona / odrzucana; prawdziwy wzorzec stopki z kontrolką. | Tylko przyjęcie wstawionej; reszta zablokowana z wyjaśnieniem; żadna kopia nie ginie. | `src/hub/hub-service.test.ts:2050-2217` |
| L-Q4/S4 | Dwie rewizje bez `w:id`; powtórzony `w:id` w nagłówku i treści. | Odrębne pozycje, stabilne identyfikatory po rozstrzygnięciu innej. | `src/hub/foreign-q.test.ts:187`; `src/hub/foreign-s.test.ts:158`, `:171` |
| L-M2/L5 | Edycja wewnątrz wstawki prawnika lub Asystenta zawierającej cudzy znacznik, zakładkę, komentarz, kontrolkę. | Nic nie jest spłaszczone; albo odmowa. | `src/hub/hub-service.test.ts:2403`, `:2492` |
| L-N1/N2 | Losowe sekwencje operacji (320 ziaren × 15 operacji) na dokumentach z cudzymi zmianami. | 0 naruszeń: cudze bajty, poprawny XML, kotwice. | `src/hub/foreign-fuzz.test.ts:94`; `src/hub/foreign-invariant.test.ts:30` |

### 3.4. Eksport i skan wycieków

| ID | Scenariusz | Oczekiwany wynik | Źródło |
|---|---|---|---|
| L-F3 | Prawnik wpisuje jako nazwę eksportu nazwisko drugiej strony, żeby jej zmiany liczyły się jako własne; tryb inny niż `redline`/`clean`. | Blokada eksportu czystego zostaje; tryb nieznany → odmowa. | `src/hub/hub-service.test.ts:124`, `:139` |
| L-F6 | Wyciek wykryty, a plik i tak zapisany; „Asystent” w `custom.xml`, glosariuszu, `w:initials`. | Odmowa → brak pliku; wszystkie te miejsca zamienione. | `src/hub/hub-service.test.ts:180` |
| L-F12 | Zmiany Asystenta w przypisach; eksport czysty. | 0 śledzonych zmian i 0 odwołań do komentarzy w każdej części. | `src/core/ooxml.test.ts:229` |
| L-F15 | Nazwa kancelarii `Kancelaria $& Wspólnicy`. | Trafia dosłownie do wszystkich pól XML. | `src/core/ooxml.test.ts:255` |
| L-F17/J5 | Oryginał zawiera „GPT-4” i „claude-3” w klauzuli; osobno: eksport dopisuje autora `gpt-4`. | Tekst z oryginału nie blokuje; nowy autor-model blokuje. Model rozbity między przebiegi liczony jako jeden. | `src/hub/hub-service.test.ts:229`, `:243`, `:1578-1613`, `:1925` |
| L-A5 | AI dopisuje „Asystent Zarządu”; folder sprawy „Umowy” i dopisane „Umowy ramowej”; folder „Kowalski” przy autorze „r.pr. Jan Kowalski”; klauzula „modelu gpt-4”. | Eksport możliwy (lub ostrzeżenie z możliwością potwierdzenia, wg decyzji właściciela); nigdy blokada, której prawnik nie może usunąć. | AUDYT A5 |
| L-H4/K5/U5 | Oryginał ma „Asystent” w nazwie stylu, tytule, `dc:creator="asystent"`, `<Manager>&#65;systent</Manager>`, `customXml`. | Żaden eksport nie blokuje; te części bajt w bajt. | `src/hub/hub-service.test.ts:1292`, `:1945`; `src/hub/foreign-u.test.ts:329`; `docs/review/runda-u-triage.md:9-20` |
| L-H4b/K5b | Po otwarciu pojawia się `w:author="Asystent"` lub nowy `cp:lastModifiedBy` Asystent, choć tytuł już zawiera „Asystent”. | Liczone jako nowy ślad w klasie „autor”; zamienione albo blokada. | `src/hub/hub-service.test.ts:1318`; `src/core/ooxml.test.ts:289` |
| L-S1/V9 | `w15:userId="Asystent"` na osobie w `people.xml`; atrybut `author="Asys­tent"` w `docProps/custom.xml`. | Oba eksporty zablokowane z góry (Z3, wyjątek tożsamości), zdanie nazywa część, atrybut i liczbę. | `src/hub/foreign-s.test.ts:37`, `:45`; `src/hub/foreign-v.test.ts:339` |
| L-T5/U3 | Tożsamość Asystenta na znaczniku, który eksport czysty i tak usuwa. | Nie blokuje `.final.docx`; blokuje, jeśli przetrwa. | `src/hub/foreign-t.test.ts:171`; `src/hub/foreign-u.test.ts:222`, `:241` |
| L-U4/V5 | Nazwa eksportu „ASYSTENT”, „ Asystent ”, „Asys­tent”, „Asystent​”; wywołanie przez interfejs, API i bezpośrednio silnik. | Odmowa wszędzie, z polskim zdaniem, przycisk nieaktywny. | `src/hub/foreign-u.test.ts:287`; `src/hub/foreign-v.test.ts:279` |
| L-L4 | Nazwa zakładki = identyfikator dokumentu złożony z rozbitych przebiegów. | Wykryte jako wyciek w metadanych. | `src/core/ooxml.test.ts:316` |
| L-M6/L7/N6/O8 | `<dc:creator/>` samozamykający przed drugim `dc:creator`; `creator` z atrybutami; data w pojedynczych cudzysłowach; NBSP w twórcy. | Zamiana poprawna, atrybuty i NBSP zachowane, data obcięta do minuty. | `src/core/ooxml.test.ts:331`, `:369`, `:388`; `src/hub/foreign-o.test.ts:399` |
| L-T2 | Odświeżenie strony przy dokumencie z blokadami. | Blokady widoczne natychmiast (z odczytu stanu), przyciski nieaktywne. | `src/hub/foreign-t.test.ts:72` |
| L-A3 | Eksport `Umowa_współpracy.docx`; eksport `sprawa-A/Umowa.docx` przy istniejącym `Umowa.docx` w katalogu głównym; podfolder bez imiennika. | Pobierany jest właściwy plik; 0 błędów nagłówka; panel sukcesu tylko gdy pobranie możliwe. | AUDYT A3 |
| L-A10 | Zmiana Asystenta z „art. 999 k.c.” (flaga); `accept-all` odmawia; prawnik wybiera eksport czysty. | Hub odmawia bez jawnego potwierdzenia; po potwierdzeniu wpis w dzienniku z liczbą przyjętych. | AUDYT A10 |
| L-A24 | Komentarz Asystenta „strategia: ustąpić przy 15%”; eksport ze zmianami. | Prawnik widzi przed eksportem, że komentarz wyjdzie do drugiej strony, i może go wyłączyć. | AUDYT A24 |
| L-X11 | Eksport ze zmianami dokumentu bez zmian Asystenta; dokument z Asystentem tylko w `dc:creator`. | Panel nie twierdzi zamiany ani daty / twierdzi tylko zamianę. | `docs/review/runda-x-uwagi.md:13`; `src/hub/ui-x.test.ts:122` |
| L-X1/X2 | Eksport czysty dokumentu z 3 komentarzami (1 odpowiedź, 1 rozwiązany) i 0 zmian. | Przed: „3 komentarze” z autorami; po: stwierdzenie oparte na zawartości pliku. | `src/hub/ui-x.test.ts:104`, `:160` |
| L-A30 | Okno eksportu otwarte; AI dodaje nową flagę; okno po wcześniejszym sukcesie. | Potwierdzenie flag się resetuje; „gotowa do pobrania” dotyczy bieżącego pliku. | AUDYT A30 |

### 3.5. Hub, bezpieczeństwo, interfejs, proces

| ID | Scenariusz | Oczekiwany wynik | Źródło |
|---|---|---|---|
| L-F1/G5 | Hub na `0.0.0.0`; `/api/auth/bootstrap` z innego hosta; Origin z nagłówka. | Tylko loopback; obcy host → 403. | `src/server/server.test.ts:27`, `:201` |
| L-A2 | `GET /.lex-docx-hub.token`, `GET /<workspace>/Umowa.docx`, `…session.json` bez tokenu; `Origin: http://localhost:9999`. | 401/404, brak treści; brak `Access-Control-Allow-Origin` dla obcego portu. | AUDYT A2 |
| L-A12 | Lokalny proces wysyła `Origin: http://127.0.0.1:<port>` do bootstrapu. | Token niewydany. | AUDYT A12 |
| L-F14 | Token WebSocket w URL. | Brak; tylko ciasteczko portu i dokładny Origin. | `src/server/server.test.ts:172` |
| L-A11 | `npx lex-docx-mcp --workspace … --port …` z katalogu domowego. | Działa: znajduje lub uruchamia hub. | AUDYT A11 |
| L-A7 | Karta pokazuje A; drugi wątek MCP edytuje B. | Widok A bez zmian; audyt B nie wpływa na eksport A. | AUDYT A7 |
| L-A8 | Restart huba przy otwartej karcie; klik „Przyjmij”. | Widoczny komunikat i ponowne uwierzytelnienie; akcja albo się wykonuje, albo jest jawny błąd. | AUDYT A8 |
| L-A19 | `POST /changes/<id>/odrzuc` (literówka). | 400, brak decyzji. | AUDYT A19 |
| L-A25 | Wgranie pliku 26 MB (413 z serwera). | Polski komunikat o limicie, nie `Unexpected token '<'`. | AUDYT A25 |
| L-A27/A28/A29 | Odmowa huba; „Przywróć oryginał”; Esc w trakcie edycji. | Odmowa w stylu błędu, nie znika; potwierdzenie przed resetem; szkic zostaje. | AUDYT A27–A29 |
| L-A31 | „Przyjmij zmiany Asystenta (5)”. | Jedno wywołanie zbiorcze, jeden wpis dziennika, „przyjęto 5 z 5”. | AUDYT A31 |
| L-F9 | Audyt odesłań przy numeracji automatycznej. | Nie twierdzi „sprawdził (0 błędnych)” o niesprawdzonych; podaje liczbę niesprawdzonych z powodem. | `src/core/legal-audit.test.ts:161`, `:188` |
| L-F10/H1 | Weryfikacja z nieznanym rodzajem `check` / z `in_force: in_force` / z myślnikami. | Nieznany → flaga zostaje; `in_force` zamyka; myślniki kanonizowane. | `src/core/legal-audit.test.ts:226`, `:289`; `src/server/server.test.ts:95` |
| L-G8/M8 | Komunikaty dla 0, 1, 2, 5, 12, 22 jednostek. | Poprawna odmiana. | `src/core/polish.test.ts:5`; `src/core/legal-audit.test.ts:197` |
| L-P6/Q9 | Test sprawdza nieaktywność przycisku po klasie CSS `disabled:opacity-…`. | Test musi sprawdzać atrybut `disabled`, nie nazwę klasy (lekcja o testach). | `src/hub/foreign-q.test.ts:303` |
| L-PAK | Paczka przeglądu opisywała „tabelę harmonogramu”, a artefakty miały 0 tabel. | Każde twierdzenie o artefakcie sprawdzone narzędziem (Z2 dotyczy też dokumentacji). | `docs/review/libreoffice/WYNIK.md:20`; meldunek :106 |
| L-HIST | Poprawki trafiały do commitów z innym numerem; testy czerwone przez 13 commitów. | Każdy commit osobno zielony (poza nowym testem w „Reproduce”). | `docs/review/uwagi-historia-poprawki-2.md:29` |
| L-TEST | Wszystkie fikstury z własnego generatora; A1 nie wykryty przez 20 rund. | Minimum fikstur z Worda i LibreOffice (sekcja 4) przed jakąkolwiek oceną wierności. | AUDYT „Dług testowy” |

Liczba przypadków w sekcji 3: **88** (3.1: 15, 3.2: 17, 3.3: 18, 3.4: 20, 3.5: 18 — pozycje łączone, np. „L-P4/P8/R3/S6”, liczone jako jedna).

---

## 4. Zestaw testów akceptacyjnych (niezależnych od silnika)

Oznaczenie **[EDYTOR]** = plik wejściowy musi być zapisany prawdziwym edytorem (Microsoft Word lub LibreOffice Writer), z zapisanym w repozytorium opisem: program, wersja, system, data. Treść wyłącznie syntetyczna lub wzór BIP (Z1). Wzór: fikstura rundy Y zapisana w LibreOffice 26.8.3.1 z Flat ODF (RUNDA-Y:9). Oznaczenie **[GEN]** = wolno użyć generatora XML (przypadki, których edytor nie zapisuje albo zapisuje rzadko).

Testy wykonuje się przez interfejs silnika-niezależny: wywołania MCP (sekcja 1.3) + API decyzji + porównanie pakietów ZIP. Porównanie „kanoniczne” akapitu = lista (element nietekstowy jako XML | tekst + `rPr`) po scaleniu sąsiednich przebiegów o identycznym `rPr`.

### 4.1. Fikstury wymagane

| Fikstura | Zawartość | Źródło |
|---|---|---|
| FX-1 [EDYTOR: Word] | Umowa 3–5 stron: § 1–8 z numeracją wielopoziomową (`§ 1 ust. 1 pkt 2 lit. a)`), tabela harmonogramu dzielona między strony, nagłówek z tytułem, stopka z polem PAGE, 2 przypisy dolne, tabulatory, łamanie wiersza i strony, pogrubione i podkreślone fragmenty w środku akapitów, polski szablon (style `Nagwek1`, `Akapitzlist`). | nowy, syntetyczny |
| FX-2 [EDYTOR: Word] | FX-1 po recenzji „Biura Prawnego Zamawiającego”: 6 śledzonych zmian (wstawka, usunięcie, zmiana formatu, przeniesienie, zmiana w stopce, zmiana w komórce tabeli), wątek komentarzy z 2 odpowiedziami, 1 rozwiązany komentarz. | nowy |
| FX-3 [EDYTOR: LibreOffice] | Odpowiednik FX-1 zapisany w Writerze (inne kształty XML). | nowy; wzór `a1-libreoffice.docx` |
| FX-4 [EDYTOR] | Wzór BIP „Zamówienie publiczne” z uwagami (już w repozytorium). | `docs/review/artefakty/Wzor_BIP_Zamowienie_Publiczne_2026_z_uwagami.docx` |
| FX-5 [EDYTOR: Word] | Akapity z: rysunkiem, symbolem (`w:sym`), łącznikiem nierozdzielającym, wzorem, polem tekstowym, tabelą zagnieżdżoną, kontrolką treści, hiperłączem, zakładką. | nowy |
| FX-6 [GEN] | Struktury rzadkie: rewizje bez autora, sprzeczni autorzy, zmiany zagnieżdżone 2–3 poziomy, niesparowane przeniesienia, powtórzone `w:id`, tożsamości „Asystent” w `docProps`/`customXml`/`people.xml`. | wzór: testy `src/hub/foreign-*.test.ts` |
| FX-7 [GEN] | 3000 akapitów, 300 cudzych zmian (wydajność). | AUDYT `perf.ts` |

### 4.2. Scenariusze

| ID | Wejście | Kroki | Kryterium zaliczenia | Wymagania |
|---|---|---|---|---|
| T-01 | FX-1, FX-2, FX-3, FX-4 | Pełna sesja: otwarcie, 5 propozycji, decyzje, zapis, oba eksporty, reset, wgranie pliku o tej samej nazwie. | SHA-256 `X.docx` identyczne przed i po; `originalIntact=true` prawdziwe. | DOC-01 |
| T-02 | FX-1…FX-5 [EDYTOR] | (a) otwórz → zapisz bez zmian; (b) jedna edycja w akapicie 3. | (a) 0 części ZIP o innej treści; (b) w `document.xml` różni się tylko akapit 3; pozostałe części identyczne. | DOC-02, DOC-03, DOC-12 |
| T-03 | FX-1, FX-3, FX-5 [EDYTOR] | Dla każdego akapitu, który system zgodził się edytować: losowy zakres → `propose_edit` → (i) odrzuć; (ii) przyjmij; (iii) zapisz, otwórz ponownie, odrzuć. | (i), (iii): kanonicznie = oryginał; (ii): kanonicznie = oryginał z podmienionym tekstem w formacie początku zakresu. 0 utraconych elementów nietekstowych. | DOC-04, DOC-05 |
| T-04 | FX-1 [EDYTOR] | `propose_comment` na każdym akapicie z przypisem lub formatowaniem. | Przebiegi bez zmian; różnice tylko w znacznikach komentarza i `comments*.xml`. | DOC-06 |
| T-05 | FX-5 [EDYTOR] | `propose_edit` przecinający przypis, rysunek, pole; zakres kończący się przy przypisie. | Odmowa z nazwą elementu; kopia robocza bajtowo bez zmian; zakres przylegający zastosowany. | DOC-07 |
| T-06 | FX-1, FX-5 [EDYTOR] | `inspect_document`. | Kotwica dla każdego akapitu treści i komórki (także tabeli zagnieżdżonej i kontrolki w komórce); 0 kotwic dla pól tekstowych; treść przypisów obecna (POWINNO). | DOC-08, DOC-16 |
| T-07 | FX-1 [EDYTOR] | `propose_insert_paragraph` po akapicie listy numerowanej i z `style: "Heading1"`; przyjmij; otwórz w Wordzie. | Nowy akapit w tej samej liście i poziomie; nagłówek ma styl z szablonu; brak komunikatu naprawy. | DOC-15 |
| T-08 | FX-1 | Zestaw `propose_edit`: wieloznaczny `oldText` bez/z `occurrence`/`prefix`; twarda spacja vs spacja; `newText:""`; `\n`; pole `author`; brak `reason`. | Każdy przypadek: dokładne zdanie odmowy albo zastosowanie zgodnie z PROP-01…06, PROP-10; liczebniki odmienione. | PROP-01…06, 10 |
| T-09 | FX-1 | Prawnik ręcznie zmienia „30 dni” na „45 dni”; AI wysyła `propose_edit` z `oldText:"30 dni"`. | Odmowa; tekst prawnika zostaje. | PROP-04 |
| T-10 | FX-1 | `propose_edit` z U+0001; potem poprawna edycja innego akapitu; `inspect_document`. | Odmowa; druga edycja zastosowana; stan w `inspect` = stan pliku. | PROP-09 |
| T-11 | FX-2 | AI: `open_document(mode:"draft")` na dokumencie w recenzji; `apply_typography(full_clean_no_track_changes)`. | Tryb bez zmian; odmowa typografii. | PROP-11, AUD-03 |
| T-12 | FX-1 + lista 12 powołań (art. k.c., ustawa z dnia…, III CZP 1/20, C-311/18, rozp. 2016/679, KIO 1234/22, Dz.U. 2023 poz. 1610, interpretacja 0114-KDIP…, wyrok TK K 1/20, NSA II FSK…, SA, SO) | Każde powołanie w osobnej propozycji; następnie `verifications` z różnymi `checks`. | Każde wykryte z flagą; flaga znika wyłącznie wg reguły 1.2.3; `verificationDisplay` zgodny z 1.2.5. | PROP-12, 1.2 |
| T-13 | FX-2 [EDYTOR] | Edycje: obok każdej cudzej zmiany, przecinające ją, wewnątrz niej; zapis; oba eksporty. | Odmowy dla przecięć; cudze elementy bajt w bajt (z `w:rsid*`, `w:date`, `w:id`) w kopii i w `.klient.docx`. | OBC-01, OBC-02, EKS-04 |
| T-14 | FX-2 [EDYTOR] | `propose_comment` z `replyToCommentId` do istniejącego wątku Worda; eksport ze zmianami; otwarcie w Wordzie. | Odpowiedź pokazana w Wordzie jako odpowiedź w wątku; brak `[reply:`; istniejące odpowiedzi czytane jako wątek. | KOM-02, KOM-03 |
| T-15 | FX-1 | AI dodaje 2 komentarze; ekran eksportu ze zmianami. | Ekran podaje liczbę komentarzy Asystenta wychodzących do drugiej strony i pozwala je wyłączyć. | KOM-05 |
| T-16 | FX-1 | (a) Sesja; podmień `X.docx` na inną treść; otwórz. (b) Zmień `X.asystent.docx` w Wordzie; AI proponuje zmianę. (c) Dwa huby, ten sam folder. | (a) pytanie o nową wersję; (b) zmiana z Worda nie ginie; (c) 0 utraconych zmian. | DOC-17, DOC-18 |
| T-17 | FX-1 | Wstaw akapit z flagą; restart huba; otwórz; `propose_insert_paragraph` ze starą kotwicą i `expectedDocRevision`. | Flaga przy tej samej zmianie; stara wersja → odmowa. | DOC-09, PROP-08 |
| T-18 | FX-2 [EDYTOR] | Przyjmij 3 zmiany, odrzuć 2, odrzuć zbiorczo zmiany jednego autora; przeniesienie jako jedna decyzja. | Wpisy w `decisions[]` zgodne z 1.1 (jeden na decyzję, wszystkie `changeIds`); komunikat „Liczba odrzuconych zmian: X z N”. | DEC-01, DEC-02, OBC-07 |
| T-19 | FX-1 | Zmiana Asystenta z flagą; `accept-all`; eksport czysty bez potwierdzenia; z potwierdzeniem. | `accept-all`: 0 przyjętych + liczba flag; eksport bez potwierdzenia → odmowa huba; z potwierdzeniem → wpis w dzienniku. | DEC-03, DEC-04 |
| T-20 | wyniki T-01 dla FX-1…FX-4 | Otwórz `.klient.docx` i `.final.docx` w Microsoft Word i LibreOffice (lista `docs/review/word-lista.md`, rozszerzona o tabelę i przypis). | 0 komunikatów naprawy; autorzy tylko prawnik i druga strona; daty zgodne z EKS-03; numeracja, tabela, przypisy, nagłówek, stopka; Inspektor dokumentów bez „Asystent”; `.final`: 0 zmian, 0 komentarzy. | DOC-13, EKS-02…06 |
| T-21 | `.klient.docx` zapisany ponownie w Wordzie | Otwórz w edytorze; rozstrzygnij zmiany; eksport czysty. | Te same zmiany i komentarze, wynik bez naprawy w Wordzie. | DOC-14 |
| T-22 | FX-6 [GEN] | Dla każdego przypadku: odczytaj listy blokad; spróbuj obu eksportów. | Dla każdego trybu: lista pusta ⇔ eksport się udaje. 0 przypadków „aktywny przycisk, odmowa”. Każde zdanie blokady nazywa miejsce i autora. | EKS-07, EKS-08, OBC-11 |
| T-23 | FX-1 pod nazwami `Umowa_współpracy.docx`, `sprawa-A/Umowa.docx` + `Umowa.docx` | Eksport i pobranie przez interfejs. | Pobrany plik = plik eksportu tej sprawy (SHA-256); nazwa z polskimi znakami. | EKS-10 |
| T-24 | FX-1 w folderze „Umowy” i „Kowalski”; dopisane „Asystent Zarządu”, „gpt-4” w tekście; tożsamości z FX-6 | Oba eksporty. | Treść nie daje blokady bez wyjścia (WYC-04); tożsamość asystenta w atrybucie → blokada z góry z liczbą (Z3); pisownie z oryginału nie blokują. | WYC-01…04 |
| T-25 | działający hub | `curl` bez tokenu na pliki folderu, token, sesję; bootstrap z podrobionym `Origin`; CORS z `localhost:9999`; mutacja z samym ciasteczkiem. | 401/403/404 bez treści; token niewydany; brak nagłówka CORS; mutacja odrzucona. | BEZ-01…05 |
| T-26 | czysty system | `npx lex-docx-mcp --workspace … --port 43123 --author …` z katalogu domowego, drugi wątek na tym samym porcie, klient MCP (np. Claude Code) wywołuje 8 narzędzi. | Obie sesje działają; konfiguracja < 3 min wg README; odpowiedzi zgodne z 1.3. | BEZ-07, 1.3 |
| T-27 | dwa dokumenty A, B; przeglądarka (Playwright) | Karta A; MCP edytuje B; restart huba; klik „Przyjmij”. | Widok A bez zmian; po restarcie komunikat i ponowne uwierzytelnienie; brak cichych błędów. | BEZ-09, UI-04 |
| T-28 | przeglądarka z rejestrem sieci | Pełna sesja. | 0 żądań poza 127.0.0.1/::1. | BEZ-10 |
| T-29 | wszystkie zdania z katalogu komunikatów | Dla każdego zdania o wyniku: test mutacyjny, który zmienia stan tak, by zdanie było fałszywe. | Test pada w 100% przypadków. | UI-01, UI-02, Z2 |
| T-30 | FX-7 [GEN] | Pomiary WYD-01…08, mediana z 5. | Wartości w tabeli 2.10. | WYD |
| T-31 | FX-1, FX-2, FX-6 | Test losowy: N ziaren × 15 operacji (propozycje, komentarze, decyzje, zapis, ponowne otwarcie, eksport). | 0 naruszeń: cudze bajty, poprawny XML, kotwice, „odrzucenie = oryginał”. | OBC-01, DOC-04 |
| T-32 | 5 umów syntetycznych z FX-1/FX-2 („Test Ping-Pong”) | Otwórz; przyjmij część cudzych zmian, część odrzuć; 3 nowe zmiany (1 w tabeli, 1 obok cudzej), 1 nowy akapit, 1 komentarz + 1 odpowiedź; zapisz; otwórz w Word i LibreOffice. | Zero utraconych stylów i numeracji; brak naprawy; autorzy drugiej strony zachowani; wątki czytelne; tabele poprawne. | PRD:29-38 |

Testy wymagające plików z prawdziwego edytora: T-02, T-03, T-04, T-05, T-06, T-07, T-13, T-14, T-18, T-20, T-21, T-32 (oraz fikstury FX-1…FX-5).

---

## 5. Kryteria oceny gotowej podstawy open source

### 5.1. Bramki (odpadnięcie na którejkolwiek = odrzucenie kandydata)

| ID | Bramka | Jak sprawdzić |
|---|---|---|
| B1 | Licencja pozwala na zamierzony model (użytek własny i — jeśli właściciel tego chce — dystrybucję innym kancelariom) bez przeniesienia obowiązków licencyjnych na warstwę MCP/hub, albo z akceptowalnym kosztem licencji komercyjnej. | Plik `LICENSE` na przypiętym commicie + zależności (SBOM). Analiza prawna przy AGPL/GPL/SSPL/BSL. |
| B2 | Działa lokalnie bez sieci (0 żądań zewnętrznych, brak kluczy, brak telemetrii lub da się ją wyłączyć w kodzie). | T-28. |
| B3 | Natywne śledzone zmiany i komentarze Worda (zapis i odczyt `w:ins`/`w:del`/`w:comment`, wątki `commentsExtended`). | T-14, T-18. |
| B4 | Da się sterować bez interfejsu (headless, Node), żeby MCP działało bez otwartej karty. | Skrypt: otwórz FX-1, `propose_edit`, zapisz — bez przeglądarki. |
| B5 | Wierność: T-02 i T-03 na FX-1/FX-3 bez utraty elementów, albo jasna odmowa (DOC-07). | T-02, T-03, T-05. |

### 5.2. Tabela do wypełnienia

Skala: 0 = brak, 1 = częściowo / wymaga dużej pracy, 2 = działa, ? = nie sprawdzono. Waga × ocena; suma przy wszystkich bramkach „tak”.

| Kryterium | Waga | SuperDoc | eigenpal docx-editor | safe-docx | WordCraft | (inny) |
|---|---|---|---|---|---|---|
| Licencja (SPDX) na przypiętym commicie | bramka | AGPL-3.0 wg `docs/ADR-001-docx-engine.md:13`; do potwierdzenia | ? | ? | MIT/Apache-2.0 wg PRD:26; plik LICENSE do ręcznej weryfikacji (`docs/ADR-001-docx-engine.md:12`) | |
| B1a użytek własny kancelarii | bramka | | | | | |
| B1b dystrybucja innym kancelariom (npx/instalator) | bramka | wymaga analizy granicy AGPL (`docs/ADR-001-docx-engine.md:13`; PRD:40) | | | | |
| Licencja komercyjna dostępna / koszt | 2 | | | | | |
| B2 offline | bramka | | | | | |
| B3 śledzone zmiany + komentarze natywne | bramka | | | | | |
| B4 headless / Node | bramka | | | | | |
| Gotowe MCP lub API do propozycji (autor, kotwice) | 3 | | | | | |
| B5 / T-02 zapis neutralny bajtowo | 3 | | | | | |
| T-03 odrzucenie = oryginał (FX-1, FX-3) | 5 | | | | | |
| Przypisy, nagłówki, stopki, tabele zagnieżdżone (T-06) | 3 | | | | | |
| Numeracja automatyczna wyświetlana | 2 | | | | | |
| Cudze zmiany bajt w bajt (T-13) | 5 | | | | | |
| Przeniesienia, zmiany formatu, zmiany tabel | 2 | | | | | |
| Wątki komentarzy Worda (T-14) | 3 | | | | | |
| Otwarcie wyniku w Word bez naprawy (T-20) | 5 | | | | | |
| Wydajność 200 stron (T-30) | 2 | | | | | |
| Polski interfejs / i18n | 1 | | | | | |
| Utrzymanie: commity w ostatnich 90 dniach (liczba) | 2 | | | | | |
| Utrzymanie: liczba opiekunów z prawem merge | 1 | | | | | |
| Utrzymanie: czas reakcji na zgłoszenia (mediana, dni) | 1 | | | | | |
| Testy własne projektu na plikach z Worda (tak/nie, liczba) | 2 | | | | | |
| Wielkość zależności (MB po instalacji) | 1 | | | | | |
| Suma ważona | — | | | | | |

---

## 6. Proces budowy i weryfikacji

1. **Faza 0 — wybór podstawy (limit: 1 dzień roboczy na kandydata).** Wypełnić tabelę 5.2; uruchomić B1–B5 oraz T-02/T-03/T-13/T-14/T-20 na FX-1…FX-4. Wynik i decyzja w ADR (`docs/ADR-00N-…`). Decyzję zatwierdza właściciel.
2. **Fikstury przed kodem.** FX-1…FX-5 zapisane w Wordzie i LibreOffice, z opisem programu i wersji; tylko treść syntetyczna lub BIP (Z1). Bez nich nie ocenia się wierności (L-TEST).
3. **Kontrakt z Trop najpierw.** Testy kontraktowe sekcji 1 (nazwy plików, `verification`, 8 narzędzi i kształty odpowiedzi, `decisions[]`) piszemy przed implementacją; muszą przejść bez zmian na każdym etapie.
4. **Kolejność budowy:** (a) model dokumentu i strażnik stratności (DOC-04…07) + test własności „odrzucenie = oryginał”; (b) strażnik cudzego XML (OBC-01…05); (c) MCP + hub + bezpieczeństwo (1.3, BEZ); (d) decyzje i dziennik (DEC); (e) eksporty i skan (EKS, WYC) z listami blokad liczonymi tą samą funkcją co eksport (EKS-08); (f) interfejs (UI); (g) wydajność (WYD).
5. **Rytm pracy (Z4, Z5).** Budowniczy z rodziny A, recenzent z rodziny B. Każda poprawka: commit „Reproduce” (pada tylko nowy test) + commit poprawki (wszystko przechodzi). Każdy commit osobno: testy, kontrola typów, lint. Recenzent dostaje kod, nie wnioski budowniczego, i pisze sondy na osobnej gałęzi `review/…`.
6. **Bramka rundy.** Runda jest zamknięta, gdy: wszystkie testy przechodzą; nowe sondy recenzenta przechodzą albo są opisane jako błędne z uzasadnieniem; plik `docs/review/runda-<X>.md` wymienia każdą pozycję, commit naprawy i to, czego NIE sprawdzono; zdania w nim spełniają Z2 (liczby z jednostkami, sprawdzalne).
7. **Ręczna weryfikacja w Wordzie** (T-20, T-21) przed każdym wydaniem; wynik w `docs/review/word-wynik.md` z wersją Worda i systemem.
8. **Merge, push, usuwanie** — tylko za zgodą właściciela (Z6). Dane prywatne nigdy w repozytorium (Z1).
9. **Raport końcowy** zawiera: SHA, liczbę testów (np. „359/359”), wynik testu losowego (ziarna × operacje, liczba naruszeń), listę wymagań MUSI z testem dowodowym, listę niesprawdzonych.

---

## 7. Brief do wklejenia (dla modelu budującego)

> **Zadanie.** Zbuduj LexDocx: lokalny, offline edytor `.docx` dla polskich prawników, w którym prawnik (przeglądarka) i agent AI (serwer MCP `stdio`) pracują na tym samym dokumencie. Agent nie zmienia tekstu wprost: proponuje natywne śledzone zmiany Worda i komentarze autora „Asystent”; prawnik przyjmuje lub odrzuca; każda decyzja trafia do dziennika. Na końcu powstają: `X.klient.docx` (ze śledzonymi zmianami, Asystent zamieniony na nazwisko prawnika, bez śladów AI w metadanych) i `X.final.docx` (czysty). Budujesz na wybranej podstawie open source `<PODSTAWA @ commit>`; nie piszesz parsera OOXML od zera, chyba że podstawa nie przechodzi testów T-02/T-03.
>
> **Nienaruszalne (sekcja 1 specyfikacji).** (1) Pliki w folderze sprawy obok `X.docx`: `X.docx` (oryginał, nigdy nie zapisywany), `X.asystent.docx` (kopia robocza, zapis atomowy), `X.asystent.session.json` (pola `docId, fileName, originalSha256, docRevision, mode, savedAt, changeReasons, commentMeta, decisions[], log[]`; `decisions[]` = `{id, timestamp, decidedBy, action: accept|reject|accept_all_by_author|reject_all_by_author, targetAuthor, count, changeIds, context?}`; `context` jest opcjonalne i dodane w R4g, patrz opis pliku sesji wyżej), `X.klient.docx`, `X.final.docx`. (2) Pole `verification` dokładnie wg 1.2, z regułą flagi cytowaną dosłownie w opisie narzędzi. (3) Osiem narzędzi MCP o dokładnych nazwach i parametrach z 1.3: `open_document`, `inspect_document`, `propose_edit`, `propose_insert_paragraph`, `propose_comment`, `run_legal_audit`, `apply_typography`, `save_working_copy`; odmowa = `{status:"rejected", reason:"nie zastosowano: …"}`; pole `author` w propozycji = odmowa. Zmiany kontraktu tylko addytywne i tylko za zgodą właściciela.
>
> **Najważniejsze wymagania (sekcja 2; wszystkie MUSI tam wymienione obowiązują).** Wierność: propozycja + odrzucenie = oryginał kanonicznie (przypisy, tabulatory, łamania, rysunki, wzory, format każdego fragmentu); komentarz nie zmienia przebiegów; gdy nie umiesz odtworzyć akapitu — odmawiasz z nazwą elementu, nie spłaszczasz. Cudze zmiany i komentarze (także bez autora i ze sprzecznymi autorami) bajt w bajt; edycja przecinająca je = odmowa. Eksport: Asystent → nazwisko prawnika we wszystkich częściach, daty zmian Asystenta obcięte do minuty, `w:rsid*` usunięte poza elementami innych autorów; eksport czysty zablokowany przy otwartych cudzych lub nierozstrzygalnych zmianach; przycisk aktywny ⇔ eksport się uda (te same funkcje). Skan wycieków zgłasza tylko to, czego nie było w oryginale; atrybut tożsamości (`author`/`initials`/`userId`) równy „Asystent” po złożeniu blokuje zawsze i jest pokazany z góry. Hub tylko na loopback, nic nie jest serwowane bez tokenu, token nie wydawany na sam `Origin`, MCP startuje z dowolnego katalogu. Zdania dla prawnika po polsku, każda liczba z jednostką, każde zdanie o wyniku ma test, który pada, gdy zdanie jest fałszywe.
>
> **Czego się wystrzegać (sekcja 3).** Każdy wiersz katalogu lekcji L-… jest przypadkiem akceptacyjnym. Szczególnie: L-A1* (spłaszczanie akapitu), L-A3 (pobieranie polskich nazw), L-A4 (cicha stara kopia), L-A5 (fałszywe blokady skanu), L-A6 (zatruty stan po błędzie), L-A10 (eksport czysty przyjmuje oflagowane zmiany bez śladu), L-A9 (odpowiedzi jako nie-wątki).
>
> **Testy (sekcja 4).** Przed kodem przygotuj fikstury FX-1…FX-5 zapisane w Microsoft Word i LibreOffice (treść syntetyczna). Testy T-01…T-32 są kryterium przyjęcia; T-02, T-03, T-04, T-05, T-06, T-07, T-13, T-14, T-18, T-20, T-21, T-32 muszą używać plików z prawdziwego edytora, nie generatora.
>
> **Zasady pracy.** Dane wyłącznie syntetyczne lub publiczne (BIP). Test-first: commit „Reproduce” (pada tylko nowy test), potem commit poprawki. Każdy commit osobno przechodzi testy i kontrolę typów. Recenzję robi model innej rodziny. Nie scalaj, nie wypychaj i nie usuwaj niczego bez zgody właściciela. Na koniec raport: SHA, liczba testów, wynik testu losowego, lista wymagań MUSI z testem dowodowym, lista rzeczy niesprawdzonych.

---

## Czego nie udało się ustalić ze źródeł

1. **Które pola pliku sesji Trop faktycznie czyta i czy Trop zapisuje do folderu sprawy.** W repozytorium LexDocx jest tylko strona LexDocx; `dziennik.jsonl` Tropu jest wymieniony jako odpowiednik (`docs/ADR-001-docx-engine.md:23`), bez formatu. Repozytorium `trop-v2` nie było źródłem tej specyfikacji (poza cytatami w `docs/review/wyglad-trop.md`). Styki z Tropem sprawdzono dotąd tylko testami jednostkowymi (`docs/review/meldunek-przegladu.md:140`).
2. **Kto po stronie Trop wypełnia `verifications` i przez jaki kanał** (agent przekazuje je w parametrach narzędzi — to wynika z kodu; czy Trop ma własnego klienta MCP — nie wynika).
3. **Wynik ręcznego sprawdzenia w Microsoft Word** (`docs/review/word-lista.md`): plik `docs/review/word-wynik.md` nie istnieje przy `cca2e15`; formatowanie po scaleniu akapitów i ping-pong nie są potwierdzone (`docs/review/meldunek-przegladu.md:137`).
4. **Decyzja właściciela do podjęcia (WYC-04):** czy wzorce w tekście dokumentu (`w:t`) mają blokować eksport, czy tylko ostrzegać z potwierdzeniem. Zasada Z3 i AUDYT A5 wskazują różne kierunki dla tekstu dopisanego w sesji.
5. **Nowy rodzaj wpisu dziennika „przyjęto przy eksporcie”** (DEC-04): nazwa wartości `action` wymaga uzgodnienia z Tropem.
6. **Licencje i stan utrzymania eigenpal docx-editor i safe-docx** — nie występują w źródłach; kolumny w 5.2 pozostawiono puste. SuperDoc (AGPL-3.0) i WordCraft (MIT/Apache-2.0) tylko według ADR-001 i PRD, bez sprawdzenia plików `LICENSE`.
7. **Docelowe liczby wydajności poza „< 1 s” z PRD** (WYD-02…08) — propozycja autora specyfikacji, nie decyzja właściciela.
8. **Lista rejestrów `registry`** — pochodzi z kodu; nie wiadomo, czy Trop planuje kolejne (np. ISAP, KIO). Dopisanie byłoby zmianą addytywną.
9. **Runda Y nie jest scalona**; jej opis (RUNDA-Y) i testy (`src/hub/inline-fidelity.test.ts` w worktree) odnoszą się do commitu `71f991d`, nie do `main`.
10. **Zachowanie Worda dla komentarza bez zakotwiczenia (A9) i nieistniejącego stylu (A14)** — audyt ocenił z XML, nie z Worda.
