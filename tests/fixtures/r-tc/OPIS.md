# Fikstury R-TC (syntetyczne, generowane deterministycznie)

Katalog dokumentuje pochodzenie i zawartość syntetycznych fikstur `.docx` dla rundy **R-TC** (przypadki **TC-01** do **TC-14** z tabeli w archiwalnym wywiadzie WordCraft, poza publicznym repozytorium).

## Pochodzenie i zasady

- **Brak nieprzejrzystych binariów:** wszystkie pliki `.docx` powstają deterministycznie w czasie testu z czytelnego kodu TypeScript w [`tests/helpers/r-tc-fixtures.ts`](../../helpers/r-tc-fixtures.ts) (stała data wpisów ZIP `2026-01-01T00:00:00Z`, stały poziom kompresji DEFLATE `6`).
- **Dane w 100% syntetyczne:** zero realnych umów i zero danych osobowych. Jedyne dozwolone imiona/role stron to **„Jan Kowalski”**, **„Anna Nowak”** i **„Prawnik”** (oraz techniczny autor **`Asystent`** tam, gdzie przypadek testuje wprost artefakty asystenta LexDocx).
- **Weryfikacja determinizmu:** test w [`tests/acceptance/r-tc-wordcraft.test.ts`](../../acceptance/r-tc-wordcraft.test.ts) potwierdza, że dwukrotne wygenerowanie każdej fikstury daje identyczny skrót SHA-256, a wszystkie nieuszkodzone fikstury bazowe przechodzą `checkPackage` z wynikiem 0 znalezisk.

## Wykaz fikstur

| Przypadek | Generator w `tests/helpers/r-tc-fixtures.ts` | Co buduje |
|---|---|---|
| **TC-01** | `buildTc01Fixtures()` | Para A/B z rozwiniętymi tagami `<w:trackRevisions></w:trackRevisions>` i `<w:compatSetting ...></w:compatSetting>` w `word/settings.xml`. |
| **TC-02** | `buildTc02Fixtures()` | Para A/B z tabelą 2×2; w B komentarz w komórce `(1,1)` (Jan Kowalski) + odpowiedź (Anna Nowak) z `w15:paraIdParent` w `word/commentsExtended.xml` + zmiana akapitu w treści głównej. |
| **TC-03** | `buildTc03Fixtures()` | Para A/B (zwykła oraz zagnieżdżona) z tabelą 1×2, gdzie druga komórka zawiera `<w:sdt><w:sdtContent><w:p>…</w:p></w:sdtContent></w:sdt>` ze zmianą „14 dni” → „30 dni”. |
| **TC-04** | `buildTc04Fixtures()` | Para A/B z kolizją `word/media/image1.png` (dwa różne poprawne 1×1 PNG), kolizją `w:numId="1"` w `word/numbering.xml` oraz kolizją `w:styleId="Klauzula"` w `word/styles.xml`. |
| **TC-05** | `buildTc05Fixtures()` | Para A/B z tabelą 5×3 (harmonogram płatności); w B zmieniona kwota w jednej komórce (`10 000 PLN` → `12 500 PLN`) i dopisany jeden wiersz (`Rata 5`). |
| **TC-06** | `buildTc06Fixture()` | Czysta syntetyczna umowa (Jan Kowalski / Anna Nowak) pod testy wątków komentarzy i odpowiedzi w `folio` i `ooxml`. |
| **TC-07** | `buildTc07Fixtures()` | Cztery warianty zagnieżdżonej zmiany `<w:ins>…<w:del>…</w:del>…</w:ins>`: dwóch autorów (Jan Kowalski + Anna Nowak), ten sam autor `Asystent`, ten sam autor `Prawnik` oraz wariant czysty (`w:ins` zawierający wyłącznie `w:del`). |
| **TC-08** | `buildTc08Fixture()` | Polska umowa z 3 akapitami stylu `ParagrafUmowy` dziedziczącego `w:numPr` (`§ %1`) przez `w:basedOn="ParagrafBazowy"` z `word/styles.xml` (bez bezpośredniego `w:numPr` w akapicie), z odesłaniami do `§ 2` i błędnego `§ 9`. |
| **TC-09** | `buildTc09Fixture()` | Tabela z wierszem `w:gridBefore w:val="1"`, scaleniem pionowym `w:vMerge` (`restart` + kontynuacja) i zagnieżdżoną tabelą 2×2. |
| **TC-10** | `buildTc10Fixtures()` | Dwa warianty z komentarzami zakotwiczonymi w `word/header1.xml` i `word/footnotes.xml`: autor `Asystent` oraz autor `Prawnik` (do oznaczenia jako wewnętrzny). |
| **TC-11** | `buildTc11Fixtures()` | Dwa warianty z czcionką `KancelariaCustomSans` (`<w:altName w:val="Calibri"/>` w `word/fontTable.xml`), polskimi diakrytykami (`ąćęłńóśźżĄĆĘŁŃÓŚŹŻ`) i symbolem `§`: z prostym polem `PAGE` oraz z zagnieżdżonym polem `IF`/`PAGE`. |
| **TC-12** | `buildTc12Fixture()` | Dokument stresowy: 2 000 stylów (łańcuchy `basedOn` o głębokości 16), 1 000 definicji `numbering.xml`, 200 akapitów i 500 zmian śledzonych (`Asystent` i `Anna Nowak`). |
| **TC-13** | `buildTc13Fixtures()` | Dwie celowo uszkodzone fikstury kalibracyjne (wg `EVIDENCE.md` z WordCraft): zduplikowane `w:comment w:id="1"` oraz niezbalansowane pole `w:fldChar` (`begin` bez `end`). |
| **TC-14** | *(brak `.docx` — mock transportu MCP)* | Test jednostkowy klienta `src/mcp/hub-call.ts` / `stdio-server.ts` z zamockowanym `fetch` (zerwanie połączenia po wysłaniu mutacji). |

## Opcjonalna wyrocznia `wordcraft-cli validate`

Plik [`tests/helpers/wordcraft-oracle.ts`](../../helpers/wordcraft-oracle.ts) udostępnia opcjonalne sprawdzenie plików wyjściowych LexDocx za pomocą `wordcraft-cli validate --json` (58 reguł OOXML, licencja `MIT OR Apache-2.0`). Test wyroczni jest domyślnie pomijany; aby go włączyć lokalnie:

```bash
LEX_WORDCRAFT_CLI=/sciezka/do/wordcraft-cli npx tsx --test tests/acceptance/r-tc-wordcraft.test.ts
```
