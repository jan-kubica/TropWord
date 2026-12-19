# TropWord Legal Design v0 — standard typografii i struktury dokumentów

> **Dokument żywy.** Definiuje standard **Legal Design v0** dla nowych pism i umów tworzonych w **TropWord** (przycisk **Nowy dokument** oraz praca z asystentem AI w trybie **Własny projekt**).
>
> Ostatnia aktualizacja: 2026-12-19 (doprecyzowano rozmiar kroju ramki „Wyjaśnienie”: `9,5 pt` dla Calibri/Cambria i `10 pt` dla Times New Roman; wcześniej, 2026-12-11: v0: dwa poziomy `classic-clean` i `light legal design`, 3 profile czcionek w 100% zgodne z Wordem i eksportem PDF, 4 szablony startowe OOXML).
>
> **Źródła i inspiracja:** [WorldCC Contract Design Pattern Library](https://contract-design.worldcc.foundation) (Stefania Passera, Helena Haapio; open-source) oraz [commercial-legal-pl](https://github.com/apiotrowski-afk/commercial-legal-pl/blob/main/references/legal-design.md) (Apache 2.0).

---

## 1. Złota granica: własne projekty vs umowy od klienta

- **Własne dokumenty od zera (`Nowy dokument` / tryb `Własny projekt`):** stosujemy standard **TropWord Legal Design v0**.
- **Recenzja dokumentu przysłanego przez klienta (`Recenzja umowy`):** **nigdy** nie narzucamy naszego szablonu ani czcionki — zachowujemy oryginalny wygląd, style i strukturę OOXML pliku kontrahenta.

Legal design w TropWord **nie jest „malowaniem umów”**. To zdyscyplinowana typografia, przejrzysta hierarchia i wybrane klocki ułatwiające czytanie biznesowi oraz sądowi — bez utraty powagi dokumentu prawnego.

---

## 2. Dwa poziomy projektu dokumentu

### Poziom 0 (domyślny): `classic-clean`
Stosowany do pism, wezwań, krótszych umów i standardowych projektów:
- jedna spójna rodzina czcionki w całym dokumencie (włącznie z nagłówkiem, stopką i tabelami),
- marginesy **2,5 cm** ze wszystkich stron, interlinia **1,25**, odstęp **6 pt** po każdym akapicie, tekst główny justowany,
- subtelne dolne obramowanie (`#808080`, `1 pt`) pod tytułem dokumentu (`Heading1`) i (`#808080`, `0,75 pt`) pod tytułami paragrafów (`Heading2`, np. `§ 1. Przedmiot Umowy`) — zapisane bezpośrednio w definicjach stylów `word/styles.xml`,
- tabele z lekkimi, jasnoszarymi liniami (`#CCCCCC`, `0,5 pt`) i delikatnym tłem nagłówka (`#F5F5F5`) zamiast ciężkiej „kratki zeszytu”,
- poprawna polska typografia (`„…”`, pauza `—`, twarde spacje po spójnikach).

### Poziom 1 (selektywny): `light legal design`
Uruchamiamy, gdy spełniony jest **co najmniej jeden** warunek:
- umowa ma **powyżej 3–5 stron** i czyta ją osoba biznesowa (nie tylko dział prawny),
- umowa reguluje **wieloetapowy proces** (wdrożenie, harmonogram odbiorów, rozliczenia etapowe),
- dokument będzie **używany operacyjnie** przez zespoły,
- klient prosi wprost o przejrzysty, „user-friendly” projekt.

Dodatkowe klocki w `light legal design` (w 100% natywny OOXML, bez SmartArt):
1. **Tabela „Kluczowe warunki” (Summarizing)** na początku umowy — 2 kolumny (`Parametr` | `Ustalenie`), jasnoszare linie `#CCCCCC`, charakter czysto informacyjny (wiążąca jest treść paragrafów).
2. **Tabela harmonogramu / ról** zamiast obiektów SmartArt (zwykła tabela OOXML działa identycznie w MS Wordzie, WordCraft, TropWord i eksporcie PDF).
3. **Ramka „Wyjaśnienie” (Explainer box)** — opcjonalnie przy technicznie złożonych klauzulach (tabela 1×1 z lewym akcentem `#808080`, lekko zmniejszonym krojem kursywą — `9,5 pt` przy Calibri i Cambrii, `10 pt` przy Times New Roman — i nagłówkiem *Wyjaśnienie (charakter informacyjny)*).

---

## 3. Profile czcionek TropWord (0 ostrzeżeń w Wordzie i PDF)

Wszystkie 3 profile są w 100% obecne w MS Word (Windows/macOS) **oraz** mają metrycznie identyczne odpowiedniki wbudowane w `@stll/folio-fonts` (`src/core/pdf-fonts.ts`), więc **eksport `.final.pdf` przechodzi z 0 ostrzeżeniami o podmianie czcionek** i bez przesunięcia podziału stron:

| Profil w `+ Nowy dokument` | Czcionka OOXML | Metryka 1:1 w TropWord / PDF | Rozmiar (treść / § / tytuł) | Kiedy wybrać |
|---|---|---|---|---|
| **Nowoczesny (domyślny)** | **Calibri** | `Carlito` | `11 pt` / `12 pt Bold` / `16 pt Bold` | Umowy B2B, IT, NDA, ugody, `light legal design` |
| **Szeryfowy (Trop)** | **Cambria** | `Caladea` | `11 pt` / `12 pt Bold` / `16 pt Bold` | Dłuższe umowy, opinie prawne, elegancki skład redakcyjny |
| **Klasyczny / Sądowy** | **Times New Roman** | `Tinos` | `12 pt` / `12 pt Bold` / `15 pt Bold` | Pisma procesowe do sądów, wezwania, klienci tradycyjni |

---

## 4. Cztery szablony startowe (`+ Nowy dokument`)

1. **Umowa B2B — Light Legal Design** (`contract_light`) — tytuł + podtytuł + 2-kolumnowa tabela *Kluczowe warunki* + komparycja Stron + `§ 1`–`§ 3` z liniami pod nagłówkami + tabela harmonogramu + blok podpisów.
2. **Umowa B2B — Classic-Clean** (`contract_clean`) — tytuł + podtytuł + komparycja Stron + `§ 1`–`§ 3` z liniami pod nagłówkami + blok podpisów (bez tabeli podsumowującej).
3. **Pismo / Wezwanie** (`letter`) — miejscowość i data po prawej, oznaczenie nadawcy i adresata, tytuł `Heading1` z dolną linią, przejrzyste akapity (`§ 1`–`§ 2`) i blok podpisu.
4. **Pusty dokument** (`blank`) — czysta kartka A4 z kompletem stylów TropWord Legal Design v0 (`Normal`, `Heading1`, `Heading2`, `ListParagraph`), gotowa do pisania od pierwszego zdania.

Każdy nowy dokument otwiera się od razu w trybie **`Własny projekt`** (bez śladów zmian, z paskiem `Aa Formatuj`).

---

## 5. Pięć pytań przed zredagowaniem dokumentu (także dla Asystenta AI)

1. Czy umowa ma > 5 stron → zaplanuj nagłówki `Heading2` (`§ X. Tytuł`), żeby spis treści i Konspekt (`⌘\`) działały automatycznie.
2. Czy biznes potrzebuje widzieć parametry od razu → wybierz **Umowa B2B — Light Legal Design** z tabelą *Kluczowe warunki*.
3. Czy umowa opisuje etapy / role → użyj prostej tabeli harmonogramu zamiast ściany tekstu (bez SmartArt).
4. Czy klauzula jest technicznie złożona → dodaj krótkie 2–3-zdaniowe *Wyjaśnienie* informacyjne.
5. Czy wszystkie odesłania (`§ X ust. Y`), definicje pisane Wielką Literą i cytowane przepisy są spójne → uruchom **Audyt** przed wysłaniem (i zweryfikuj cytaty przepisów).

---

## 6. Zasady redakcji dla Asystenta AI (współpraca przez MCP)

Pisząc lub poprawiając dokument w TropWord:
- **KTO / CO / KIEDY / JAK:** każde zobowiązanie wskazuje zdefiniowaną Stronę (powtarzaj podmiot zamiast zaimków *„ten”*, *„jego”*), konkretną czynność, ścisły termin (np. `7 dni kalendarzowych` zamiast samego *„niezwłocznie”*) i formę/kanał doręczenia.
- **Wyróżnienia z umiarem:** pogrubienie rezerwuj dla **kwot, dat, terminów i numerów rachunków**. Jeśli wszystko jest pogrubione, nic nie jest wyróżnione.
- **Zero antywzorców:** żadnych emoji, żadnych kolorowych schematów w treści normatywnej, żadnych „comic contracts”, żadnej łaciny w klauzulach (terminy łacińskie zostawiamy wyłącznie w komentarzach analitycznych).
- **Weryfikacja źródeł (ekosystem MCP):** dla maksymalnego bezpieczeństwa obok lokalnego serwera MCP `tropword` warto podpiąć zewnętrzne serwery open-source [legal-cite-pl](https://github.com/apiotrowski-afk/legal-cite-pl) (aktualne brzmienie przepisów z Sejmu ELI / EUR-Lex → pole `verification`) oraz [krs-verify](https://github.com/apiotrowski-afk/krs-verify) (weryfikacja danych stron i reprezentacji z KRS / Białej Listy VAT).
