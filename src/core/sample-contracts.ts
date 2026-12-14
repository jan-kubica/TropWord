import JSZip from 'jszip';
import type { DocumentModel } from './types';
import { serializeModelToDocxBuffer } from './docx-model';

/**
 * Generates authentic Polish legal .docx sample contracts containing:
 * - multi-level numbering (§ 1 ust. 1 pkt 2 lit. a))
 * - tables with editable cells and Track Changes inside cells
 * - headers, footers, footnotes
 * - pre-existing Track Changes and threaded comments from opposing counsel
 * - realistic AI Track Changes from "Asystent" (including legal citations flagged "do sprawdzenia")
 * - intentional legal drafting inconsistencies so deterministic Legal Audit demonstrates real findings
 */
export function buildSampleItContractModel(): DocumentModel {
  const now = '2026-11-28T09:15:00.000Z';
  const oppDate = '2026-11-26T14:40:00.000Z';

  return {
    docId: 'sample_it',
    fileName: 'Umowa_wspolpracy_IT_2026.docx',
    originalPath: '',
    workingPath: '',
    sessionPath: '',
    originalSha256: '',
    docRevision: 1,
    mode: 'review',
    lastCheckpointAt: null,
    metadata: {
      title: 'Umowa o wdrożenie i rozwój oprogramowania',
      headerText: 'UMOWA O WDROŻENIE OPROGRAMOWANIA NR 14/IT/2026 — PROJEKT DO NEGOCJACJI',
      footerText: 'Strona 1 · Kancelaria Prawna · Poufne',
      creator: 'mec. Anna Nowak (Strona przeciwna)',
      lastModifiedBy: 'Asystent',
      footnotes: [
        {
          id: 'fn_1',
          author: 'Asystent',
          text: 'Przypis roboczy: sprawdzić limit kar umownych zgodnie z art. 484 § 2 k.c.',
        },
      ],
    },
    blocks: [
      {
        kind: 'paragraph',
        anchorId: 'p_001',
        style: 'Heading1',
        segments: [
          {
            id: 's_1',
            type: 'text',
            text: 'UMOWA O WDROŻENIE I ROZWÓJ OPROGRAMOWANIA NR 14/IT/2026',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_002',
        style: 'Normal',
        segments: [
          {
            id: 's_2',
            type: 'text',
            text: 'zawarta w dniu 1 grudnia 2026 r. w Warszawie pomiędzy: NordBaltic FinTech S.A. z siedzibą w Warszawie, wpisaną do rejestru przedsiębiorców KRS pod nr 0000841290, zwaną dalej „Zamawiającym”, a PolCode Systems Sp. z o.o. z siedzibą w Krakowie, wpisaną do KRS pod nr 0000612044, zwaną dalej „Wykonawcą”.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_003',
        style: 'Heading2',
        segments: [{ id: 's_3', type: 'text', text: '§ 1. Przedmiot Umowy i Definicje' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_004',
        style: 'ListParagraph',
        segments: [
          {
            id: 's_4',
            type: 'text',
            text: '1. Wykonawca zobowiązuje się do zaprojektowania, wytworzenia i wdrożenia systemu rozliczeniowego (dalej jako: „System”) oraz przekazania kompletnego Kod Źródłowy wraz z dokumentacją techniczną określoną w Załączniku nr 1.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_005',
        style: 'ListParagraph',
        segments: [
          {
            id: 's_5',
            type: 'text',
            text: '2. Przez „Okres Gwarancji” należy rozumieć 24 miesiące od daty podpisania bezusterkowego protokołu odbioru końcowego. W ramach przedmiotu Umowy Wykonawca realizuje: pkt 1) analizę przedwdrożeniową, pkt 2) lit. a) budowę modułu rozliczeń, lit. b) integrację z bramką płatniczą.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_006',
        style: 'Heading2',
        segments: [{ id: 's_6', type: 'text', text: '§ 2. Harmonogram i Wynagrodzenie' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_007',
        style: 'Normal',
        segments: [
          {
            id: 's_7a',
            type: 'text',
            text: '1. Zleceniodawca zapłaci Wykonawcy łączne Wynagrodzenie ryczałtowe w wysokości ',
          },
          {
            id: 's_7b',
            type: 'del',
            text: '240 000 zł netto',
            author: 'mec. Anna Nowak (Strona przeciwna)',
            date: oppDate,
            changeId: 'chg_opp_1',
            reason: 'Korekta kwoty ryczałtowej zgodnie z ofertą nr 4/2026',
          },
          {
            id: 's_7c',
            type: 'ins',
            text: '265 000 zł netto',
            author: 'mec. Anna Nowak (Strona przeciwna)',
            date: oppDate,
            changeId: 'chg_opp_1',
            reason: 'Korekta kwoty ryczałtowej zgodnie z ofertą nr 4/2026',
          },
          {
            id: 's_7d',
            type: 'text',
            text: ', płatne w transzach zgodnie z poniższym harmonogramem oraz warunkami odbioru z § 8 ust. 2.',
          },
        ],
      },
      {
        kind: 'table',
        tableId: 'tbl_0',
        caption: 'Harmonogram etapów i transz Wynagrodzenia',
        rows: [
          {
            rowIndex: 0,
            cells: [
              {
                anchorId: 'tbl_0.r_0.c_0',
                rowIndex: 0,
                colIndex: 0,
                isHeader: true,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_0.c_0.p_0',
                    style: 'Normal',
                    segments: [{ id: 't00', type: 'text', text: 'Etap' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_0.c_1',
                rowIndex: 0,
                colIndex: 1,
                isHeader: true,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_0.c_1.p_0',
                    style: 'Normal',
                    segments: [{ id: 't01', type: 'text', text: 'Zakres prac' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_0.c_2',
                rowIndex: 0,
                colIndex: 2,
                isHeader: true,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_0.c_2.p_0',
                    style: 'Normal',
                    segments: [{ id: 't02', type: 'text', text: 'Termin odbioru' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_0.c_3',
                rowIndex: 0,
                colIndex: 3,
                isHeader: true,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_0.c_3.p_0',
                    style: 'Normal',
                    segments: [{ id: 't03', type: 'text', text: 'Wynagrodzenie netto' }],
                  },
                ],
              },
            ],
          },
          {
            rowIndex: 1,
            cells: [
              {
                anchorId: 'tbl_0.r_1.c_0',
                rowIndex: 1,
                colIndex: 0,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_1.c_0.p_0',
                    style: 'Normal',
                    segments: [{ id: 't10', type: 'text', text: 'Etap I' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_1.c_1',
                rowIndex: 1,
                colIndex: 1,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_1.c_1.p_0',
                    style: 'Normal',
                    segments: [{ id: 't11', type: 'text', text: 'Analiza przedwdrożeniowa i projekt architektury' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_1.c_2',
                rowIndex: 1,
                colIndex: 2,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_1.c_2.p_0',
                    style: 'Normal',
                    segments: [{ id: 't12', type: 'text', text: '15 stycznia 2027 r.' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_1.c_3',
                rowIndex: 1,
                colIndex: 3,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_1.c_3.p_0',
                    style: 'Normal',
                    segments: [{ id: 't13', type: 'text', text: '65 000 zł' }],
                  },
                ],
              },
            ],
          },
          {
            rowIndex: 2,
            cells: [
              {
                anchorId: 'tbl_0.r_2.c_0',
                rowIndex: 2,
                colIndex: 0,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_2.c_0.p_0',
                    style: 'Normal',
                    segments: [{ id: 't20', type: 'text', text: 'Etap II' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_2.c_1',
                rowIndex: 2,
                colIndex: 1,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_2.c_1.p_0',
                    style: 'Normal',
                    segments: [{ id: 't21', type: 'text', text: 'Wytworzenie Systemu i testy integracyjne UAT' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_2.c_2',
                rowIndex: 2,
                colIndex: 2,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_2.c_2.p_0',
                    style: 'Normal',
                    segments: [
                      {
                        id: 't22a',
                        type: 'del',
                        text: '31 marca 2027 r.',
                        author: 'Asystent',
                        date: now,
                        changeId: 'chg_ai_tbl_1',
                        reason: 'Zapewnienie 14-dniowego bufora na testy bezpieczeństwa przed wdrożeniem produkcyjnym',
                      },
                      {
                        id: 't22b',
                        type: 'ins',
                        text: '14\u00A0kwietnia 2027\u00A0r.',
                        author: 'Asystent',
                        date: now,
                        changeId: 'chg_ai_tbl_1',
                        reason: 'Zapewnienie 14-dniowego bufora na testy bezpieczeństwa przed wdrożeniem produkcyjnym',
                      },
                    ],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_2.c_3',
                rowIndex: 2,
                colIndex: 3,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_2.c_3.p_0',
                    style: 'Normal',
                    segments: [{ id: 't23', type: 'text', text: '120 000 zł' }],
                  },
                ],
              },
            ],
          },
          {
            rowIndex: 3,
            cells: [
              {
                anchorId: 'tbl_0.r_3.c_0',
                rowIndex: 3,
                colIndex: 0,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_3.c_0.p_0',
                    style: 'Normal',
                    segments: [{ id: 't30', type: 'text', text: 'Etap III' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_3.c_1',
                rowIndex: 3,
                colIndex: 1,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_3.c_1.p_0',
                    style: 'Normal',
                    segments: [{ id: 't31', type: 'text', text: 'Wdrożenie produkcyjne i szkolenie zespołu' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_3.c_2',
                rowIndex: 3,
                colIndex: 2,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_3.c_2.p_0',
                    style: 'Normal',
                    segments: [{ id: 't32', type: 'text', text: '30 maja 2027 r.' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_3.c_3',
                rowIndex: 3,
                colIndex: 3,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_3.c_3.p_0',
                    style: 'Normal',
                    segments: [{ id: 't33', type: 'text', text: '80 000 zł' }],
                  },
                ],
              },
            ],
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_008',
        style: 'Heading2',
        segments: [{ id: 's_8', type: 'text', text: '§ 3. Prawa autorskie' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_009',
        style: 'ListParagraph',
        segments: [
          {
            id: 's_9a',
            type: 'text',
            text: '1. Z chwilą ',
          },
          {
            id: 's_9b',
            type: 'del',
            text: 'zapłaty całości Wynagrodzenia',
            author: 'Asystent',
            date: now,
            changeId: 'chg_ai_ip_1',
            reason:
              'Przeniesienie autorskich praw majątkowych przy odbiorze każdego etapu chroni Zamawiającego przed ryzykiem sporu przy końcowej transzy.',
            legalBasis: ['art. 74 ust. 4 ustawy o prawie autorskim', 'art. 471 k.c.'],
            needsVerification: true,
            detectedCitations: ['art. 471 k.c.'],
          },
          {
            id: 's_9c',
            type: 'ins',
            text: 'podpisania protokołu odbioru danego Etapu (zgodnie z\u00A0art.\u00A074 ust.\u00A04 u.p.a.p.p.)',
            author: 'Asystent',
            date: now,
            changeId: 'chg_ai_ip_1',
            reason:
              'Przeniesienie autorskich praw majątkowych przy odbiorze każdego etapu chroni Zamawiającego przed ryzykiem sporu przy końcowej transzy.',
            legalBasis: ['art. 74 ust. 4 u.p.a.p.p.', 'art. 471 k.c.'],
            needsVerification: true,
            detectedCitations: ['art. 74 ust. 4 u.p.a.p.p.', 'art. 471 k.c.'],
          },
          {
            id: 's_9d',
            type: 'text',
            text: ' Wykonawca przenosi na Zamawiającego całość autorskich praw majątkowych do utworów wytworzonych w ramach Systemu na wszystkich polach eksploatacji określonych w Załączniku nr 3.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_010',
        style: 'Heading2',
        segments: [{ id: 's_10', type: 'text', text: '§ 4. Odpowiedzialność i kary umowne' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_011',
        style: 'ListParagraph',
        segments: [
          {
            id: 's_11a',
            type: 'text',
            text: '1. Za każdy dzień zwłoki w realizacji danego Etapu Wykonawca zapłaci Zamawiającemu karę umowną w wysokości ',
          },
          {
            id: 's_11b',
            type: 'del',
            text: '0,5% łącznego Wynagrodzenia bez górnego limitu odpowiedzialności',
            author: 'Asystent',
            date: now,
            changeId: 'chg_ai_cap_1',
            reason:
              'Wprowadzenie rynkowego limitu odpowiedzialności i kar umownych zmniejsza ryzyko zakwestionowania klauzuli jako rażąco wygórowanej (art. 484 § 2 k.c.).',
            legalBasis: ['art. 484 § 2 k.c.', 'art. 471 k.c.'],
            needsVerification: true,
            detectedCitations: ['art. 484 § 2 k.c.', 'art. 471 k.c.'],
          },
          {
            id: 's_11c',
            type: 'ins',
            text: '0,2%\u00A0Wynagrodzenia za dany Etap, przy czym łączna suma kar umownych nie przekroczy 20%\u00A0łącznego Wynagrodzenia netto',
            author: 'Asystent',
            date: now,
            changeId: 'chg_ai_cap_1',
            reason:
              'Wprowadzenie rynkowego limitu odpowiedzialności i kar umownych zmniejsza ryzyko zakwestionowania klauzuli jako rażąco wygórowanej (art. 484 § 2 k.c.).',
            legalBasis: ['art. 484 § 2 k.c.', 'art. 471 k.c.'],
            needsVerification: true,
            detectedCitations: ['art. 484 § 2 k.c.', 'art. 471 k.c.'],
          },
          {
            id: 's_11d',
            type: 'text',
            text: '. Zamawiający może dochodzić odszkodowania uzupełniającego na zasadach ogólnych art. 471 k.c.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_012',
        style: 'ListParagraph',
        isNewTrackedParagraph: true,
        trackedAuthor: 'Asystent',
        trackedDate: now,
        trackedChangeId: 'chg_ai_fm_1',
        reason:
          'W pierwotnym projekcie brakowało klauzuli Siły Wyższej zabezpieczającej Strony przed niezawinionymi przestojami infrastruktury.',
        legalBasis: ['art. 471 k.c.'],
        needsVerification: true,
        segments: [
          {
            id: 's_12',
            type: 'ins',
            text: '2. Żadna ze Stron nie ponosi odpowiedzialności za niewykonanie lub nienależyte wykonanie zobowiązań spowodowane działaniem Siły Wyższej, pod warunkiem pisemnego powiadomienia drugiej Strony w\u00A0terminie 5\u00A0dni roboczych.',
            author: 'Asystent',
            date: now,
            changeId: 'chg_ai_fm_1',
            reason:
              'W pierwotnym projekcie brakowało klauzuli Siły Wyższej zabezpieczającej Strony przed niezawinionymi przestojami infrastruktury.',
            legalBasis: ['art. 471 k.c.'],
            needsVerification: true,
            detectedCitations: ['art. 471 k.c.'],
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_013',
        style: 'Heading2',
        segments: [{ id: 's_13', type: 'text', text: '§ 5. Postanowienia końcowe i Załączniki' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_014',
        style: 'ListParagraph',
        segments: [
          {
            id: 's_14',
            type: 'text',
            text: '1. W sprawach nieuregulowanych Umową stosuje się przepisy Kodeksu cywilnego. Spory rozstrzyga sąd właściwy dla siedziby Zamawiającego.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_015',
        style: 'ListParagraph',
        segments: [
          {
            id: 's_15',
            type: 'text',
            text: '2. Integralną część Umowy stanowią: 1. Załącznik nr 1 – Specyfikacja funkcjonalna Systemu; 2. Załącznik nr 2 – Umowa powierzenia przetwarzania danych (RODO).',
          },
        ],
      },
    ],
    comments: [
      {
        id: 'c_1',
        anchorId: 'p_007',
        quote: '265 000 zł netto',
        author: 'mec. Anna Nowak (Strona przeciwna)',
        initials: 'AN',
        date: oppDate,
        body: 'Zaktualizowaliśmy wycenę po rozszerzeniu integracji o drugą bramkę płatniczą zgodnie z mailem z 20.11.',
        category: 'question',
        replies: [
          {
            id: 'c_1_r1',
            author: 'Asystent',
            initials: 'AS',
            date: now,
            body: 'Zalecam weryfikację z biznesem, czy wzrost o 25 000 zł obejmuje również utrzymanie API w Etapie III (por. wyrok SN II CSK 123/22 w zakresie ryczałtu).',
            legalBasis: ['II CSK 123/22'],
            needsVerification: true,
            detectedCitations: ['II CSK 123/22'],
            verifications: [
              {
                citation: {
                  kind: 'ruling',
                  text: 'II CSK 123/22',
                  normalized: { court: 'SN', docket: 'II CSK 123/22' },
                },
                checks: [
                  {
                    check: 'register',
                    registry: 'SAOS',
                    status: 'found',
                    checked_at: now,
                  },
                  {
                    check: 'quotation',
                    status: 'not_found',
                  },
                ],
                words: 'sygnatura znaleziona w SAOS; cytat nieznaleziony w zapisanym tekście',
                verifier: {
                  name: 'trop-contract-example',
                  version: '0.1',
                },
              },
            ],
          },
        ],
      },
      {
        id: 'c_2',
        anchorId: 'p_009',
        quote: 'Załączniku nr 3',
        author: 'Asystent',
        initials: 'AS',
        date: now,
        body: 'Uwaga: § 3 ust. 1 odsyła do Załącznika nr 3 (pola eksploatacji), którego brak w wykazie załączników w § 5 ust. 2. Wymaga dopisania w treści umowy zgodnie z art. 41 ust. 2 u.p.a.p.p.',
        category: 'risk',
        legalBasis: ['art. 41 ust. 2 u.p.a.p.p.'],
        needsVerification: true,
        detectedCitations: ['art. 41 ust. 2 u.p.a.p.p.'],
        replies: [],
      },
    ],
  };
}

export function buildSampleNdaContractModel(): DocumentModel {
  const now = '2026-11-29T11:00:00.000Z';
  return {
    docId: 'sample_nda',
    fileName: 'Umowa_NDA_Kancelaria.docx',
    originalPath: '',
    workingPath: '',
    sessionPath: '',
    originalSha256: '',
    docRevision: 1,
    mode: 'review',
    lastCheckpointAt: null,
    metadata: {
      title: 'Umowa o zachowaniu poufności (NDA)',
      headerText: 'UMOWA O ZACHOWANIU POUFNOŚCI (WZAJEMNA NDA)',
      footerText: 'Dokument poufny · Kancelaria Prawna',
      creator: 'mec. Piotr Wiśniewski',
      lastModifiedBy: 'mec. Piotr Wiśniewski',
    },
    blocks: [
      {
        kind: 'paragraph',
        anchorId: 'p_001',
        style: 'Heading1',
        segments: [{ id: 'n_1', type: 'text', text: 'UMOWA O ZACHOWANIU POUFNOŚCI (NDA)' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_002',
        style: 'Heading2',
        segments: [{ id: 'n_2', type: 'text', text: '§ 1. Definicja Informacji Poufnych' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_003',
        style: 'ListParagraph',
        segments: [
          {
            id: 'n_3',
            type: 'text',
            text: '1. Przez „Informacje Poufne” Strony rozumieją wszelkie nieujawnione do wiadomości publicznej informacje techniczne, handlowe, finansowe i organizacyjne, w tym stanowiące tajemnicę przedsiębiorstwa w rozumieniu ustawa z dnia 16 kwietnia 1993 r. o zwalczaniu nieuczciwej konkurencji.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_004',
        style: 'Heading2',
        segments: [{ id: 'n_4', type: 'text', text: '§ 2. Okres obowiązywania i kara umowna' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_005',
        style: 'ListParagraph',
        segments: [
          {
            id: 'n_5a',
            type: 'text',
            text: '1. Obowiązek zachowania poufności trwa przez ',
          },
          {
            id: 'n_5b',
            type: 'del',
            text: 'okres bezterminowy',
            author: 'Asystent',
            date: now,
            changeId: 'chg_nda_1',
            reason: 'Zobowiązanie bezterminowe podlega wypowiedzeniu (art. 365(1) k.c.) — zalecany stały okres 5 lat.',
            legalBasis: ['art. 365 k.c.'],
            needsVerification: true,
            detectedCitations: ['art. 365 k.c.'],
          },
          {
            id: 'n_5c',
            type: 'ins',
            text: 'okres 5\u00A0lat od dnia rozwiązania lub wygaśnięcia współpracy',
            author: 'Asystent',
            date: now,
            changeId: 'chg_nda_1',
            reason: 'Zobowiązanie bezterminowe podlega wypowiedzeniu (art. 365(1) k.c.) — zalecany stały okres 5 lat.',
            legalBasis: ['art. 365 k.c.'],
            needsVerification: true,
            detectedCitations: ['art. 365 k.c.'],
          },
          {
            id: 'n_5d',
            type: 'text',
            text: '. Naruszenie poufności skutkuje karą umowną w wysokości 50 000 zł za każdy przypadek naruszenia zgodnie z § 4 ust. 1.',
          },
        ],
      },
      {
        kind: 'table',
        tableId: 'tbl_0',
        caption: 'Osoby upoważnione do odbioru Informacji Poufnych',
        rows: [
          {
            rowIndex: 0,
            cells: [
              {
                anchorId: 'tbl_0.r_0.c_0',
                rowIndex: 0,
                colIndex: 0,
                isHeader: true,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_0.c_0.p_0',
                    style: 'Normal',
                    segments: [{ id: 'nt00', type: 'text', text: 'Strona' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_0.c_1',
                rowIndex: 0,
                colIndex: 1,
                isHeader: true,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_0.c_1.p_0',
                    style: 'Normal',
                    segments: [{ id: 'nt01', type: 'text', text: 'Osoba kontaktowa' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_0.c_2',
                rowIndex: 0,
                colIndex: 2,
                isHeader: true,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_0.c_2.p_0',
                    style: 'Normal',
                    segments: [{ id: 'nt02', type: 'text', text: 'Kanał przekazywania' }],
                  },
                ],
              },
            ],
          },
          {
            rowIndex: 1,
            cells: [
              {
                anchorId: 'tbl_0.r_1.c_0',
                rowIndex: 1,
                colIndex: 0,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_1.c_0.p_0',
                    style: 'Normal',
                    segments: [{ id: 'nt10', type: 'text', text: 'Strona Ujawniająca' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_1.c_1',
                rowIndex: 1,
                colIndex: 1,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_1.c_1.p_0',
                    style: 'Normal',
                    segments: [{ id: 'nt11', type: 'text', text: 'Dyrektor Finansowy' }],
                  },
                ],
              },
              {
                anchorId: 'tbl_0.r_1.c_2',
                rowIndex: 1,
                colIndex: 2,
                paragraphs: [
                  {
                    kind: 'paragraph',
                    anchorId: 'tbl_0.r_1.c_2.p_0',
                    style: 'Normal',
                    segments: [{ id: 'nt12', type: 'text', text: 'Szyfrowany Data Room' }],
                  },
                ],
              },
            ],
          },
        ],
      },
    ],
    comments: [],
  };
}

/**
 * Public BIP-style procurement contract fixture (PRD review pkt 1 & pkt 3):
 * Uses synthetic public-sector template text (zero client data) with genuine
 * Word automatic numbering (<w:numPr> + word/numbering.xml) so the ADR-043
 * cross-reference audit can demonstrate exact reporting of checked vs. skipped
 * auto-numbered references without false alarms.
 */
export function buildSampleBipContractModel(): DocumentModel {
  const now = '2026-11-30T10:20:00.000Z';
  const oppDate = '2026-11-27T15:10:00.000Z';

  return {
    docId: 'sample_bip',
    fileName: 'Wzor_BIP_Zamowienie_Publiczne_2026.docx',
    originalPath: '',
    workingPath: '',
    sessionPath: '',
    originalSha256: '',
    docRevision: 1,
    mode: 'review',
    lastCheckpointAt: null,
    metadata: {
      title: 'Wzór umowy BIP — Usługa utrzymania infrastruktury (PZP)',
      headerText: 'WZÓR UMOWY BIP NR ZP/2026/11 — ZAMÓWIENIE PUBLICZNE (BEZ DANYCH KLIENTÓW)',
      footerText: 'Wzór publiczny BIP · Test Ping-Pong OOXML',
      creator: 'Urząd Zamówień (Wzór BIP)',
      lastModifiedBy: 'Asystent',
    },
    blocks: [
      {
        kind: 'paragraph',
        anchorId: 'p_001',
        style: 'Heading1',
        segments: [
          {
            id: 'b_1',
            type: 'text',
            text: 'WZÓR UMOWY NR ZP/2026/11 O ŚWIADCZENIE USŁUG UTRZYMANIA SYSTEMU (BIP)',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_002',
        style: 'Heading2',
        hasAutoNumbering: true,
        numId: '1',
        ilvl: 0,
        numberingLevelText: '§ %1.',
        segments: [{ id: 'b_2', type: 'text', text: 'Przedmiot Umowy' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_003',
        style: 'ListParagraph',
        hasAutoNumbering: true,
        numId: '1',
        ilvl: 1,
        segments: [
          {
            id: 'b_3',
            type: 'text',
            text: 'Wykonawca zobowiązuje się do świadczenia usług utrzymania i wsparcia technicznego zgodnie z opisem przedmiotu zamówienia (OPZ) oraz zasadami odbioru opisanymi w § 2 ust. 1 i § 3 ust. 2.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_004',
        style: 'Heading2',
        hasAutoNumbering: true,
        numId: '1',
        ilvl: 0,
        numberingLevelText: '§ %1.',
        segments: [{ id: 'b_4', type: 'text', text: 'Procedura odbioru i SLA' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_005',
        style: 'ListParagraph',
        hasAutoNumbering: true,
        numId: '1',
        ilvl: 1,
        segments: [
          {
            id: 'b_5a',
            type: 'text',
            text: 'Czas reakcji na błąd krytyczny wynosi ',
          },
          {
            id: 'b_5b',
            type: 'del',
            text: '4 godziny robocze',
            author: 'Biuro Prawne Zamawiającego',
            date: oppDate,
            changeId: 'chg_bip_opp_1',
            reason: 'Skrócenie czasu reakcji zgodnie z wymogiem ciągłości działania urzędu.',
          },
          {
            id: 'b_5c',
            type: 'ins',
            text: '2 godziny zegarowe',
            author: 'Biuro Prawne Zamawiającego',
            date: oppDate,
            changeId: 'chg_bip_opp_1',
            reason: 'Skrócenie czasu reakcji zgodnie z wymogiem ciągłości działania urzędu.',
          },
          {
            id: 'b_5d',
            type: 'text',
            text: ' od zgłoszenia w systemie serwisowym, pod rygorem naliczenia kary z § 3 ust. 1 oraz odniesienia do Załącznika nr 4.',
          },
        ],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_006',
        style: 'Heading2',
        hasAutoNumbering: true,
        numId: '1',
        ilvl: 0,
        numberingLevelText: '§ %1.',
        segments: [{ id: 'b_6', type: 'text', text: 'Kary umowne i waloryzacja (art. 439 PZP)' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_007',
        style: 'ListParagraph',
        hasAutoNumbering: true,
        numId: '1',
        ilvl: 1,
        segments: [
          {
            id: 'b_7a',
            type: 'text',
            text: 'Łączna maksymalna wysokość kar umownych nie może przekroczyć ',
          },
          {
            id: 'b_7b',
            type: 'del',
            text: '40% wynagrodzenia brutto',
            author: 'Asystent',
            date: now,
            changeId: 'chg_bip_ai_1',
            reason: 'Urealnienie limitu kar umownych zgodnie z art. 436 pkt 3 PZP.',
            legalBasis: ['art. 436 pkt 3 p.z.p.'],
            needsVerification: true,
            detectedCitations: ['art. 436 pkt 3 p.z.p.'],
          },
          {
            id: 'b_7c',
            type: 'ins',
            text: '20%\u00A0wynagrodzenia netto (art.\u00A0436 pkt\u00A03 p.z.p.)',
            author: 'Asystent',
            date: now,
            changeId: 'chg_bip_ai_1',
            reason: 'Urealnienie limitu kar umownych zgodnie z art. 436 pkt 3 PZP.',
            legalBasis: ['art. 436 pkt 3 p.z.p.'],
            needsVerification: true,
            detectedCitations: ['art. 436 pkt 3 p.z.p.'],
          },
          {
            id: 'b_7d',
            type: 'text',
            text: '. Integralną część umowy stanowi Załącznik nr 1 – Opis Przedmiotu Zamówienia.',
          },
        ],
      },
    ],
    comments: [
      {
        id: 'c_bip_1',
        anchorId: 'p_005',
        quote: '2 godziny zegarowe',
        author: 'Biuro Prawne Zamawiającego',
        initials: 'BP',
        date: oppDate,
        body: 'Wymóg wynika z polityki bezpieczeństwa KRI.',
        category: 'risk',
        replies: [],
      },
    ],
  };
}

/**
 * Upgrades legacy `[reply:<id>] ` demo comment markers into native Word threaded comments
 * (`w14:paraId` in `word/comments.xml` + `w15:paraIdParent` in `word/commentsExtended.xml`)
 * so the Folio comments sidebar renders threaded replies cleanly without literal `[reply:1]`.
 */
async function upgradeDemoCommentsToWordThreads(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const commentsFile = zip.file('word/comments.xml');
  if (!commentsFile) return bytes;
  const originalCommentsXml = await commentsFile.async('string');
  if (!originalCommentsXml.includes('[reply:')) return bytes;

  const commentIdToParaId = new Map<string, string>();
  const extendedRows: Array<{ paraId: string; parentCommentId?: string }> = [];
  let seq = 0;

  let upgradedCommentsXml = originalCommentsXml.replace(
    /<w:comments\b([^>]*)>/,
    (match, attrs: string) =>
      /xmlns:w14=/.test(attrs)
        ? match
        : `<w:comments${attrs} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">`,
  );

  upgradedCommentsXml = upgradedCommentsXml.replace(
    /<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g,
    (_full, attrs: string, inner: string) => {
      seq += 1;
      const paraId = (0x10000000 + seq).toString(16).toUpperCase();
      const idMatch = /\bw:id="([^"]+)"/.exec(attrs);
      const commentId = idMatch?.[1] ?? String(seq);
      commentIdToParaId.set(commentId, paraId);

      let parentCommentId: string | undefined;
      const cleanedInner = inner.replace(
        /(<w:t\b[^>]*>)\s*\[reply:([^\]]+)\]\s*/,
        (_tFull, openTag: string, parentId: string) => {
          parentCommentId = parentId;
          return openTag;
        },
      );
      extendedRows.push({ paraId, parentCommentId });

      const withParaId = cleanedInner.replace(
        /<w:p(\s|>)/,
        (_pMatch, suffix: string) => `<w:p w14:paraId="${paraId}"${suffix}`,
      );
      return `<w:comment${attrs}>${withParaId}</w:comment>`;
    },
  );

  const extendedXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">` +
    extendedRows
      .map(({ paraId, parentCommentId }) => {
        const parentParaId = parentCommentId ? commentIdToParaId.get(parentCommentId) : undefined;
        return parentParaId
          ? `<w15:commentEx w15:paraId="${paraId}" w15:paraIdParent="${parentParaId}" w15:done="0"/>`
          : `<w15:commentEx w15:paraId="${paraId}" w15:done="0"/>`;
      })
      .join('') +
    `</w15:commentsEx>`;

  zip.file('word/comments.xml', upgradedCommentsXml);
  zip.file('word/commentsExtended.xml', extendedXml);

  const relsFile = zip.file('word/_rels/document.xml.rels');
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    if (!relsXml.includes('commentsExtended.xml')) {
      zip.file(
        'word/_rels/document.xml.rels',
        relsXml.replace(
          '</Relationships>',
          `<Relationship Id="rIdCommentsExtended" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>`,
        ),
      );
    }
  }

  const ctFile = zip.file('[Content_Types].xml');
  if (ctFile) {
    const ctXml = await ctFile.async('string');
    if (!ctXml.includes('/word/commentsExtended.xml')) {
      zip.file(
        '[Content_Types].xml',
        ctXml.replace(
          '</Types>',
          `<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/></Types>`,
        ),
      );
    }
  }

  return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export async function generateSampleDocxBytes(): Promise<
  Array<{ fileName: string; bytes: Uint8Array }>
> {
  const itBytes = await upgradeDemoCommentsToWordThreads(
    await serializeModelToDocxBuffer(buildSampleItContractModel()),
  );
  const ndaBytes = await serializeModelToDocxBuffer(buildSampleNdaContractModel());
  const bipBytes = await serializeModelToDocxBuffer(buildSampleBipContractModel());
  return [
    { fileName: 'Umowa_wspolpracy_IT_2026.docx', bytes: itBytes },
    { fileName: 'Umowa_NDA_Kancelaria.docx', bytes: ndaBytes },
    { fileName: 'Wzor_BIP_Zamowienie_Publiczne_2026.docx', bytes: bipBytes },
  ];
}
