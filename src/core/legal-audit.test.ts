import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {
  applyPolishTypographyToText,
  applyTypographyToDocument,
  detectLegalCitations,
  formatVerificationDisplay,
  isVerificationOpen,
  runLegalAudit,
  trackedChangePlaceholder,
  verificationFlagDescription,
} from './legal-audit';
import { buildSampleBipContractModel, buildSampleItContractModel } from './sample-contracts';

test('detectLegalCitations finds Polish statutory articles, acts, and court case signatures', () => {
  const text =
    'Na mocy art. 471 k.c. oraz art. 74 ust. 4 u.p.a.p.p., z uwzględnieniem wyroku SN II CSK 123/22 i ustawa z dnia 4 lutego 1994 r. o prawie autorskim.';
  const cites = detectLegalCitations(text);
  assert.ok(cites.some((c) => c.includes('art. 471 k.c.')));
  assert.ok(cites.some((c) => c.includes('II CSK 123/22')));
  assert.ok(cites.some((c) => c.toLowerCase().includes('ustawa z dnia 4 lutego 1994')));
});

test('runLegalAudit detects undefined capitalized term, unused definition, party variant mismatch, broken § ref and missing annex', () => {
  const model = buildSampleItContractModel();
  const report = runLegalAudit(model);

  assert.ok(report.summary.definitions >= 2, 'Expected definition findings');
  assert.ok(report.summary.crossRefs >= 2, 'Expected broken cross-ref findings');
  assert.ok(report.summary.citations >= 1, 'Expected citation findings');
  assert.ok(report.summary.openVerificationFlags >= 1, 'Expected open verification flags');

  assert.ok(
    report.findings.some((f) => f.category === 'definitions' && f.title.includes('Kod Źródłowy')),
    'Should detect undefined mid-sentence capitalized term Kod Źródłowy'
  );
  assert.ok(
    report.findings.some(
      (f) => f.category === 'definitions' && f.title.includes('Okres Gwarancji')
    ),
    'Should detect unused definition Okres Gwarancji'
  );
  assert.ok(
    report.findings.some(
      (f) => f.category === 'definitions' && f.title.includes('Zamawiający / Zleceniodawca')
    ),
    'Should detect Zamawiający vs Zleceniodawca mismatch'
  );
  assert.ok(
    report.findings.some((f) => f.category === 'cross_refs' && f.title.includes('§ 8 ust. 2')),
    'Should detect non-existent § 8 ust. 2'
  );
  assert.ok(
    report.findings.some((f) => f.category === 'cross_refs' && f.title.includes('Załącznik nr 3')),
    'Should detect missing Załącznik nr 3'
  );
});

test('applyPolishTypographyToText applies NBSP, Polish quotes, and en-dashes', () => {
  const input = 'W umowie z dnia 1 maja 2026 r. kwota 100 zł - zwana "Kwotą" w § 2 ust. 1.';
  const out = applyPolishTypographyToText(input);
  assert.ok(out.includes('„Kwotą”'));
  assert.ok(out.includes(' – '));
  assert.ok(out.includes('100\u00A0zł'));
  assert.ok(out.includes('§\u00A02'));
  assert.ok(out.includes('z\u00A0dnia'));
});

test('applyTypographyToDocument enforces safety lock on full_clean_no_track_changes in review mode', () => {
  const model = buildSampleItContractModel();
  model.mode = 'review';

  const blocked = applyTypographyToDocument(model, 'full_clean_no_track_changes');
  assert.equal(blocked.status, 'rejected');
  assert.match(blocked.reason || '', /Blokada bezpieczeństwa/);

  const allowedNewOnly = applyTypographyToDocument(model, 'new_changes_only');
  assert.equal(allowedNewOnly.status, 'applied');

  model.mode = 'draft';
  const allowedDraft = applyTypographyToDocument(model, 'full_clean_no_track_changes');
  assert.equal(allowedDraft.status, 'applied');
});

test('ADR-043 cross-ref audit reports exact counts for Word auto-numbered (<w:numPr>) sections without false errors', () => {
  const bip = buildSampleBipContractModel();
  const report = runLegalAudit(bip, ['cross_refs']);

  // BIP contract has 3 § references pointing to auto-numbered headings (§ 2 ust. 1, § 3 ust. 2, § 3 ust. 1)
  // plus 1 genuine missing annex reference (Załącznik nr 4)
  assert.equal(report.crossRefSummary.uncheckedAutoNumberedCount, 3);
  assert.equal(report.crossRefSummary.checkedReferences, 1);
  assert.equal(report.crossRefSummary.brokenReferences, 1);
  assert.match(
    report.crossRefSummary.summarySentence,
    /Liczba sprawdzonych wystąpień: 1.*liczba wystąpień pominiętych z powodu numeracji automatycznej Worda: 3\./
  );

  // Zero false-positive error findings on § references when paragraphs use <w:numPr>
  const falseBrokenSections = report.findings.filter(
    (f) => f.category === 'cross_refs' && f.severity === 'error' && f.title.includes('§')
  );
  assert.equal(falseBrokenSections.length, 0);

  // All 3 skipped auto-numbered references are surfaced as clickable items
  const clickableSkipped = report.findings.filter((f) => f.isAutoNumberedUnchecked);
  assert.equal(clickableSkipped.length, 3);
  assert.ok(clickableSkipped.every((f) => f.anchorId.startsWith('p_')));

  // Missing Załącznik nr 4 is still caught as a real error
  assert.ok(
    report.findings.some(
      (f) => f.category === 'cross_refs' && f.severity === 'error' && f.title.includes('Załącznik nr 4')
    )
  );
});

test('Trop verification rules: empty checks vs not_found vs not_checked vs all found', () => {
  const empty = {
    citation: { kind: 'act' as const, text: 'art. 471 k.c.' },
    checks: [],
    words: '',
  };
  assert.equal(isVerificationOpen(empty), true);
  assert.equal(formatVerificationDisplay(empty), 'do sprawdzenia: nic nie sprawdzono');

  const notFound = {
    citation: { kind: 'ruling' as const, text: 'II CSK 123/22' },
    checks: [
      { check: 'register' as const, registry: 'SAOS' as const, status: 'found' as const },
      { check: 'quotation' as const, status: 'not_found' as const },
    ],
    words: 'sygnatura znaleziona w SAOS; cytat nieznaleziony w zapisanym tekście',
  };
  assert.equal(isVerificationOpen(notFound), true);
  assert.equal(
    formatVerificationDisplay(notFound),
    'sygnatura znaleziona w SAOS; cytat nieznaleziony w zapisanym tekście'
  );

  const notChecked = {
    citation: { kind: 'act' as const, text: 'art. 484 § 2 k.c.' },
    checks: [{ check: 'register' as const, registry: 'ELI' as const, status: 'not_checked' as const }],
    words: 'ELI nieodpytane (brak połączenia)',
  };
  assert.equal(isVerificationOpen(notChecked), true);

  const fullyVerified = {
    citation: { kind: 'act' as const, text: 'art. 471 k.c.' },
    checks: [
      { check: 'register' as const, registry: 'ELI' as const, status: 'found' as const },
      { check: 'quotation' as const, status: 'checked_found' as const },
    ],
    words: 'przepis potwierdzony w ELI; cytat zgodny',
  };
  assert.equal(isVerificationOpen(fullyVerified), false);
});


test('F9 reports uncheckable subsection and annex occurrences with reasons and ignores unrelated numbered lists', () => {
  const model = buildSampleItContractModel();
  const paragraph = (i: number, text: string, numbered = false) => ({
    kind: 'paragraph' as const, anchorId: `p_${i}`, style: 'Normal' as const,
    hasAutoNumbering: numbered, numId: numbered ? '9' : undefined, ilvl: numbered ? 0 : undefined,
    segments: [{ id: String(i), type: 'text' as const, text }],
  });
  model.blocks = [
    paragraph(1, '§ 1. Treść'),
    paragraph(2, 'Zwykły element listy', true),
    paragraph(3, '§ 1 stosuje się odpowiednio. Zob. § 1 ust. 99, § 1 ust. 99, § 999 i Załącznik nr 99.'),
  ];
  const { crossRefSummary, findings } = runLegalAudit(model, ['cross_refs']);
  assert.deepEqual(crossRefSummary, {
    totalReferencesFound: 5, checkedReferences: 2, brokenReferences: 1,
    uncheckedReferences: 3, uncheckedAutoNumberedCount: 0,
    summarySentence: 'Audyt policzył wystąpienia odesłań. Liczba sprawdzonych wystąpień: 2, liczba wystąpień z niezgodnością: 1, liczba niesprawdzonych wystąpień: 3, w tym liczba wystąpień pominiętych z powodu numeracji automatycznej Worda: 0.',
  });
  assert.deepEqual(findings.map(({ description }) => description), [
    'W § 1 nie wykryto jawnej numeracji ustępów, z którą kod mógłby porównać odesłanie.',
    'W § 1 nie wykryto jawnej numeracji ustępów, z którą kod mógłby porównać odesłanie.',
    'W wykrytym jawnym nagłówku paragrafu nie znaleziono § 999.',
    'Kod nie wykrył pozycji wykazu załączników, z którymi mógłby porównać odesłanie.',
  ]);
  assert.ok(findings.every((finding) => finding.anchorId === 'p_3'));
});

test('F9 automatic section findings describe the detected numbering without claiming a particular target exists', () => {
  const report = runLegalAudit(buildSampleBipContractModel(), ['cross_refs']);
  const automatic = report.findings.filter((finding) => finding.isAutoNumberedUnchecked);
  assert.equal(automatic.length, 3);
  assert.equal(automatic[0].description, 'Nie wykryto jawnego nagłówka § 2. Wykryto akapity z numeracją Worda w formacie paragrafu (§). Kod nie wylicza numerów tych paragrafów.');
  assert.equal(report.findings.find((finding) => finding.severity === 'error')?.description,
    'W wykrytej pozycji wykazu załączników nie znaleziono nr 4 (wykryty numer załącznika: 1).');
});

test('G8 subsection and annex findings use the correct forms for 0, 1, 2, 5, 12 and 22 numbers', () => {
  for (const count of [0, 1, 2, 5, 12, 22]) {
    const model = buildSampleItContractModel();
    const numbers = Array.from({ length: count }, (_, index) => index + 1);
    const texts = [
      '§ 1. Treść',
      ...numbers.map((number) => `${number}. Zapis`),
      ...numbers.map((number) => `Załącznik nr ${number} – Treść`),
      'Zob. § 1 ust. 99 i Załącznik nr 99.',
    ];
    model.blocks = texts.map((text, index) => ({
      kind: 'paragraph', anchorId: `p_${index}`, style: 'Normal',
      segments: [{ id: String(index), type: 'text', text }],
    }));
    const { findings } = runLegalAudit(model, ['cross_refs']);
    const list = numbers.join(', ');
    const expected = count === 0 ? [
      'W § 1 nie wykryto jawnej numeracji ustępów, z którą kod mógłby porównać odesłanie.',
      'Kod nie wykrył pozycji wykazu załączników, z którymi mógłby porównać odesłanie.',
    ] : [
      `W § 1 nie wykryto jawnego ust. 99 (${count === 1 ? 'wykryty numer ustępu' : 'wykryte numery ustępów'}: ${list}).`,
      count === 1
        ? 'W wykrytej pozycji wykazu załączników nie znaleziono nr 99 (wykryty numer załącznika: 1).'
        : `W wykrytych pozycjach wykazu załączników nie znaleziono nr 99 (wykryte numery załączników: ${list}).`,
    ];
    assert.deepEqual(findings.map(({ description }) => description), expected, `Liczba numerów: ${count}`);
  }
});

test('H1 verification flag clears only when every check has the positive status for its kind', () => {
  const citation = { kind: 'act' as const, text: 'art. 471 k.c.' };
  const words = '  Własne słowa weryfikatora.\n\t';
  const positive = new Set(['register:found', 'quotation:checked_found', 'in_force:in_force']);
  const kinds = ['register', 'quotation', 'in_force', 'future'] as const;
  const statuses = [
    'found', 'not_found', 'mismatch', 'not_checkable', 'not_checked', 'checked_found',
    'in_force', 'repealed', 'unknown', 'not-found', 'checked-found', 'future', undefined,
  ];
  for (const kind of kinds) {
    for (const status of statuses) {
      const open = isVerificationOpen({
        citation, words, checks: [{ check: kind, status, registry: 'ELI' } as never],
      });
      assert.equal(open, !positive.has(`${kind}:${status}`), `${kind}:${String(status)}`);
      assert.equal(formatVerificationDisplay({
        citation, words, checks: [{ check: kind, status, registry: 'ELI' } as never],
      }), words, `${kind}:${String(status)} words`);
    }
  }
  assert.equal(isVerificationOpen({ citation, words, checks: [{ check: 'register' } as never] }), true);
  assert.equal(isVerificationOpen({
    citation, words: '', checks: [
      { check: 'register', registry: 'ELI', status: 'found' },
      { check: 'quotation', status: 'checked_found' },
      { check: 'in_force', status: 'in_force' },
    ],
  }), false);
  for (const checks of [
    [
      { check: 'register', registry: 'ELI', status: 'found' },
      { check: 'in_force', status: 'repealed' },
    ],
    [
      { check: 'register', registry: 'ELI', status: 'checked_found' },
      { check: 'in_force', status: 'in_force' },
    ],
    [
      { check: 'quotation', status: 'found' },
      { check: 'in_force', status: 'in_force' },
    ],
    [
      { check: 'in_force', status: 'found' },
    ],
    [
      { check: 'register', registry: 'SAOS', status: 'in_force' },
    ],
  ] as const) {
    assert.equal(isVerificationOpen({ citation, words, checks: checks as never }), true, JSON.stringify(checks));
  }
  const empty = { citation, checks: [], words };
  assert.equal(isVerificationOpen(empty), true);
  assert.equal(formatVerificationDisplay(empty), `do sprawdzenia: nic nie sprawdzono\n${words}`);
  assert.equal(formatVerificationDisplay({ citation, checks: [], words: '' }), 'do sprawdzenia: nic nie sprawdzono');
  assert.equal(
    verificationFlagDescription,
    'Flaga „do sprawdzenia” znika tylko wtedy, gdy lista checks ma długość większą od 0 i każde sprawdzenie ma stan dodatni swojego rodzaju: register → found, quotation → checked_found, in_force → in_force. Inny stan, brak stanu albo nieznany rodzaj zostawia flagę. Pole words jest pokazywane dosłownie.'
  );
  const mcp = fs.readFileSync(new URL('../mcp/stdio-server.ts', import.meta.url), 'utf8');
  assert.match(mcp, /\.describe\(verificationFlagDescription\)/);
  assert.match(mcp, /cytowania prawne\)\. \$\{verificationFlagDescription\}/);
});

test('F10 verification closes only for recognized positive check kinds and preserves words after the empty-check message', () => {
  const base = { citation: { kind: 'act' as const, text: 'art. 471 k.c.' }, words: '', checks: [] };
  assert.equal(isVerificationOpen({
    ...base, checks: [{ check: 'quotation', status: 'checked_found' }],
  }), false);
  assert.equal(isVerificationOpen({
    ...base, checks: [{ check: 'in_force', status: 'in_force' }],
  }), false);
  for (const check of [
    { check: 'in_force', status: 'found' },
    { check: 'future', status: 'found' },
    { check: 'quotation', status: 'found' },
    { check: 'register', status: 'future' },
  ]) assert.equal(isVerificationOpen({ ...base, checks: [check as never] }), true);
  assert.equal(formatVerificationDisplay({ ...base, checks: [{ check: 'future', status: 'found' } as never] }),
    'Nierozpoznany rodzaj sprawdzenia.');
  const words = '  Uwaga autora.\n\t';
  assert.equal(formatVerificationDisplay({ ...base, words }), `do sprawdzenia: nic nie sprawdzono\n${words}`);
  assert.equal(formatVerificationDisplay({
    ...base, words: '  ', checks: [{ check: 'in_force', status: 'unknown' }],
  }), '  ');
});

test('J7 a missing section heading is described for 0, 1 and at least 2 detected headings', () => {
  const paragraph = (anchorId: string, text: string, numbered = false) => ({
    kind: 'paragraph' as const,
    anchorId,
    style: 'Normal' as const,
    segments: [{ id: anchorId, type: 'text' as const, text }],
    hasAutoNumbering: numbered,
    numId: numbered ? '1' : undefined,
    ilvl: numbered ? 0 : undefined,
    numberingLevelText: numbered ? '§ %1.' : undefined,
    numberingStart: numbered ? 1 : undefined,
  });
  const descriptions = (blocks: ReturnType<typeof paragraph>[]) => {
    const model = buildSampleItContractModel();
    model.blocks = blocks;
    return runLegalAudit(model, ['cross_refs']).findings.map((finding) => finding.description);
  };
  assert.deepEqual(descriptions([
    paragraph('p_001', 'Pierwszy', true),
    paragraph('p_002', 'Drugi', true),
    paragraph('p_003', 'Zob. § 5.'),
  ]), [
    'Nie wykryto jawnego nagłówka paragrafu, z którym kod mógłby porównać odesłanie do § 5.',
  ]);
  assert.deepEqual(descriptions([
    paragraph('p_001', '§ 1. Postanowienia ogólne.'),
    paragraph('p_002', 'Zob. § 9.'),
  ]), [
    'W wykrytym jawnym nagłówku paragrafu nie znaleziono § 9.',
  ]);
  assert.deepEqual(descriptions([
    paragraph('p_001', '§ 1. Postanowienia.'),
    paragraph('p_002', '§ 2. Wynagrodzenie.'),
    paragraph('p_003', 'Zob. § 9.'),
  ]), [
    'W wykrytych jawnych nagłówkach paragrafów nie znaleziono § 9.',
  ]);
});

test('J8 an empty insertion is not described as a deletion without replacement text', () => {
  const deletion = 'Usunięcie fragmentu bez tekstu zastępczego';
  assert.equal(trackedChangePlaceholder({ kind: 'delete', newText: '' }), deletion);
  assert.equal(trackedChangePlaceholder({ kind: 'edit', newText: '' }), undefined);
  assert.equal(trackedChangePlaceholder({ kind: 'insert_paragraph', newText: '' }), undefined);
  assert.equal(trackedChangePlaceholder({ kind: 'delete', newText: 'Zastępstwo' }), undefined);
  assert.equal(trackedChangePlaceholder({ kind: 'delete', newText: '', partName: 'word/footer1.xml' }), undefined);
});

test('K8 a verified citation still matches after a non-breaking space, and a prototype status stays open', () => {
  const model = buildSampleItContractModel();
  model.blocks = [{
    kind: 'paragraph',
    anchorId: 'p_001',
    style: 'Normal',
    segments: [{ id: '1', type: 'text', text: 'Odpowiedzialność według art.\u00A0471 k.c. pozostaje.' }],
    verifications: [{
      citation: { kind: 'act', text: 'art. 471 k.c.' },
      checks: [{ check: 'in_force', status: 'in_force' }],
      words: 'Sprawdzono w ISAP.',
    }],
  }];
  const finding = runLegalAudit(model, ['citations']).findings.find((item) => item.category === 'citations');
  assert.equal(finding?.description, 'Sprawdzono w ISAP.');
  assert.equal(finding?.needsVerification, false);
  assert.equal(isVerificationOpen({
    citation: { kind: 'act', text: 'art. 471 k.c.' },
    words: '',
    checks: [{ check: 'toString', status: Object.prototype.toString } as never],
  }), true);
});

test('DeepSeek QA P1-3 & P2-3: two-word Polish definitions (incl. 3-letter first word) match without false findings and hidden runs are ignored', () => {
  const model = buildSampleItContractModel();
  model.blocks = [
    {
      kind: 'paragraph',
      anchorId: 'p_001',
      style: 'Normal',
      segments: [{
        id: '1',
        type: 'text',
        text: '„Wykonawca” – oznacza stronę; „Kod Źródłowy” – oznacza kod dostarczony przez Wykonawcę; „Klucz Dostępowy” – oznacza token dostępu.',
      }],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_002',
      style: 'Normal',
      segments: [
        { id: '2', type: 'text', text: 'Wykonawca przekaże Kod Źródłowy oraz Klucz Dostępowy w dniu 1 marca 2026 r.' },
        { id: '3', type: 'text', text: ' Termin Ukryty - "cudzysłów" wynosi 7 dni.', hidden: true },
      ],
    },
  ];
  const report = runLegalAudit(model, ['definitions', 'pre_send']);
  const defTitles = report.findings.filter((f) => f.category === 'definitions').map((f) => f.title);
  assert.deepEqual(defTitles, [], `Unexpected definition findings: ${defTitles.join(', ')}`);
  const preSendTitles = report.findings.filter((f) => f.category === 'pre_send').map((f) => f.title);
  assert.equal(
    preSendTitles.some((title) => /cudzysłów|półpauz/i.test(title)),
    false,
    `Hidden run leaked into pre_send typography audit: ${preSendTitles.join(', ')}`,
  );
});

test('Polish odmiana & real definition styles: dual aliases, unquoted glossary, -ej/-ym/-ość/-cja stems, and lowercase sp. z o.o.', () => {
  const model = buildSampleItContractModel();
  model.blocks = [
    {
      kind: 'paragraph',
      anchorId: 'p_001',
      style: 'Normal',
      segments: [{
        id: '1',
        type: 'text',
        text: '1. Alfa Beta Polska sp. z o.o. z siedzibą w Warszawie, ul. Aleje Testowe 181B, 05-800 Pruszków, XIII Wydział Gospodarczy KRS, reprezentowaną przez Ewę Marię Testową (dalej „Spółka” lub „Zamawiający”) oraz Gamma Delta sp z o.o., ul. Jana Pawła Próbnego 33C/59, reprezentowaną przez Tomasza Adama Próbnego oraz Pawła Karola Przykładowego (dalej lub „Wykonawca”).',
      }],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_002',
      style: 'Normal',
      segments: [{
        id: '2',
        type: 'text',
        text: 'Wcześniej Strony zawarły umowę (“Umowa Usługowa”), a teraz opisują zasady dla Spółki i każdej ze Stron.',
      }],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_003',
      style: 'Normal',
      segments: [{
        id: '3',
        type: 'text',
        text: 'Usługi – łącznie czynności realizowane przez Wykonawcę.',
      }],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_004',
      style: 'Normal',
      segments: [{
        id: '4',
        type: 'text',
        text: 'Promocja – akcja marketingowa objęta regulaminem.',
      }],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_005',
      style: 'Normal',
      segments: [{
        id: '5',
        type: 'text',
        text: 'Gwarancja Satysfakcji – wydłużona możliwość testowania produktu.',
      }],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_006',
      style: 'Normal',
      segments: [{
        id: '6',
        type: 'text',
        text: 'Zobowiązania z Umowy Usługowej dotyczą Usług Wykonawcy, Zamawiającego, Promocji oraz Gwarancji Satysfakcji dla Spółki; w sprawach nieuregulowanych stosuje się przepisy o Kodeksie Cywilnym, a każda ze stron chroni drugą Stronę.',
      }],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_007',
      style: 'Normal',
      segments: [{
        id: '7',
        type: 'text',
        text: 'Niezdefiniowany termin Aktywnej Kampanii i Aktywnych Kampanii powinien zgłosić się tylko raz.',
      }],
    },
  ];
  const report = runLegalAudit(model, ['definitions']);
  const defTitles = report.findings.filter((f) => f.category === 'definitions').map((f) => f.title);
  assert.deepEqual(
    defTitles,
    ['Niezdefiniowany termin: „Aktywnej Kampanii” (2×)'],
    `Expected only 1 deduplicated undefined term with count, got: ${defTitles.join(', ')}`,
  );
});

test('cross-ref audit recognises dotless § headings (standalone "§ 1" and short title "§1 Definicje") without treating sentences as headings', () => {
  const model = buildSampleItContractModel();
  const para = (id: string, text: string) => ({
    kind: 'paragraph' as const,
    anchorId: id,
    style: 'Normal' as const,
    segments: [{ id, type: 'text' as const, text }],
  });
  model.blocks = [
    para('p_001', '§1 Definicje'),
    para('p_002', '1. Terminy użyte w umowie mają znaczenie ustalone poniżej.'),
    para('p_003', '§ 2'),
    para('p_004', '1. Strony realizują umowę zgodnie z § 1 ust. 1 oraz § 2 ust. 1.'),
    para('p_005', '§ 1 stosuje się również do spraw opisanych w § 99.'),
  ];
  const { crossRefSummary, findings } = runLegalAudit(model, ['cross_refs']);
  // § 1 ust. 1 (checked), § 2 ust. 1 (checked), § 1 at start of sentence p_005 (checked), § 99 (broken)
  assert.equal(crossRefSummary.totalReferencesFound, 4);
  assert.equal(crossRefSummary.checkedReferences, 4);
  assert.equal(crossRefSummary.brokenReferences, 1);
  assert.equal(crossRefSummary.uncheckedReferences, 0);
  assert.equal(findings.length, 1);
  assert.match(findings[0].title, /§ 99/);
});

test('detectLegalCitations preserves full statute title without mid-word truncation and strips trailing clause connectors', () => {
  const text =
    'Na podstawie ustawy z dnia 25 sierpnia 2006 r. o bezpieczeństwie żywności i żywienia wraz z przepisami wykonawczymi.';
  const cites = detectLegalCitations(text);
  assert.deepEqual(cites, ['ustawy z dnia 25 sierpnia 2006 r. o bezpieczeństwie żywności i żywienia']);
});

test('pre_send placeholder audit skips pure signature lines above party labels while still catching real blank fields', () => {
  const model = buildSampleItContractModel();
  model.blocks = [
    {
      kind: 'paragraph',
      anchorId: 'p_001',
      style: 'Normal',
      segments: [{ id: '1', type: 'text', text: 'Umowę zawarto w dniu _____________ w Łodzi i wpisano do Krajowego Rejestru Sądowego.' }],
    },
    {
      kind: 'table',
      tableId: 'tbl_1',
      rows: [
        {
          rowIndex: 0,
          cells: [
            {
              anchorId: 'tbl_1_r0_c0',
              rowIndex: 0,
              colIndex: 0,
              paragraphs: [
                { kind: 'paragraph', anchorId: 'p_sig_1', style: 'Normal', segments: [{ id: 's1', type: 'text', text: '_______________________' }] },
                { kind: 'paragraph', anchorId: 'p_sig_2', style: 'Normal', segments: [{ id: 's2', type: 'text', text: 'Zleceniodawca' }] },
              ],
            },
            {
              anchorId: 'tbl_1_r0_c1',
              rowIndex: 0,
              colIndex: 1,
              paragraphs: [
                { kind: 'paragraph', anchorId: 'p_sig_3', style: 'Normal', segments: [{ id: 's3', type: 'text', text: '_______________________' }] },
                { kind: 'paragraph', anchorId: 'p_sig_4', style: 'Normal', segments: [{ id: 's4', type: 'text', text: 'Zleceniobiorca' }] },
              ],
            },
          ],
        },
      ],
    },
  ];
  const report = runLegalAudit(model, ['pre_send', 'definitions']);
  const placeholders = report.findings.filter((f) => f.ruleId === 'placeholder');
  assert.deepEqual(placeholders.map((f) => f.anchorId), ['p_001']);
  const undefDefs = report.findings.filter((f) => f.category === 'definitions');
  assert.equal(undefDefs.length, 0, `Expected Łódź & Krajowy Rejestr Sądowy ignored, got: ${undefDefs.map((d) => d.title).join(', ')}`);
});

test('signal redesign: annex headings with dot/standalone/do Umowy, def_var minority warning, def_undef info, and stable fingerprints', () => {
  const model = buildSampleItContractModel();
  model.mode = 'review';
  const para = (id: string, text: string) => ({
    kind: 'paragraph' as const,
    anchorId: id,
    stableId: `pid_${id}`,
    style: 'Normal' as const,
    segments: [{ id, type: 'text' as const, text }],
  });
  model.blocks = [
    para('p_001', 'Załącznik nr 1. Harmonogram prac'),
    para('p_002', 'Załącznik nr 2'),
    para('p_003', 'Załącznik nr 3 do Umowy'),
    para('p_004', 'Wykonawca realizuje zadania zgodnie z Załącznikiem nr 1, Załącznikiem nr 2 oraz Załącznikiem nr 3.'),
    para('p_005', 'Wykonawca odpowiada za terminowość; Wykonawca przekazuje raport, a Zleceniobiorca potwierdza odbiór dla Klienta.'),
    para('p_006', 'W treści pojawia się Pojedynczy wyraz oraz Powtarzany i ponownie Powtarzany.'),
  ];
  const r1 = runLegalAudit(model);
  const r2 = runLegalAudit(model);

  // All 3 annex headings recognized -> 0 broken annex errors
  assert.equal(r1.crossRefSummary.brokenReferences, 0);
  assert.equal(r1.crossRefSummary.checkedReferences, 3);

  // def_var: Zleceniobiorca (1×) vs Wykonawca (3×) -> warning anchored at p_005; stray Klient does NOT error
  const variants = r1.findings.filter((f) => f.ruleId === 'def_variant');
  assert.equal(variants.length, 1);
  assert.equal(variants[0].severity, 'warning');
  assert.equal(variants[0].anchorId, 'p_005');
  assert.match(variants[0].title, /Zleceniobiorca.*1×.*Wykonawca.*3×/);

  // def_undef: info severity, single-word requires >= 2 occurrences (Pojedynczy skipped, Powtarzany kept)
  const undefs = r1.findings.filter((f) => f.ruleId === 'def_undefined');
  assert.deepEqual(undefs.map((f) => f.title), ['Niezdefiniowany termin: „Powtarzany” (2×)']);
  assert.equal(undefs[0].severity, 'info');

  // Determinism & Layer-1 seams: every finding has ruleId, stableId, and identical fingerprint across runs
  assert.ok(r1.findings.every((f) => Boolean(f.ruleId && f.fingerprint)));
  assert.deepEqual(r1.findings.map((f) => f.fingerprint), r2.findings.map((f) => f.fingerprint));
});

function auditTestPara(id: string, text: string) {
  return {
    kind: 'paragraph' as const,
    anchorId: id,
    style: 'Normal' as const,
    segments: [{ id: `s_${id}`, type: 'text' as const, text }],
  };
}

function auditTestTable(tableId: string, grid: string[][]) {
  return {
    kind: 'table' as const,
    tableId,
    rows: grid.map((cells, rowIndex) => ({
      rowIndex,
      cells: cells.map((text, colIndex) => ({
        anchorId: `${tableId}_r${rowIndex}_c${colIndex}`,
        rowIndex,
        colIndex,
        paragraphs: [auditTestPara(`${tableId}_r${rowIndex}c${colIndex}_p`, text)],
      })),
    })),
  };
}

test('placeholder audit skips signature tables and two-column "(1) … (2) …" rows but keeps genuine blank fields', () => {
  const model = buildSampleItContractModel();
  model.blocks = [
    auditTestPara('p_001', 'W dniu _____________ Strony zawarły umowę o współpracy.'),
    auditTestPara('p_002', 'Warszawa, _____________ 2023 r.'),
    auditTestPara('p_003', 'a. __________'),
    auditTestPara('p_004', 'b.___________'),
    auditTestPara('p_005', 'c, __________'),
    // Signature table: pure lines in row 0, party labels in row 1 (row-major order: line, line, label, label).
    auditTestTable('tbl_1', [
      ['____________________________________', '____________________________________'],
      ['Spółka', 'Producent'],
    ]),
    // Two-column signature row followed by labels one paragraph later.
    auditTestPara('p_006', '(1) ..............................................   (2) ..............................................'),
    auditTestPara('p_007', 'Dystrybutor            Licencjobiorca'),
    // A table pure line that is NOT followed by a party label stays a genuine blank.
    auditTestTable('tbl_2', [['__________', '__________'], ['Uwagi dodatkowe', 'Opis']]),
    // A two-column line without any label afterwards stays a genuine blank.
    auditTestPara('p_008', '(1) ........................ (2) ........................'),
    auditTestPara('p_009', 'Treść dalszych postanowień.'),
  ];
  const report = runLegalAudit(model, ['pre_send']);
  const flagged = report.findings.filter((f) => f.ruleId === 'placeholder').map((f) => f.anchorId);
  assert.deepEqual(flagged, ['p_001', 'p_002', 'p_003', 'p_004', 'p_005', 'tbl_2_r0c0_p', 'tbl_2_r0c1_p', 'p_008']);
});

test('definitions: hyphenated defined terms (Know-how, E-mail) are counted as used and never split into a bogus half-word', () => {
  const model = buildSampleItContractModel();
  model.blocks = [
    auditTestPara('p_001', '1. „Know-how” oznacza wiedzę techniczną Stron.'),
    auditTestPara('p_002', '2. „E-mail” oznacza adres poczty elektronicznej.'),
    auditTestPara('p_003', 'Strony zachowają poufność Know-how oraz informacji handlowych. Know-how nie może być ujawniane osobom trzecim.'),
    auditTestPara('p_004', 'Zawiadomienia przesyła się na E-mail Strony wskazany w nagłówku.'),
  ];
  const defs = runLegalAudit(model, ['definitions']).findings;
  assert.deepEqual(
    defs.map((f) => f.title),
    [],
    `Expected no definition findings for Know-how / E-mail, got: ${defs.map((f) => f.title).join(' | ')}`
  );

  // An undefined hyphenated term is reported as a whole, never as a truncated half-word.
  model.blocks = [
    auditTestPara('p_001', 'Dane przetwarza Sub-procesor wskazany w załączniku.'),
    auditTestPara('p_002', 'Odpowiedzialność za działania ponosi Sub-procesor w pełnym zakresie.'),
  ];
  const undef = runLegalAudit(model, ['definitions']).findings.filter((f) => f.ruleId === 'def_undefined');
  assert.equal(undef.length, 1);
  assert.match(undef[0].title, /„Sub-procesor” \(2×\)/);
});

test('definitions: Polish case endings -owi / -enie / -eniem / -eń collapse to the stem of the defined term', () => {
  const model = buildSampleItContractModel();
  model.blocks = [
    auditTestPara('p_001', '1. „Producent” oznacza podmiot wytwarzający towar.'),
    auditTestPara('p_002', '2. „Zamówienie” oznacza zlecenie na towar.'),
    auditTestPara('p_003', '3. „Bank” oznacza instytucję finansową.'),
    auditTestPara('p_004', 'Strony uzgadniają, że Producentowi przysługuje wynagrodzenie, a Bankowi zlecono przelew.'),
    auditTestPara('p_005', 'Realizacja Zamówieniem objętych dostaw następuje w terminie.'),
    auditTestPara('p_006', 'Zmiany nie dotyczą wcześniejszych Zamówień ani Zamówienia z aneksu.'),
  ];
  const defs = runLegalAudit(model, ['definitions']).findings;
  assert.deepEqual(
    defs.map((f) => f.title),
    [],
    `Expected Producentowi / Bankowi / Zamówieniem / Zamówień to count as usages, got: ${defs.map((f) => f.title).join(' | ')}`
  );
});

test('legal audit new regexes stay linear on very long letter and hyphen runs', () => {
  const model = buildSampleItContractModel();
  model.blocks = [
    auditTestPara('p_001', `kara umowna odszkodowan${'a'.repeat(50_000)}`),
    auditTestPara('p_002', `Strony ${'a-'.repeat(25_000)}a ustalają odszkodowanie ${'b'.repeat(50_000)}`),
    auditTestPara('p_003', `Dane ${'Know-how '.repeat(5_000)}`),
    auditTestPara('p_004', `${'_'.repeat(50_000)}`),
  ];
  const started = performance.now();
  runLegalAudit(model);
  const elapsed = performance.now() - started;
  assert.ok(elapsed < 1000, `audit of pathological input took ${elapsed.toFixed(0)} ms`);
});
