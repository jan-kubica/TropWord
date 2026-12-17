import test from 'node:test';
import assert from 'node:assert/strict';
import { parseDocxBuffer } from './docx-model';
import { runLegalAudit } from './legal-audit';
import { buildSampleItContractModel } from './sample-contracts';
import {
  buildLeaseAndValidDamagesDocx,
  buildPreSendAuditDocx,
  buildStyleNumberedContractDocx,
} from '../../tests/helpers/r-aud-pl-fixtures';

test('R-AUD-PL-5 (TC-08): style-inherited w:numPr via styles.xml and w:basedOn is recognised for § cross-reference audit', async () => {
  const bytes = await buildStyleNumberedContractDocx();
  const model = await parseDocxBuffer(bytes, { docId: 'tc08', fileName: 'tc08-style-numbering.docx' });

  const paras = model.blocks.filter((b) => b.kind === 'paragraph');
  // p_002, p_004, p_006 use style ParagrafUmowy -> basedOn BazowyParagraf -> numId=1, ilvl=0 (§ %1.)
  assert.equal(paras[1].hasAutoNumbering, true, 'ParagrafUmowy heading 1 should inherit auto-numbering');
  assert.equal(paras[1].numberingLevelText, '§ %1.', 'ParagrafUmowy heading 1 should resolve numberingLevelText');
  assert.equal(paras[3].hasAutoNumbering, true, 'ParagrafUmowy heading 2 should inherit auto-numbering');
  assert.equal(paras[5].hasAutoNumbering, true, 'ParagrafUmowy heading 3 should inherit auto-numbering');
  // p_007 cancels inherited numbering with <w:numId w:val="0"/>
  assert.equal(paras[6].hasAutoNumbering, false, 'numId="0" must suppress inherited style numbering');

  const report = runLegalAudit(model, ['cross_refs']);
  // § 2 is within the 3 auto-numbered sections -> info (isAutoNumberedUnchecked), NOT error
  assert.equal(report.crossRefSummary.uncheckedAutoNumberedCount, 1);
  assert.equal(
    report.findings.some((f) => f.category === 'cross_refs' && f.severity === 'error' && f.title.includes('§ 2')),
    false,
    '§ 2 must not produce a false broken-reference error'
  );
  // § 9 is outside the 3 auto-numbered sections -> genuine error
  assert.equal(report.crossRefSummary.brokenReferences, 1);
  assert.equal(
    report.findings.some((f) => f.category === 'cross_refs' && f.severity === 'error' && f.title.includes('§ 9')),
    true,
    '§ 9 must still be reported as broken reference'
  );
});

test('R-AUD-PL-1: detects leftover Polish template placeholders with paragraph anchors and short why, without false positives', async () => {
  const bytes = await buildPreSendAuditDocx();
  const model = await parseDocxBuffer(bytes, { docId: 'presend', fileName: 'presend.docx' });
  const report = runLegalAudit(model);

  const placeholders = report.findings.filter(
    (f) => (f.category as string) === 'pre_send' && (f as { ruleId?: string }).ruleId === 'placeholder'
  );
  assert.ok(placeholders.length >= 2, `Expected placeholder findings on p_002 and p_003, got ${placeholders.length}`);
  assert.ok(placeholders.some((f) => f.anchorId === 'p_002'), 'Should anchor placeholder finding on p_002');
  assert.ok(placeholders.some((f) => f.anchorId === 'p_003'), 'Should anchor placeholder finding on p_003');
  assert.ok(placeholders.every((f) => f.severity === 'warning'), 'Placeholder findings should be warning');
  assert.ok(
    placeholders.every((f) => Boolean((f as { why?: string }).why && (f as { why?: string }).why!.length >= 10)),
    'Every placeholder finding should carry a short Polish "why"'
  );

  // False-positive guard on p_010: "XX wieku", "Rozdział XX", "[w:]", "do uzupełnienia braków" must NOT be flagged
  assert.equal(
    placeholders.some((f) => f.anchorId === 'p_010'),
    false,
    'p_010 contains only false-positive guards (XX wieku, Rozdział XX, [w:], do uzupełnienia braków)'
  );
});

test('R-AUD-PL-2: detects confusable Polish legal term pairs conservatively (warning, never error)', async () => {
  const bytes = await buildPreSendAuditDocx();
  const model = await parseDocxBuffer(bytes, { docId: 'presend', fileName: 'presend.docx' });
  const report = runLegalAudit(model);

  const confusables = report.findings.filter(
    (f) => (f.category as string) === 'pre_send' && (f as { ruleId?: string }).ruleId === 'confusable_pair'
  );
  assert.ok(confusables.length >= 3, `Expected >= 3 confusable pair findings, got ${confusables.length}`);
  assert.ok(confusables.every((f) => f.severity === 'warning'), 'Confusable pairs must be conservative warnings, not errors');
  assert.ok(
    confusables.some((f) => f.anchorId === 'p_004' && /Zleceniodawca/i.test(`${f.title} ${f.description}`)),
    'Should flag Zleceniodawca against defined Zamawiający on p_004'
  );
  assert.ok(
    confusables.some((f) => f.anchorId === 'p_005' && /odstąp/i.test(`${f.title} ${f.description}`) && /wypowiedzen/i.test(`${f.title} ${f.description}`)),
    'Should flag odstąpienie/wypowiedzenie mix on p_005'
  );
  assert.ok(
    confusables.some((f) => f.anchorId === 'p_006' && /kara umown|kary umown|karę umown/i.test(`${f.title} ${f.description}`) && /odszkodowan/i.test(`${f.title} ${f.description}`)),
    'Should flag kara umowna/odszkodowanie mix on p_006'
  );

  // Demo IT contract must also surface the Zleceniodawca vs Zamawiający pre-send warning on p_007,
  // while NOT false-positiving on valid "odszkodowania uzupełniającego" in p_011
  const demoIt = runLegalAudit(buildSampleItContractModel());
  const demoConfusables = demoIt.findings.filter(
    (f) => (f.category as string) === 'pre_send' && (f as { ruleId?: string }).ruleId === 'confusable_pair'
  );
  assert.ok(
    demoConfusables.some((f) => f.anchorId === 'p_007' && /Zleceniodawca/i.test(`${f.title} ${f.description}`)),
    'Demo IT contract should catch Zleceniodawca in § 2 (p_007)'
  );
  assert.equal(
    demoConfusables.some((f) => f.anchorId === 'p_011'),
    false,
    'Demo IT contract p_011 uses valid supplementary damages (odszkodowania uzupełniającego) and must not be flagged'
  );

  // Lease fixture: inverted Wynajmujący paying rent to Najemca is flagged; valid supplementary damages is not
  const leaseModel = await parseDocxBuffer(await buildLeaseAndValidDamagesDocx(), { docId: 'lease', fileName: 'najem.docx' });
  const leaseReport = runLegalAudit(leaseModel);
  const leaseConfusables = leaseReport.findings.filter(
    (f) => (f.category as string) === 'pre_send' && (f as { ruleId?: string }).ruleId === 'confusable_pair'
  );
  assert.ok(
    leaseConfusables.some((f) => f.anchorId === 'p_003' && /Wynajmując/i.test(`${f.title} ${f.description}`)),
    'Should flag inverted Wynajmujący/Najemca rent obligation on p_003'
  );
  assert.equal(
    leaseConfusables.some((f) => f.anchorId === 'p_004'),
    false,
    'Valid odszkodowanie uzupełniające on p_004 must not be flagged'
  );
});

test('R-AUD-PL-3: detects Polish typography basics in draft mode, suppresses counterparty typography in review mode, and keeps orphan NBSP off by default', async () => {
  const bytes = await buildPreSendAuditDocx();
  const model = await parseDocxBuffer(bytes, { docId: 'presend', fileName: 'presend.docx', mode: 'draft' });
  const defaultReport = runLegalAudit(model);

  const preSend = defaultReport.findings.filter((f) => (f.category as string) === 'pre_send');
  assert.ok(
    preSend.some((f) => f.anchorId === 'p_007' && (f as { ruleId?: string }).ruleId === 'typography_quotes'),
    'Should flag straight quotes on p_007'
  );
  assert.ok(
    preSend.some((f) => f.anchorId === 'p_004' && (f as { ruleId?: string }).ruleId === 'typography_dash'),
    'Should flag hyphen in numeric range 7-14 on p_004'
  );
  assert.ok(
    preSend.some((f) => f.anchorId === 'p_007' && (f as { ruleId?: string }).ruleId === 'typography_dash'),
    'Should flag hyphen between spaces / time range on p_007'
  );
  assert.ok(
    preSend.some((f) => f.anchorId === 'p_007' && (f as { ruleId?: string }).ruleId === 'typography_double_space'),
    'Should flag double spaces on p_007'
  );
  // Postal code 00-001, NIP 525-234-56-78, ISO date 2026-12-09 on p_002, and 30-dniowego on p_005 must NOT trigger typography_dash
  assert.equal(
    preSend.some((f) => (f.anchorId === 'p_002' || f.anchorId === 'p_005') && (f as { ruleId?: string }).ruleId === 'typography_dash'),
    false,
    'Postal codes, NIPs, ISO dates, and hyphenated adjectives must not trigger typography_dash'
  );
  // Single-letter orphan NBSP check must be OFF by default
  assert.equal(
    preSend.some((f) => (f as { ruleId?: string }).ruleId === 'typography_orphans'),
    false,
    'Orphan NBSP check should be off by default to avoid noise'
  );

  // When opted in, orphan NBSP is low severity and grouped per paragraph
  const withOrphans = runLegalAudit(model, undefined, { includeOrphanSpaces: true });
  const orphanFindings = withOrphans.findings.filter(
    (f) => (f as { ruleId?: string }).ruleId === 'typography_orphans'
  );
  assert.ok(orphanFindings.some((f) => f.anchorId === 'p_007'), 'Opt-in orphan NBSP should flag p_007');
  assert.equal(
    orphanFindings.filter((f) => f.anchorId === 'p_007').length,
    1,
    'Orphan NBSP findings must be grouped to 1 finding per paragraph'
  );
  assert.ok(orphanFindings.every((f) => f.severity === 'info'), 'Orphan NBSP must be low severity (info)');

  // In review mode, counterparty typography is suppressed (counted in reviewSuppressed), while own insertion typography is reported
  const reviewModel = await parseDocxBuffer(bytes, { docId: 'presend-rev', fileName: 'presend.docx', mode: 'review' });
  reviewModel.blocks.push({
    kind: 'paragraph',
    anchorId: 'p_own_ins',
    style: 'Normal',
    segments: [{ id: 'own1', type: 'ins', author: 'Asystent', text: 'Wstawka  z podwójną spacją.' }],
  });
  const reviewReport = runLegalAudit(reviewModel);
  assert.ok((reviewReport.summary.reviewSuppressed ?? 0) >= 3, 'Counterparty typography must be counted in reviewSuppressed');
  const reviewTypo = reviewReport.findings.filter((f) => f.ruleId?.startsWith('typography_'));
  assert.deepEqual(reviewTypo.map((f) => f.anchorId), ['p_own_ins']);
});

test('R-AUD-PL-4: detects broken/inactive hyperlinks and plain-text URLs while elevating local_file path leaks to warning', async () => {
  const bytes = await buildPreSendAuditDocx();
  const model = await parseDocxBuffer(bytes, { docId: 'presend', fileName: 'presend.docx' });
  const report = runLegalAudit(model);

  const linkFindings = report.findings.filter((f) => {
    const rule = (f as { ruleId?: string }).ruleId;
    return rule === 'hyperlink_broken' || rule === 'hyperlink_inactive' || rule === 'plain_url';
  });

  const localFileFindings = linkFindings.filter((f) => f.title.includes('pliku lokalnego'));
  assert.ok(localFileFindings.length >= 1, 'Expected local_file hyperlink warning');
  assert.ok(localFileFindings.every((f) => f.severity === 'warning'), 'local_file path leak must be warning');
  assert.ok(
    linkFindings.filter((f) => !f.title.includes('pliku lokalnego')).every((f) => f.severity === 'info'),
    'Non-local hyperlink and plain-URL findings must remain low severity (info)'
  );
  assert.ok(linkFindings.every((f) => (f.category as string) === 'pre_send'), 'Hyperlink findings belong to pre_send');

  const p8Links = linkFindings.filter((f) => f.anchorId === 'p_008');
  assert.ok(p8Links.length >= 4, `Expected broken/inactive hyperlink findings on p_008, got ${p8Links.length}`);

  // p_009 has only valid active external & bookmark hyperlinks -> zero findings
  assert.equal(
    linkFindings.some((f) => f.anchorId === 'p_009'),
    false,
    'Valid active external and bookmark hyperlinks on p_009 must not be flagged'
  );

  // p_010 has plain-text URLs (https://orzeczenia.ms.gov.pl/content/123 and www.sejm.gov.pl)
  const p10Urls = linkFindings.filter((f) => f.anchorId === 'p_010' && (f as { ruleId?: string }).ruleId === 'plain_url');
  assert.ok(p10Urls.length >= 1, 'Should flag plain-text URLs on p_010');
});

test('R-AUD-PL edge cases: HYPERLINK fields, cross-paragraph odstąpienie/wypowiedzenie, monetary penalty, and inverted roles', () => {
  const model = buildSampleItContractModel();
  model.blocks = [
    {
      kind: 'paragraph',
      anchorId: 'p_001',
      style: 'Normal',
      segments: [
        {
          id: 's1',
          type: 'text',
          text: '§ 1. W razie naruszenia Zamawiający może odstąpić od umowy w terminie 14 dni.',
        },
      ],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_002',
      style: 'Normal',
      segments: [
        {
          id: 's2',
          type: 'text',
          text: '§ 2. Każda ze Stron może złożyć wypowiedzenie z miesięcznym wyprzedzeniem.',
        },
      ],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_003',
      style: 'Normal',
      segments: [
        {
          id: 's3',
          type: 'text',
          text: '§ 3. Za opóźnienie w zapłacie faktury Zamawiający zapłaci karę umowną 500 zł.',
        },
      ],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_004',
      style: 'Normal',
      segments: [
        {
          id: 's4',
          type: 'text',
          text: '§ 4. Zleceniobiorca zapłaci Zleceniodawcy wynagrodzenie, a Wykonawca przekaże Wykonawcy protokół.',
        },
      ],
    },
    {
      kind: 'paragraph',
      anchorId: 'p_005',
      style: 'Normal',
      segments: [
        {
          id: 's5',
          type: 'text',
          text: 'Zobacz: ',
        },
        {
          id: 's6',
          type: 'text',
          text: 'Nieaktywny link',
          rawInlineKind: 'hyperlink',
          rawInlineXml: '<w:hyperlink><w:r><w:t>Nieaktywny link</w:t></w:r></w:hyperlink>',
        },
      ],
    },
  ];

  const report = runLegalAudit(model, ['pre_send']);
  assert.equal(
    report.findings.some((f) => f.anchorId === 'p_002' && f.ruleId === 'confusable_pair' && /odstąpienie.*wypowiedzenie/i.test(f.title)),
    false,
    'Separate-paragraph odstąpienie and wypowiedzenie is normal in complete Polish contracts and must not false-positive'
  );
  assert.ok(
    report.findings.some((f) => f.anchorId === 'p_003' && f.ruleId === 'confusable_pair' && /pieniężn/i.test(f.title)),
    'Should warn about contractual penalty for monetary obligation'
  );
  assert.ok(
    report.findings.some((f) => f.anchorId === 'p_004' && f.ruleId === 'confusable_pair' && /Zleceniobiorca/i.test(f.title)),
    'Should warn about inverted Zleceniobiorca/Zleceniodawca remuneration'
  );
  assert.ok(
    report.findings.some((f) => f.anchorId === 'p_004' && f.ruleId === 'confusable_pair' && /ta sama rola/i.test(f.title)),
    'Should warn about self-directed Wykonawca -> Wykonawcy obligation'
  );
  assert.ok(
    report.findings.some((f) => f.anchorId === 'p_005' && f.ruleId === 'hyperlink_inactive' && f.severity === 'info'),
    'Should flag bare hyperlink without target even on synthetic DocumentModel'
  );
  assert.equal(report.summary.preSend, report.findings.length);
});


test('R-AUD-PL: Roman-numeral court divisions (XX Wydział) are not placeholders, real XX blanks still are', () => {
  const model = buildSampleItContractModel();
  const para = (id: string, text: string) => ({
    kind: 'paragraph' as const,
    anchorId: id,
    style: 'Normal' as const,
    segments: [{ id: `s_${id}`, type: 'text' as const, text }],
  });
  model.blocks = [
    para('p_001', 'Spółka wpisana do rejestru prowadzonego przez Sąd Rejonowy dla Łodzi-Śródmieścia w Łodzi, XX Wydział Gospodarczy Krajowego Rejestru Sądowego.'),
    para('p_002', 'Rozpoznanie sprawy należy do XXX Wydziału Cywilnego oraz do XX Izby Kontroli.'),
    para('p_003', 'Wynagrodzenie wynosi kwota XX zł.'),
    para('p_004', 'Umowę zawarto dnia XX.XX.2026 w siedzibie Spółki.'),
    para('p_005', 'Faktura nr XX zostanie wystawiona w terminie.'),
  ];
  const flagged = runLegalAudit(model, ['pre_send'])
    .findings.filter((f) => f.ruleId === 'placeholder')
    .map((f) => f.anchorId);
  assert.deepEqual(flagged, ['p_003', 'p_004', 'p_005']);
});

test('R-AUD-PL: standard art. 484 § 1 k.c. reservation of general-rules damages is not a confusable pair, confused clauses still are', () => {
  const model = buildSampleItContractModel();
  const para = (id: string, text: string) => ({
    kind: 'paragraph' as const,
    anchorId: id,
    style: 'Normal' as const,
    segments: [{ id: `s_${id}`, type: 'text' as const, text }],
  });
  model.blocks = [
    para(
      'p_001',
      'Zapłata jakichkolwiek kar umownych przewidzianych niniejszą Umową nie ogranicza możliwości dochodzenia odszkodowania przez Zleceniodawcę na zasadach ogólnych w przypadku gdyby szkoda wywołana działaniem lub zaniechaniem Zleceniobiorcy przewyższała wysokość zapłaconej kary umownej.'
    ),
    para('p_002', 'Kara umowna nie wyłącza prawa do odszkodowania.'),
    para('p_003', 'Zamawiający może żądać odszkodowania na zasadach ogólnych, niezależnie od zapłaty kary umownej.'),
    // Genuinely confused clauses
    para('p_004', 'Wykonawca zapłaci karę umowną w wysokości 1000 zł. Odszkodowanie to płatne jest w terminie 7 dni od wezwania.'),
    para('p_005', 'Za zwłokę naliczana jest kara umowna, a odszkodowanie płatne jest przelewem w terminie 7 dni.'),
  ];
  const flagged = runLegalAudit(model, ['pre_send'])
    .findings.filter((f) => f.ruleId === 'confusable_pair' && /kara umowna/.test(f.title))
    .map((f) => f.anchorId);
  assert.deepEqual(flagged, ['p_004', 'p_005']);
});
