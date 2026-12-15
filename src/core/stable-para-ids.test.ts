import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import {
  PARAGRAPH_ID_LEDGER_CAP,
  advanceParagraphIdLedger,
  carryForwardLedgerOnEpochBump,
  computeContextFingerprints,
  createInitialLedger,
  formatStableParaId,
  malformedStableIdMessage,
  parseStableParaIdInput,
  resolveStableId,
  sanitizeParagraphIdLedger,
  type ParagraphLedgerEntry,
} from './stable-para-ids';
import { parseDocxBuffer } from './docx-model';
import { getStructuredSnapshot } from './editor-adapter';
import { findStoryAnchorByParaId } from './story-anchors';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

test('D17 formatStableParaId formats 1–8 hex digits (< 0x80000000, > 0) as pid_<8 uppercase hex> and omits invalid/high values (m4)', () => {
  assert.equal(formatStableParaId('1a000001'), 'pid_1A000001');
  assert.equal(formatStableParaId('00000001'), 'pid_00000001');
  assert.equal(formatStableParaId('7fffffff'), 'pid_7FFFFFFF');
  assert.equal(formatStableParaId('1a'), 'pid_0000001A');
  // m4: 0x00000000 and >= 0x80000000 cannot be bound by Folio -> omitted
  assert.equal(formatStableParaId('00000000'), undefined);
  assert.equal(formatStableParaId('80000000'), undefined);
  assert.equal(formatStableParaId('9A000001'), undefined);
  assert.equal(formatStableParaId('FFFFFFFF'), undefined);
  assert.equal(formatStableParaId(''), undefined);
  assert.equal(formatStableParaId(undefined), undefined);
  assert.equal(formatStableParaId('123456789'), undefined);
  assert.equal(formatStableParaId('1234567G'), undefined);
});

test('D17 parseStableParaIdInput accepts case-insensitive hex with pid_ prefix and classifies malformed vs positional', () => {
  assert.deepEqual(parseStableParaIdInput('pid_1A000001'), { kind: 'valid', stableId: 'pid_1A000001', hex: '1A000001' });
  assert.deepEqual(parseStableParaIdInput('pid_1a0000ff'), { kind: 'valid', stableId: 'pid_1A0000FF', hex: '1A0000FF' });

  // Missing pid_ prefix (bare 8 hex) MUST be refused, not tolerated.
  assert.deepEqual(parseStableParaIdInput('1A000001'), { kind: 'malformed', raw: '1A000001', missingPrefix: true });
  assert.deepEqual(parseStableParaIdInput('deadbeef'), { kind: 'malformed', raw: 'deadbeef', missingPrefix: true });

  // Malformed pid_ variants
  for (const bad of ['pid_', 'pid_123', 'pid_123456789', 'pid_1A00000G', 'PID_1A000001', 'pid-1A000001', 'pid:1A000001', ' pid_1A000001 ']) {
    const parsed = parseStableParaIdInput(bad);
    assert.equal(parsed.kind, 'malformed', `expected malformed for ${JSON.stringify(bad)}`);
    assert.equal(parsed.missingPrefix, false);
  }

  // Positional anchors pass through
  for (const pos of ['p_001', 'p_1234', 'tbl_0', 'tbl_0.r_1.c_2.p_0', 'header1_p_001', 'footnotes_n2_p_001', '']) {
    assert.deepEqual(parseStableParaIdInput(pos), { kind: 'positional' }, `expected positional for ${JSON.stringify(pos)}`);
  }

  assert.match(malformedStableIdMessage('1a000001', true), /^nie zastosowano:.*prefiks „pid_”.*pid_1A000001.*\(sprawdzono .*\); odczytaj dokument ponownie \(inspect_document\)\.$/);
  assert.match(malformedStableIdMessage('pid_xyz', false), /^nie zastosowano:.*pid_<8 znaków hex>.*\(sprawdzono .*\); odczytaj dokument ponownie \(inspect_document\)\.$/);
});

test('D17 ledger diff detects removed vs merged (Folio join rule) and follows multi-hop merge chains', () => {
  const before: ParagraphLedgerEntry[] = [
    { anchorId: 'p_001', stableId: 'pid_10000001', container: 'body', text: 'Pierwszy akapit. ' },
    { anchorId: 'p_002', stableId: 'pid_10000002', container: 'body', text: 'Drugi akapit.' },
    { anchorId: 'p_003', stableId: 'pid_10000003', container: 'body', text: 'Usunięty akapit.' },
    { anchorId: 'p_004', stableId: 'pid_10000004', container: 'body', text: 'Czwarty akapit.' },
  ];
  const initial = createInitialLedger(before, 1);

  // Merge p_001 into p_002 (survivor keeps pid_10000002), remove p_003 without touching p_004.
  const after1: ParagraphLedgerEntry[] = [
    { anchorId: 'p_001', stableId: 'pid_10000002', container: 'body', text: 'Pierwszy akapit. Drugi akapit.' },
    { anchorId: 'p_002', stableId: 'pid_10000004', container: 'body', text: 'Czwarty akapit.' },
  ];
  const ledger1 = advanceParagraphIdLedger(initial, before, after1, 2);
  assert.deepEqual(ledger1.removed['pid_10000001'], { kind: 'merged', into: 'pid_10000002', rev: 2 });
  assert.deepEqual(ledger1.removed['pid_10000003'], { kind: 'removed', rev: 2 });

  const mergedRes = resolveStableId({
    stableId: 'pid_10000001',
    entries: after1,
    ledger: ledger1,
    docRevision: 2,
    tool: 'propose_edit',
  });
  assert.equal(mergedRes.ok, false);
  if (!mergedRes.ok) {
    assert.equal(mergedRes.code, 'merged');
    assert.match(mergedRes.reason, /w wersji 2/);
    assert.doesNotMatch(mergedRes.reason, /rev\./);
    assert.match(mergedRes.reason, /pid_10000002/);
    assert.match(mergedRes.reason, /p_001/);
    assert.match(mergedRes.reason, /odczytaj dokument ponownie \(inspect_document\)/);
  }

  // Second merge: merge pid_10000002 into pid_10000004 -> chain lookup from pid_10000001 names pid_10000004 (p_001).
  const after2: ParagraphLedgerEntry[] = [
    { anchorId: 'p_001', stableId: 'pid_10000004', container: 'body', text: 'Pierwszy akapit. Drugi akapit. Czwarty akapit.' },
  ];
  const ledger2 = advanceParagraphIdLedger(ledger1, after1, after2, 3);
  assert.deepEqual(ledger2.removed['pid_10000002'], { kind: 'merged', into: 'pid_10000004', rev: 3 });

  const chainRes = resolveStableId({
    stableId: 'pid_10000001',
    entries: after2,
    ledger: ledger2,
    docRevision: 3,
    tool: 'propose_edit',
  });
  assert.equal(chainRes.ok, false);
  if (!chainRes.ok) {
    assert.equal(chainRes.code, 'merged');
    assert.match(chainRes.reason, /pid_10000004/);
    assert.match(chainRes.reason, /p_001/);
  }
});

test('D17 ledger does not falsely classify delete + independent edit of next paragraph as a merge', () => {
  const before: ParagraphLedgerEntry[] = [
    { anchorId: 'p_001', stableId: 'pid_10000001', container: 'body', text: 'A' },
    { anchorId: 'p_002', stableId: 'pid_10000002', container: 'body', text: 'Aleja' },
  ];
  const after: ParagraphLedgerEntry[] = [
    { anchorId: 'p_001', stableId: 'pid_10000002', container: 'body', text: 'Aleja 2' },
  ];
  const ledger = advanceParagraphIdLedger(createInitialLedger(before), before, after, 2);
  assert.deepEqual(ledger.removed['pid_10000001'], { kind: 'removed', rev: 2 });
});

test('D17 F3: ledger never evicts active ids (>2000 paragraphs) and caps only historical entries at 2000', () => {
  assert.equal(PARAGRAPH_ID_LEDGER_CAP, 2000);
  const initialEntries: ParagraphLedgerEntry[] = Array.from({ length: 2100 }, (_, i) => ({
    anchorId: `p_${String(i + 1).padStart(4, '0')}`,
    stableId: `pid_${(0x10000001 + i).toString(16).toUpperCase().padStart(8, '0')}`,
    container: 'body',
    text: `Akapit ${i + 1}`,
  }));
  let ledger = createInitialLedger(initialEntries, 1);
  // F3: all 2100 active paragraphs are preserved in issued (none evicted).
  assert.equal(Object.keys(ledger.issued).length, 2100);
  assert.ok(ledger.issued[initialEntries[0]!.stableId]);
  assert.ok(ledger.issued[initialEntries[2099]!.stableId]);
  assert.match(ledger.issued[initialEntries[0]!.stableId]!, /^[0-9a-f]{12}$/);

  // Remove 2050 paragraphs across two revisions: rev 2 removes first 100, rev 3 removes next 1950 (leaving 50 active).
  const midEntries = initialEntries.slice(100);
  ledger = advanceParagraphIdLedger(ledger, initialEntries, midEntries, 2);
  assert.equal(Object.keys(ledger.removed).length, 100);

  const finalEntries = initialEntries.slice(2050);
  ledger = advanceParagraphIdLedger(ledger, midEntries, finalEntries, 3);
  // 2050 historical removed -> capped at 2000 (first 50 from rev 2 evicted; rev 3 kept).
  assert.equal(Object.keys(ledger.removed).length, 2000);
  assert.equal(ledger.removed[initialEntries[0]!.stableId], undefined);
  assert.equal(ledger.removed[initialEntries[49]!.stableId], undefined);
  assert.ok(ledger.removed[initialEntries[50]!.stableId]);
  assert.ok(ledger.removed[initialEntries[2049]!.stableId]);
  // Issued keeps all 50 active paragraphs + at most 2000 historical entries.
  assert.equal(Object.keys(ledger.issued).length, 2050);
  for (const active of finalEntries) {
    assert.ok(ledger.issued[active.stableId], `active ${active.stableId} must never be evicted`);
  }
});

test('D17 carryForwardLedgerOnEpochBump preserves removed, marks missing and context-changed ids removed (M1 / F1)', () => {
  const initial: ParagraphLedgerEntry[] = [
    { anchorId: 'p_001', stableId: 'pid_10000001', container: 'body', text: 'Bez zmian 1.' },
    { anchorId: 'p_002', stableId: 'pid_10000002', container: 'body', text: 'Bez zmian 2.' },
    { anchorId: 'p_003', stableId: 'pid_10000003', container: 'body', text: 'Stara treść.' },
    { anchorId: 'p_004', stableId: 'pid_00000001', container: 'body', text: 'Wstawiony.' },
  ];
  let ledger = createInitialLedger(initial, 1, 2);
  ledger = { ...ledger, removed: { pid_10000099: { kind: 'removed', rev: 1 } } };

  const afterReload: ParagraphLedgerEntry[] = [
    { anchorId: 'p_001', stableId: 'pid_10000001', container: 'body', text: 'Bez zmian 1.' },
    { anchorId: 'p_002', stableId: 'pid_10000002', container: 'body', text: 'Bez zmian 2.' },
    { anchorId: 'p_003', stableId: 'pid_10000003', container: 'body', text: 'Zupełnie nowa treść po Google Docs.' },
  ];
  const carried = carryForwardLedgerOnEpochBump({
    previousLedger: ledger,
    previousEntries: initial,
    nextEntries: afterReload,
    nextRevision: 1,
    markChangedTextRemoved: true,
  });
  assert.equal(carried.epoch, 2);
  assert.deepEqual(carried.removed['pid_10000099'], { kind: 'removed', rev: 1 }, 'keeps prior removed entries');
  assert.deepEqual(carried.removed['pid_00000001'], { kind: 'removed', rev: 1 }, 'marks vanished issued id removed');
  assert.deepEqual(carried.removed['pid_10000003'], { kind: 'removed', rev: 1 }, 'marks text-changed id removed');
  assert.deepEqual(carried.removed['pid_10000002'], { kind: 'removed', rev: 1 }, 'marks neighbor-changed id removed (F1)');
  assert.equal(carried.removed['pid_10000001'], undefined, 'paragraph with unchanged text & neighbors stays valid');

  const unchangedRes = resolveStableId({ stableId: 'pid_10000001', entries: afterReload, ledger: carried, docRevision: 1, tool: 'propose_edit' });
  assert.equal(unchangedRes.ok, true);
  // Without expectedDocRevisionMatches: refused with explicit expectedDocRevision instruction
  const changedRes = resolveStableId({ stableId: 'pid_10000003', entries: afterReload, ledger: carried, docRevision: 1, tool: 'propose_edit' });
  assert.equal(changedRes.ok, false);
  if (!changedRes.ok) {
    assert.equal(changedRes.code, 'ambiguous');
    assert.match(changedRes.reason, /odczytaj dokument ponownie \(inspect_document\) i podaj expectedDocRevision z tej odpowiedzi\.$/);
    assert.doesNotMatch(changedRes.reason, /rev\./);
  }
  // With expectedDocRevisionMatches: true on uniquely present id -> accepted
  const confirmedRes = resolveStableId({
    stableId: 'pid_10000003',
    entries: afterReload,
    ledger: carried,
    docRevision: 1,
    tool: 'propose_edit',
    expectedDocRevisionMatches: true,
  });
  assert.deepEqual(confirmedRes, { ok: true, anchorId: 'p_003', stableId: 'pid_10000003' });
  // Vanished id is STILL refused even when expectedDocRevisionMatches is true
  const vanishedEvenWithRev = resolveStableId({
    stableId: 'pid_00000001',
    entries: afterReload,
    ledger: carried,
    docRevision: 1,
    tool: 'propose_edit',
    expectedDocRevisionMatches: true,
  });
  assert.equal(vanishedEvenWithRev.ok, false);
  if (!vanishedEvenWithRev.ok) assert.equal(vanishedEvenWithRev.code, 'removed');

  const notFoundRes = resolveStableId({ stableId: 'pid_77777777', entries: afterReload, ledger: carried, docRevision: 1, tool: 'propose_edit' });
  assert.equal(notFoundRes.ok, false);
  if (!notFoundRes.ok) {
    assert.equal(notFoundRes.code, 'not_found');
    assert.match(notFoundRes.reason, /w aktualnej wersji 1 dokumentu/);
    assert.doesNotMatch(notFoundRes.reason, /wszystkie|rev\./);
  }
});

test('D17 sanitizeParagraphIdLedger tolerates missing, legacy array-issued, or malformed sidecar data', () => {
  const current: ParagraphLedgerEntry[] = [
    { anchorId: 'p_001', stableId: 'pid_10000001', container: 'body', text: 'Alfa' },
  ];
  const expectedFp = computeContextFingerprints(current).get('pid_10000001')!;
  assert.deepEqual(sanitizeParagraphIdLedger(undefined, current), {
    epoch: 1,
    rev: 1,
    issued: { pid_10000001: expectedFp },
    removed: {},
  });

  // Legacy array-form `issued` still loads cleanly
  const restored = sanitizeParagraphIdLedger(
    {
      epoch: 3,
      issued: ['pid_10000001', 'pid_00000001', 'bad_entry', 123],
      removed: {
        pid_00000001: { kind: 'removed', rev: 4 },
        pid_10000002: { kind: 'merged', into: 'pid_10000001', rev: 5 },
        garbage: { kind: 'removed', rev: 1 },
        pid_10000003: { kind: 'bogus', rev: 1 },
      },
    },
    current,
    5,
  );
  assert.equal(restored.epoch, 3);
  assert.equal(restored.rev, 5);
  assert.deepEqual(restored.issued, {
    pid_00000001: '',
    pid_10000001: expectedFp,
  });
  assert.deepEqual(restored.removed, {
    pid_00000001: { kind: 'removed', rev: 4 },
    pid_10000002: { kind: 'merged', into: 'pid_10000001', rev: 5 },
  });
});

test('D17 parseDocxBuffer + getStructuredSnapshot omits stableId when paragraph has no w14:paraId', async () => {
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W} ${W14}><w:body><w:p w14:paraId="1A2B3C4D"><w:r><w:t>Z identyfikatorem</w:t></w:r></w:p><w:p><w:r><w:t>Bez identyfikatora</w:t></w:r></w:p></w:body></w:document>`,
  );
  await withPackageSkeleton(zip);
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  const model = await parseDocxBuffer(bytes, {
    docId: 'test',
    fileName: 't.docx',
    originalPath: '/t.docx',
    workingPath: '/t.asystent.docx',
    sessionPath: '/t.asystent.session.json',
    originalSha256: '0',
    mode: 'review',
    docRevision: 1,
    lastCheckpointAt: null,
  });
  const snap = await getStructuredSnapshot(model);
  assert.equal(snap.anchors[0]!.anchorId, 'p_001');
  assert.equal(snap.anchors[0]!.stableId, 'pid_1A2B3C4D');
  assert.equal(snap.anchors[1]!.anchorId, 'p_002');
  assert.equal('stableId' in snap.anchors[1]!, false, 'stableId is omitted when paragraph has no w14:paraId');
});

test('D17 findStoryAnchorByParaId finds header, footer, footnote, and endnote paraIds by w14 namespace URI', async () => {
  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W} ${W14}><w:body><w:p w14:paraId="10000001"><w:r><w:t>Treść</w:t></w:r></w:p></w:body></w:document>`);
  zip.file('word/header1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${W} ${W14}><w:p w14:paraId="AAAA0001"><w:r><w:t>Nagłówek</w:t></w:r></w:p></w:hdr>`);
  zip.file('word/footer1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${W} xmlns:x14="http://schemas.microsoft.com/office/word/2010/wordml"><w:p x14:paraId="BBBB0002"><w:r><w:t>Stopka</w:t></w:r></w:p></w:ftr>`);
  zip.file('word/footnotes.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W} ${W14}><w:footnote w:id="1"><w:p w14:paraId="CCCC0003"><w:r><w:t>Przypis dolny</w:t></w:r></w:p></w:footnote></w:footnotes>`);
  zip.file('word/endnotes.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes ${W} ${W14}><w:endnote w:id="2"><w:p w14:paraId="DDDD0004"><w:r><w:t>Przypis końcowy</w:t></w:r></w:p></w:endnote></w:endnotes>`);
  await withPackageSkeleton(zip);
  const bytes = await zip.generateAsync({ type: 'uint8array' });

  const hdr = await findStoryAnchorByParaId(bytes, 'pid_AAAA0001');
  assert.equal(hdr?.kind, 'header');
  assert.equal(hdr?.partName, 'word/header1.xml');

  const ftr = await findStoryAnchorByParaId(bytes, 'pid_BBBB0002');
  assert.equal(ftr?.kind, 'footer');
  assert.equal(ftr?.partName, 'word/footer1.xml');

  const fn = await findStoryAnchorByParaId(bytes, 'pid_CCCC0003');
  assert.equal(fn?.kind, 'footnote');
  assert.equal(fn?.partName, 'word/footnotes.xml');

  const en = await findStoryAnchorByParaId(bytes, 'pid_DDDD0004');
  assert.equal(en?.kind, 'endnote');
  assert.equal(en?.partName, 'word/endnotes.xml');

  assert.equal(await findStoryAnchorByParaId(bytes, 'pid_10000001'), null);
});
