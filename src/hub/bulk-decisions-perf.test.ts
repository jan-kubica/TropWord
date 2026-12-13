/**
 * Bulk author decisions (acceptAllChanges / rejectAllChanges): verifies that batching, comment/SDT deferral hints,
 * type-split, and divide-and-conquer bisection resolve the exact same set of changes as the one-by-one path
 * (insertions, deletions, replacements, paragraph marks, table cells, comments covering a whole revision range,
 * Google Docs-style block w:sdt paragraph marks, and untouched third-author changes), while keeping every guard
 * (DEC-03, scope guard, foreign invariant, single journal entry) and finishing 220+ changes well under 30 s.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { performance } from 'node:perf_hooks';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import { blockSdtInsertedMarkIds, commentWholeRangeRiskIds } from '../core/folio-engine-session';
import type { DocumentSnapshot } from '../core/types';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const AUTHOR = 'Kontrahent Sp. z o.o.';
const THIRD_PARTY = 'Drugi Recenzent';
const DATE = '2026-06-01T10:00:00Z';

interface SyntheticCounts {
  insertions: number;
  deletions: number;
  replacements: number;
  paraMarksIns: number;
  paraMarksDel: number;
  tableRows: number;
}

async function buildMixedSyntheticDoc(counts: SyntheticCounts): Promise<Buffer> {
  const parts: string[] = [];
  let id = 1;

  for (let i = 0; i < counts.insertions; i++) {
    parts.push(
      `<w:p><w:r><w:t xml:space="preserve">Paragraf ${i + 1} umowy dotyczy </w:t></w:r>` +
      `<w:ins w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:t>dodanego warunku nr ${i + 1}</w:t></w:r></w:ins>` +
      `<w:r><w:t xml:space="preserve"> oraz zasad rozliczeń.</w:t></w:r></w:p>`,
    );
  }
  for (let i = 0; i < counts.deletions; i++) {
    parts.push(
      `<w:p><w:r><w:t xml:space="preserve">Klauzula ${i + 1} stanowi, że </w:t></w:r>` +
      `<w:del w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:delText>usunięty fragment nr ${i + 1}</w:delText></w:r></w:del>` +
      `<w:r><w:t xml:space="preserve"> obowiązuje strony.</w:t></w:r></w:p>`,
    );
  }
  for (let i = 0; i < counts.replacements; i++) {
    parts.push(
      `<w:p><w:r><w:t xml:space="preserve">Termin płatności ${i + 1} wynosi </w:t></w:r>` +
      `<w:del w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:delText>14 dni</w:delText></w:r></w:del>` +
      `<w:ins w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:t>30 dni</w:t></w:r></w:ins>` +
      `<w:r><w:t xml:space="preserve"> od doręczenia faktury.</w:t></w:r></w:p>`,
    );
  }
  // Comment covering the WHOLE range of a deletion (refused on accept, resolved on reject)
  const commentDelId = id++;
  parts.push(
    `<w:p><w:r><w:t xml:space="preserve">Uwaga do skreślenia: </w:t></w:r>` +
    `<w:commentRangeStart w:id="1"/>` +
    `<w:del w:id="${commentDelId}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:delText>skreślony z komentarzem</w:delText></w:r></w:del>` +
    `<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>` +
    `<w:r><w:t>.</w:t></w:r></w:p>`,
  );
  // Comment covering the WHOLE range of an insertion (resolved on accept, refused on reject)
  const commentInsId = id++;
  parts.push(
    `<w:p><w:r><w:t xml:space="preserve">Uwaga do wstawki: </w:t></w:r>` +
    `<w:commentRangeStart w:id="2"/>` +
    `<w:ins w:id="${commentInsId}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:t>wstawiony z komentarzem</w:t></w:r></w:ins>` +
    `<w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>` +
    `<w:r><w:t>.</w:t></w:r></w:p>`,
  );
  // Comment covering plain text PLUS a deletion (resolved in both accept and reject)
  parts.push(
    `<w:p><w:commentRangeStart w:id="3"/><w:r><w:t xml:space="preserve">Stały tekst i </w:t></w:r>` +
    `<w:del w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:delText>częściowo skreślony</w:delText></w:r></w:del>` +
    `<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p>`,
  );
  for (let i = 0; i < counts.paraMarksIns; i++) {
    parts.push(
      `<w:p><w:pPr><w:rPr><w:ins w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"/></w:rPr></w:pPr>` +
      `<w:r><w:t>Akapit ze wstawionym znakiem końca ${i + 1}.</w:t></w:r></w:p>`,
    );
  }
  for (let i = 0; i < counts.paraMarksDel; i++) {
    parts.push(
      `<w:p><w:pPr><w:rPr><w:del w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"/></w:rPr></w:pPr>` +
      `<w:r><w:t>Akapit ze skreślonym znakiem końca ${i + 1}.</w:t></w:r></w:p>`,
    );
  }
  parts.push('<w:p><w:r><w:t>Zestawienie tabelaryczne:</w:t></w:r></w:p>');
  const rows: string[] = [];
  for (let r = 0; r < counts.tableRows; r++) {
    rows.push(
      `<w:tr>` +
      `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">Poz. ${r + 1} </w:t></w:r>` +
      `<w:ins w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:t>nowa kwota ${r + 1}</w:t></w:r></w:ins></w:p></w:tc>` +
      `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">Opis ${r + 1} </w:t></w:r>` +
      `<w:del w:id="${id++}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:delText>stary opis ${r + 1}</w:delText></w:r></w:del></w:p></w:tc>` +
      `</w:tr>`,
    );
  }
  parts.push(
    `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.join('')}</w:tbl>`,
  );
  // Untouched third-party change (must remain untouched by foreign invariant)
  parts.push(
    `<w:p><w:r><w:t xml:space="preserve">Uwaga trzeciej strony: </w:t></w:r>` +
    `<w:ins w:id="${id++}" w:author="${THIRD_PARTY}" w:date="${DATE}"><w:r><w:t>zostaje nietknięta</w:t></w:r></w:ins></w:p>`,
  );

  const commentsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:comments ${W}>` +
    `<w:comment w:id="1" w:author="${THIRD_PARTY}" w:date="${DATE}"><w:p><w:r><w:t>Komentarz na całym skreśleniu.</w:t></w:r></w:p></w:comment>` +
    `<w:comment w:id="2" w:author="${THIRD_PARTY}" w:date="${DATE}"><w:p><w:r><w:t>Komentarz na całej wstawce.</w:t></w:r></w:p></w:comment>` +
    `<w:comment w:id="3" w:author="${THIRD_PARTY}" w:date="${DATE}"><w:p><w:r><w:t>Komentarz obejmujący także zwykły tekst.</w:t></w:r></w:p></w:comment>` +
    `</w:comments>`;

  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${parts.join('')}</w:body></w:document>`);
  zip.file('word/comments.xml', commentsXml);
  return (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
}

async function openDoc(t: TestContext, bytes: Buffer) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-bulk-perf-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, 'Umowa.docx'), bytes);
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy', 'folio');
  t.after(() => hub.close());
  const opened = await hub.openDocument('Umowa.docx');
  return { hub, docId: opened.docId, opened };
}

const stateOf = (snapshot: DocumentSnapshot) => ({
  texts: snapshot.anchors.map((a) => a.visibleText),
  changes: snapshot.trackedChanges.map((c) => `${c.author}|${c.kind}|${c.oldText}|${c.newText}`).sort(),
  comments: snapshot.comments.map((c) => `${c.author}|${c.body}|${c.quote}`).sort(),
});

test('commentWholeRangeRiskIds and blockSdtInsertedMarkIds identify only whole-range comment removals and block-SDT marks', () => {
  const xml = [
    `<w:document ${W}><w:body>`,
    `<w:p><w:commentRangeStart w:id="1"/><w:del w:id="10"><w:r><w:delText>gone</w:delText></w:r></w:del><w:commentRangeEnd w:id="1"/></w:p>`,
    `<w:p><w:commentRangeStart w:id="2"/><w:ins w:id="11"><w:r><w:t>added</w:t></w:r></w:ins><w:commentRangeEnd w:id="2"/></w:p>`,
    `<w:p><w:commentRangeStart w:id="3"/><w:r><w:t>stay </w:t></w:r><w:del w:id="12"><w:r><w:delText>bye</w:delText></w:r></w:del><w:commentRangeEnd w:id="3"/></w:p>`,
    `<w:p><w:commentRangeStart w:id="4"/><w:del w:id="13"><w:r><w:delText>a</w:delText></w:r></w:del><w:del w:id="14"><w:r><w:delText>b</w:delText></w:r></w:del><w:commentRangeEnd w:id="4"/></w:p>`,
    `<w:sdt><w:sdtContent><w:p><w:pPr><w:rPr><w:ins w:id="20"/></w:rPr></w:pPr><w:r><w:t>sdt</w:t></w:r></w:p></w:sdtContent></w:sdt>`,
    `<w:p><w:pPr><w:rPr><w:ins w:id="21"/></w:rPr></w:pPr><w:r><w:t>plain</w:t></w:r></w:p>`,
    `</w:body></w:document>`,
  ].join('');
  const all = new Set([10, 11, 12, 13, 14, 20, 21]);
  assert.deepEqual([...commentWholeRangeRiskIds(xml, all, 'accept')].sort((a, b) => a - b), [10, 13, 14]);
  assert.deepEqual([...commentWholeRangeRiskIds(xml, all, 'reject')].sort((a, b) => a - b), [11]);
  assert.deepEqual([...blockSdtInsertedMarkIds(xml, all)], [20]);
});

for (const action of ['accept', 'reject'] as const) {
  test(`[folio] bulk ${action} matches the one-by-one path on mixed insertions, deletions, paragraph marks, tables, and comments`, async (t) => {
    const bytes = await buildMixedSyntheticDoc({
      insertions: 6,
      deletions: 6,
      replacements: 4,
      paraMarksIns: 3,
      paraMarksDel: 3,
      tableRows: 4,
    });
    const bulk = await openDoc(t, bytes);
    const single = await openDoc(t, bytes);

    const listedTargets = bulk.opened.snapshot.trackedChanges.filter((c) => c.author === AUTHOR);
    assert.ok(listedTargets.length >= 30);

    const bulkOutcome = action === 'accept'
      ? await bulk.hub.acceptAllChanges(bulk.docId, AUTHOR)
      : await bulk.hub.rejectAllChanges(bulk.docId, AUTHOR);

    for (let progress = true; progress;) {
      progress = false;
      const snap = (await single.hub.executeMcpTool('inspect_document', { docId: single.docId })) as DocumentSnapshot;
      for (const ch of snap.trackedChanges.filter((c) => c.author === AUTHOR)) {
        const { result } = await single.hub.resolveChange(single.docId, ch.changeId, action);
        if (result.status === 'applied') progress = true;
      }
    }
    const singleSnap = (await single.hub.executeMcpTool('inspect_document', { docId: single.docId })) as DocumentSnapshot;
    const singleUnresolved = singleSnap.trackedChanges.filter((c) => c.author === AUTHOR).map((c) => c.changeId).sort();

    assert.deepEqual(stateOf(bulkOutcome.snapshot), stateOf(singleSnap));
    assert.equal(bulkOutcome.unresolved.length, 1);
    assert.deepEqual(bulkOutcome.unresolved.map((u) => u.changeId).sort(), singleUnresolved);
    assert.ok(bulkOutcome.snapshot.trackedChanges.some((c) => c.author === THIRD_PARTY && c.newText === 'zostaje nietknięta'));
    assert.equal(bulkOutcome.snapshot.comments.length, 3);

    const log = bulk.hub.getDecisionLog(bulk.docId);
    assert.equal(log.length, 1);
    assert.equal(log[0]!.action, action === 'accept' ? 'accept_all_by_author' : 'reject_all_by_author');
    const bulkCount = 'acceptedCount' in bulkOutcome ? bulkOutcome.acceptedCount : bulkOutcome.rejectedCount;
    assert.equal(log[0]!.count, bulkCount);
    assert.equal(bulkCount, listedTargets.length - 1);
  });

  test(`[folio] bulk ${action} on 220+ mixed changes finishes well under 30 s with exact results and one journal entry`, async (t) => {
    const bytes = await buildMixedSyntheticDoc({
      insertions: 70,
      deletions: 70,
      replacements: 25,
      paraMarksIns: 10,
      paraMarksDel: 10,
      tableRows: 18,
    });
    const { hub, docId, opened } = await openDoc(t, bytes);
    const listedTargets = opened.snapshot.trackedChanges.filter((c) => c.author === AUTHOR);
    assert.ok(listedTargets.length >= 220, `expected >= 220 changes, got ${listedTargets.length}`);

    const t0 = performance.now();
    const outcome = action === 'accept'
      ? await hub.acceptAllChanges(docId, AUTHOR)
      : await hub.rejectAllChanges(docId, AUTHOR);
    const elapsedMs = performance.now() - t0;

    const count = 'acceptedCount' in outcome ? outcome.acceptedCount : outcome.rejectedCount;
    assert.equal(count, listedTargets.length - 1, outcome.decisionMessage);
    assert.equal(outcome.unresolved.length, 1);
    assert.equal(outcome.snapshot.comments.length, 3);
    assert.equal(outcome.snapshot.trackedChanges.length, 2);
    assert.ok(outcome.snapshot.trackedChanges.some((c) => c.author === THIRD_PARTY && c.newText === 'zostaje nietknięta'));

    const remainingAuthorChange = outcome.snapshot.trackedChanges.find((c) => c.author === AUTHOR)!;
    assert.equal(
      action === 'accept' ? remainingAuthorChange.oldText : remainingAuthorChange.newText,
      action === 'accept' ? 'skreślony z komentarzem' : 'wstawiony z komentarzem',
    );
    // Spot-check resulting text in body + table
    const p1 = outcome.snapshot.anchors.find((a) => a.anchorId === 'p_001')!;
    assert.equal(
      p1.visibleText,
      action === 'accept'
        ? 'Paragraf 1 umowy dotyczy dodanego warunku nr 1 oraz zasad rozliczeń.'
        : 'Paragraf 1 umowy dotyczy  oraz zasad rozliczeń.',
    );
    const log = hub.getDecisionLog(docId);
    assert.equal(log.length, 1);
    assert.equal(log[0]!.count, count);
    assert.ok(elapsedMs < 15_000, `bulk ${action} on ${listedTargets.length} changes took ${Math.round(elapsedMs)} ms (target < 15000 ms)`);
  });
}

test('[folio] bulk accept with two deletions inside one comment resolves the first and preserves the comment on the second', async (t) => {
  const xml = [
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>`,
    `<w:p><w:r><w:t xml:space="preserve">Akapit pierwszy </w:t></w:r><w:ins w:id="1" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:t>ok</w:t></w:r></w:ins></w:p>`,
    `<w:p><w:commentRangeStart w:id="1"/>` +
    `<w:del w:id="2" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:delText>część pierwsza </w:delText></w:r></w:del>` +
    `<w:del w:id="3" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:delText>część druga</w:delText></w:r></w:del>` +
    `<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>`,
    `</w:body></w:document>`,
  ].join('');
  const commentsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${W}>` +
    `<w:comment w:id="1" w:author="${THIRD_PARTY}" w:date="${DATE}"><w:p><w:r><w:t>Komentarz na dwóch skreśleniach.</w:t></w:r></w:p></w:comment>` +
    `</w:comments>`;
  const zip = new JSZip();
  zip.file('word/document.xml', xml);
  zip.file('word/comments.xml', commentsXml);
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });

  const { hub, docId } = await openDoc(t, bytes);
  const res = await hub.acceptAllChanges(docId, AUTHOR);
  assert.equal(res.acceptedCount, 2, res.decisionMessage);
  assert.equal(res.unresolved.length, 1);
  assert.equal(res.snapshot.comments.length, 1);
  assert.equal(res.snapshot.trackedChanges.length, 1);
  assert.equal(res.snapshot.trackedChanges[0]!.oldText, 'część druga');
});

test('[folio] DEC-03: bulk accept still refuses completely when any target change is flagged needsVerification', async (t) => {
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>` +
    `<w:p><w:r><w:t>Paragraf pierwszy umowy o świadczenie usług.</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>Paragraf drugi o odpowiedzialności stron.</w:t></w:r></w:p>` +
    `</w:body></w:document>`,
  );
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
  const { hub, docId } = await openDoc(t, bytes);

  const p1 = await hub.executeMcpTool('propose_edit', {
    docId,
    anchorId: 'p_001',
    oldText: 'usług',
    newText: 'usług prawnych',
    reason: 'Doprecyzowanie zakresu.',
  }) as { status: string };
  assert.equal(p1.status, 'applied');

  const p2 = await hub.executeMcpTool('propose_edit', {
    docId,
    anchorId: 'p_002',
    oldText: 'stron',
    newText: 'stron zgodnie z art. 471 k.c.',
    reason: 'Powołanie podstawy prawnej bez weryfikacji.',
  }) as { status: string };
  assert.equal(p2.status, 'applied');

  const accepted = await hub.acceptAllChanges(docId, 'Asystent');
  assert.equal(accepted.acceptedCount, 0);
  assert.match(accepted.decisionMessage, /do sprawdzenia/i);
  assert.equal(hub.getDecisionLog(docId).length, 0);
  assert.equal(accepted.snapshot.trackedChanges.length, 2);

  const rejected = await hub.rejectAllChanges(docId, 'Asystent');
  assert.equal(rejected.rejectedCount, 2);
  assert.equal(hub.getDecisionLog(docId).length, 1);
  assert.equal(rejected.snapshot.trackedChanges.length, 0);
});

test('[folio] bisection isolates a single failing change in O(log N) batch commits instead of O(N) single commits', async (t) => {
  const parts: string[] = [];
  for (let i = 1; i <= 20; i++) {
    parts.push(
      `<w:p><w:r><w:t xml:space="preserve">Punkt ${i}: </w:t></w:r>` +
      `<w:ins w:id="${i}" w:author="${AUTHOR}" w:date="${DATE}"><w:r><w:t>zmiana ${i}</w:t></w:r></w:ins></w:p>`,
    );
  }
  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${parts.join('')}</w:body></w:document>`);
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });

  const { hub, docId } = await openDoc(t, bytes);
  const session = (hub as unknown as { sessions: Map<string, Record<string, unknown>> }).sessions.get(docId)!;
  const origCommitDecisions = session.commitDecisions as (plans: Array<{ changeId: string }>, action: string, isolate?: boolean) => Promise<string | null>;
  let totalCalls = 0;
  let singleCalls = 0;
  session.commitDecisions = function (this: unknown, plans: Array<{ changeId: string }>, action: string, isolate?: boolean) {
    totalCalls += 1;
    if (plans.length === 1) singleCalls += 1;
    if (plans.some((p) => p.changeId === 'chg_13')) {
      return Promise.resolve('nie zastosowano: symulowana odmowa pojedynczej zmiany chg_13.');
    }
    return origCommitDecisions.call(this, plans, action, isolate);
  };

  const res = await hub.acceptAllChanges(docId, AUTHOR);
  assert.equal(res.acceptedCount, 19);
  assert.deepEqual(res.unresolved.map((u) => u.changeId), ['chg_13']);
  assert.ok(singleCalls <= 4, `expected <= 4 single calls via bisection, got ${singleCalls}`);
  assert.ok(totalCalls <= 12, `expected <= 12 total commitDecisions calls, got ${totalCalls}`);
});
