import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { assistantTraces, foreignContent } from '../../tests/helpers/word-output-checks';
import { confirmationOf } from '../../tests/acceptance/r4-helpers';
import { ENGINES, type EngineKind } from '../../tests/helpers/engines';

const LAWYER = 'mec. Anna Nowak';
const OTHER = 'Kontrahent Jan';
const THIRD_PARTY = 'Recenzent Trzeci';
const DATE = '2026-03-01T12:00:00Z';

const DOC_NS = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'mc:Ignorable="w14 w15"',
].join(' ');

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

function googSdt(index: number, inner: string): string {
  return `<w:sdt><w:sdtPr><w:tag w:val="goog_rdk_${index}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
}

function run(text: string): string {
  return `<w:r><w:rPr><w:rtl w:val="0"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
}

function delRun(text: string): string {
  return `<w:r><w:rPr><w:rtl w:val="0"/></w:rPr><w:delText xml:space="preserve">${text}</w:delText></w:r>`;
}

/**
 * Builds a synthetic `.docx` reproducing the OOXML quirks of a Google Docs redline export:
 * - every tracked change wrapped in `<w:sdt><w:sdtPr><w:tag w:val="goog_rdk_N"/></w:sdtPr><w:sdtContent>…</w:sdtContent></w:sdt>`
 * - all revision elements reusing `w:id="0"`
 * - empty `<w:del w:id="0" …/>` and content-less `<w:ins w:id="0" …><w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r></w:ins>`
 * - trailing empty `<w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r>` inside a real `<w:ins>`
 * - comment range markers inside `w:sdt` and bare `<w:r><w:commentReference w:id="…"/></w:r>` inside another author's `<w:ins>`
 * - a multi-paragraph comment in `word/comments.xml` with a blank paragraph holding `<w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r>`
 * - a block-level `<w:sdt>` later in the document (to verify inline `w:sdt` edits do not shift block `w:sdtContent` scope counters)
 * - an author-less no-op `<w:tblGridChange w:id="0">` (old grid == new grid)
 */
async function buildGoogleDocsRedlineDocx(): Promise<Buffer> {
  const p1 = `<w:p w14:paraId="00000001">${run('Umowa o świadczenie usług zawarta w Warszawie.')}</w:p>`;
  const p2 = `<w:p w14:paraId="00000002">${run('Strony ustalają miesięczny harmonogram rozliczeń.')}</w:p>`;
  const p3 =
    `<w:p w14:paraId="00000003">` +
    run('Termin płatności wynosi ') +
    googSdt(1, `<w:del w:id="0" w:author="${OTHER}" w:date="${DATE}">${delRun('14 dni')}</w:del>`) +
    googSdt(2, `<w:ins w:id="0" w:author="${OTHER}" w:date="${DATE}">${run('30 dni')}<w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r></w:ins>`) +
    `<w:del w:id="0" w:author="${OTHER}" w:date="${DATE}"/>` +
    `<w:ins w:id="0" w:author="${OTHER}" w:date="${DATE}"><w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r></w:ins>` +
    run(' od doręczenia faktury.') +
    `</w:p>`;
  const p4 =
    `<w:p w14:paraId="00000004">` +
    run('Kara umowna ') +
    googSdt(3, `<w:commentRangeStart w:id="0"/>${run('nie przekracza ')}`) +
    googSdt(4, `<w:ins w:id="0" w:author="${OTHER}" w:date="${DATE}">${run('dziesięciu procent')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:ins>`) +
    run(' wynagrodzenia, z zastrzeżeniem ') +
    googSdt(5, `<w:del w:id="0" w:author="${OTHER}" w:date="${DATE}">${delRun('odszkodowania uzupełniającego')}</w:del>`) +
    run('.') +
    `</w:p>`;
  const p5 = googSdt(
    6,
    `<w:p w14:paraId="00000005">${run('Postanowienie końcowe w kontrolce blokowej pozostaje bez zmian.')}</w:p>`,
  );
  const tbl =
    `<w:tbl>` +
    `<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/>` +
    `<w:tblGridChange w:id="0"><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid></w:tblGridChange>` +
    `</w:tblGrid>` +
    `<w:tr><w:tc><w:p w14:paraId="00000006">${run('Stawka bazowa')}</w:p></w:tc>` +
    `<w:tc><w:p w14:paraId="00000007">${googSdt(7, `<w:ins w:id="0" w:author="${OTHER}" w:date="${DATE}">${run('1000 PLN')}</w:ins>`)}</w:p></w:tc></w:tr>` +
    `</w:tbl>`;

  const commentsXml =
    `${HEAD}<w:comments ${DOC_NS}>` +
    `<w:comment w:id="0" w:author="${OTHER}" w:date="${DATE}">` +
    `<w:p w14:paraId="000000A1">${run('Proszę potwierdzić limit kary.')}</w:p>` +
    `<w:p w14:paraId="000000A2"><w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r></w:p>` +
    `<w:p w14:paraId="000000A3">${run('Drugi akapit uwagi kontrahenta.')}</w:p>` +
    `</w:comment>` +
    `</w:comments>`;

  const commentsExXml =
    `${HEAD}<w15:commentsEx ${DOC_NS}>` +
    `<w15:commentEx w15:paraId="000000A3" w15:done="0"/>` +
    `</w15:commentsEx>`;

  const zip = new JSZip();
  zip.file('word/document.xml', `${HEAD}<w:document ${DOC_NS}><w:body>${p1}${p2}${p3}${p4}${p5}${tbl}</w:body></w:document>`);
  zip.file('word/comments.xml', commentsXml);
  zip.file('word/commentsExtended.xml', commentsExXml);
  const full = await withPackageSkeleton(zip);
  return Buffer.from(await full.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

async function openWorkspace(t: test.TestContext, bytes: Buffer, engine: EngineKind = 'folio') {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-gdocs-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const fileName = 'umowa-gdocs.docx';
  fs.writeFileSync(path.join(dir, fileName), bytes);
  const hub = new LexDocxHubService(dir, LAWYER);
  t.after(() => hub.close());
  const opened = await hub.openDocument(fileName, 'review');
  return { dir, fileName, hub, opened };
}

test('[folio] Google Docs redline: open, propose_edit, propose_comment, single accept/reject, comment resolve, and .klient.docx export', async (t) => {
  const original = await buildGoogleDocsRedlineDocx();
  const { hub, opened } = await openWorkspace(t, original);

  const snap0 = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
    docRevision: number;
    anchors: Array<{ anchorId: string; visibleText: string }>;
    trackedChanges: Array<{ changeId: string; author: string; kind: string; anchorId: string; oldText: string; newText: string; resolutionMessage?: string }>;
    comments: Array<{ id: string; author: string; resolved?: boolean }>;
    clientExportBlockers: string[];
    cleanExportBlockers: string[];
  };

  // All 5 real tracked changes are listed and decidable; empty marks and author-less no-op tblGridChange are gone.
  assert.equal(snap0.trackedChanges.length, 5);
  assert.deepEqual(snap0.trackedChanges.filter((c) => c.resolutionMessage), [], 'every change must be decidable');
  assert.deepEqual(snap0.clientExportBlockers, []);
  assert.equal(snap0.cleanExportBlockers.length, 1);
  assert.match(snap0.cleanExportBlockers[0]!, /Przyjmij lub odrzuć każdą z tych zmian/);

  // propose_edit on a clean paragraph
  const edit = await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: 'p_001',
    oldText: 'Warszawie',
    newText: 'Krakowie',
    reason: 'Zmiana miejsca zawarcia.',
  }) as { status: string; reason?: string };
  assert.equal(edit.status, 'applied', edit.reason);

  // propose_comment on a clean paragraph (touches word/comments.xml with Google Docs empty runs)
  const comment = await hub.executeMcpTool('propose_comment', {
    docId: opened.docId,
    anchorId: 'p_002',
    quote: 'harmonogram',
    body: 'Warto doprecyzować termin raportowania.',
    category: 'question',
  }) as { status: string; reason?: string };
  assert.equal(comment.status, 'applied', comment.reason);

  // Single accept (deletion in p_003) and single reject (deletion in p_004)
  const delP3 = snap0.trackedChanges.find((c) => c.anchorId === 'p_003' && c.oldText.includes('14 dni'))!;
  const delP4 = snap0.trackedChanges.find((c) => c.anchorId === 'p_004' && c.oldText.includes('odszkodowania'))!;
  const accepted = await hub.resolveChange(opened.docId, delP3.changeId, 'accept');
  assert.equal(accepted.result.status, 'applied', accepted.result.reason);
  const rejected = await hub.resolveChange(opened.docId, delP4.changeId, 'reject');
  assert.equal(rejected.result.status, 'applied', rejected.result.reason);

  // Resolve the other side's comment thread
  const foreignComment = snap0.comments.find((c) => c.author === OTHER)!;
  assert.ok(foreignComment);
  const resolvedThread = await hub.resolveCommentThread(opened.docId, foreignComment.id, true);
  assert.equal(resolvedThread.snapshot.comments.find((c) => c.id === foreignComment.id)?.resolved, true);

  // Export .klient.docx (redline): keeps undecided changes of the other side with exact author/date/text and zero Assistant traces
  const redline = await hub.exportForClient(opened.docId, 'redline', LAWYER);
  const redlineBytes = fs.readFileSync(redline.outputPath);
  assert.deepEqual(await assistantTraces(redlineBytes), []);
  const fc = await foreignContent(redlineBytes, ['Asystent', LAWYER]);
  assert.deepEqual(fc.revisions, [
    `word/document.xml|ins|${OTHER}|${DATE}|1000 PLN`,
    `word/document.xml|ins|${OTHER}|${DATE}|30 dni`,
    `word/document.xml|ins|${OTHER}|${DATE}|dziesięciu procent`,
  ]);
  assert.equal(fc.comments.length, 1);
  assert.ok(fc.comments[0]!.startsWith(`${OTHER}|${DATE}|`));
});

test('[folio] Google Docs redline: bulk accept by author enables clean .final.docx export', async (t) => {
  const original = await buildGoogleDocsRedlineDocx();
  const { hub, opened } = await openWorkspace(t, original);

  const bulk = await hub.acceptAllChanges(opened.docId, OTHER);
  assert.equal(bulk.unresolved.length, 0, bulk.decisionMessage);

  const snapAfter = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
    docRevision: number;
    trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }>;
    cleanExportBlockers: string[];
  };
  assert.equal(snapAfter.trackedChanges.length, 0);
  assert.deepEqual(snapAfter.cleanExportBlockers, []);

  const clean = await hub.exportForClient(opened.docId, 'clean', LAWYER, confirmationOf(snapAfter));
  const finalBytes = fs.readFileSync(clean.outputPath);
  assert.deepEqual(await assistantTraces(finalBytes), []);
  const left = await foreignContent(finalBytes, []);
  assert.deepEqual(left.revisions, []);
  assert.deepEqual(left.comments, []);
});

test('[folio] Google Docs redline: bulk reject by author resolves all other-side changes and enables .final.docx export', async (t) => {
  const original = await buildGoogleDocsRedlineDocx();
  const { hub, opened } = await openWorkspace(t, original);

  const bulk = await hub.rejectAllChanges(opened.docId, OTHER);
  assert.equal(bulk.unresolved.length, 0, bulk.decisionMessage);

  const snapAfter = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
    docRevision: number;
    trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }>;
    cleanExportBlockers: string[];
  };
  assert.equal(snapAfter.trackedChanges.length, 0);
  assert.deepEqual(snapAfter.cleanExportBlockers, []);

  const clean = await hub.exportForClient(opened.docId, 'clean', LAWYER, confirmationOf(snapAfter));
  const finalBytes = fs.readFileSync(clean.outputPath);
  const left = await foreignContent(finalBytes, []);
  assert.deepEqual(left.revisions, []);
  assert.deepEqual(left.comments, []);
});

test('[folio] strict rule unchanged when revision w:ids are unique: author-less no-op tblGridChange is NOT dropped', async (t) => {
  const body =
    `<w:p w14:paraId="00000001"><w:ins w:id="1" w:author="${OTHER}" w:date="${DATE}">${run('Tekst')}</w:ins></w:p>` +
    `<w:tbl><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/>` +
    `<w:tblGridChange w:id="2"><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid></w:tblGridChange>` +
    `</w:tblGrid><w:tr><w:tc><w:p w14:paraId="00000002">${run('A')}</w:p></w:tc><w:tc><w:p w14:paraId="00000003">${run('B')}</w:p></w:tc></w:tr></w:tbl>`;
  const zip = new JSZip();
  zip.file('word/document.xml', `${HEAD}<w:document ${DOC_NS}><w:body>${body}</w:body></w:document>`);
  const bytes = Buffer.from(await (await withPackageSkeleton(zip)).generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));

  const { hub, opened } = await openWorkspace(t, bytes);
  const snap = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { cleanExportBlockers: string[] };
  assert.ok(snap.cleanExportBlockers.some((b) => /zmiana siatki tabeli/.test(b)), 'strict file without duplicate IDs keeps tblGridChange blocker');
});

/**
 * Synthetic Google-Docs-like fixture with block-level `<w:sdt><w:sdtPr><w:tag w:val="goog_rdk_N"/></w:sdtPr>`
 * controls wrapping paragraphs whose paragraph marks carry tracked insertions (`<w:pPr><w:rPr><w:ins .../></w:rPr></w:pPr>`):
 * - Case A: single block `<w:sdt>` followed by a plain `<w:p>` (carrying another author's inline `<w:ins>`)
 * - Case C: chain of two consecutive block `<w:sdt>`s, each with an inserted paragraph mark and an inline `<w:ins>`
 * - Case D: plain `<w:p>` with inserted paragraph mark followed by a block `<w:sdt>`
 * - Untouched trailing block `<w:sdt>` holding a third-party tracked change and a third-party comment
 */
async function buildBlockSdtInsertedMarksDocx(): Promise<Buffer> {
  const insMark = (id: number, author = OTHER) =>
    `<w:pPr><w:rPr><w:ins w:id="${id}" w:author="${author}" w:date="${DATE}"/></w:rPr></w:pPr>`;

  // Case A: block sdt + plain p (carrying untouched third-party inline insertion)
  const p1 = googSdt(
    10,
    `<w:p w14:paraId="00000001">${insMark(1)}` +
    run('Pierwsza część zdania ') +
    `<w:ins w:id="2" w:author="${OTHER}" w:date="${DATE}">${run('wstawka ')}</w:ins>` +
    `</w:p>`,
  );
  const p2 =
    `<w:p w14:paraId="00000002">` +
    run('oraz druga część z ') +
    `<w:ins w:id="3" w:author="${THIRD_PARTY}" w:date="${DATE}">${run('zastrzeżeniem trzeciej strony')}</w:ins>` +
    run('.') +
    `</w:p>`;

  // Case C: two consecutive block sdts (chain of inserted paragraph marks + inline insertions) followed by plain p
  const p3 = googSdt(
    11,
    `<w:p w14:paraId="00000003">${insMark(4)}` +
    `<w:ins w:id="5" w:author="${OTHER}" w:date="${DATE}">${run('Dodany akapit pierwszy.')}</w:ins>` +
    `</w:p>`,
  );
  const p4 = googSdt(
    12,
    `<w:p w14:paraId="00000004">${insMark(6)}` +
    `<w:ins w:id="7" w:author="${OTHER}" w:date="${DATE}">${run('Dodany akapit drugi.')}</w:ins>` +
    `</w:p>`,
  );
  const p5 = `<w:p w14:paraId="00000005">${run('Akapit bazowy po łańcuchu.')}</w:p>`;

  // Case D: plain p with inserted mark followed by block sdt
  const p6 = `<w:p w14:paraId="00000006">${insMark(8)}${run('Początek sprzed kontrolki ')}</w:p>`;
  const p7 = googSdt(
    13,
    `<w:p w14:paraId="00000007">${run('i ciąg dalszy w kontrolce.')}</w:p>`,
  );

  // Untouched block sdt with third-party change and third-party comment
  const p8 = googSdt(
    14,
    `<w:p w14:paraId="00000008">` +
    `<w:commentRangeStart w:id="1"/>${run('Klauzula nienaruszona ')}` +
    `<w:ins w:id="9" w:author="${THIRD_PARTY}" w:date="${DATE}">${run('strony trzeciej')}</w:ins>` +
    `<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>${run('.')}` +
    `</w:p>`,
  );

  const commentsXml =
    `${HEAD}<w:comments ${DOC_NS}>` +
    `<w:comment w:id="1" w:author="${THIRD_PARTY}" w:date="${DATE}">` +
    `<w:p w14:paraId="000000B1">${run('Komentarz osoby trzeciej.')}</w:p>` +
    `</w:comment>` +
    `</w:comments>`;

  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `${HEAD}<w:document ${DOC_NS}><w:body>${p1}${p2}${p3}${p4}${p5}${p6}${p7}${p8}</w:body></w:document>`,
  );
  zip.file('word/comments.xml', commentsXml);
  const full = await withPackageSkeleton(zip);
  return Buffer.from(await full.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

for (const engine of ENGINES) {
  test(`[${engine}] Google Docs block w:sdt inserted paragraph mark: single reject merges paragraphs and keeps other authors untouched`, async (t) => {
    const original = await buildBlockSdtInsertedMarksDocx();
    const { dir, hub, opened } = await openWorkspace(t, original, engine);

    // Single reject of Case A mark (w:ins:1 inside goog_rdk_10)
    const r1 = await hub.resolveChange(opened.docId, 'part:word/document.xml:w:ins:1', 'reject');
    assert.equal(r1.result.status, 'applied', r1.result.reason);

    // Single reject of Case C first mark (w:ins:4 inside goog_rdk_11, followed by goog_rdk_12 carrying w:ins:6)
    const r4 = await hub.resolveChange(opened.docId, 'part:word/document.xml:w:ins:4', 'reject');
    assert.equal(r4.result.status, 'applied', r4.result.reason);

    // Single reject of Case D mark (w:ins:8 on plain p followed by goog_rdk_13)
    const r8 = await hub.resolveChange(opened.docId, 'part:word/document.xml:w:ins:8', 'reject');
    assert.equal(r8.result.status, 'applied', r8.result.reason);

    const snap = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
      anchors: Array<{ anchorId: string; visibleText: string }>;
      trackedChanges: Array<{ changeId: string; author: string }>;
    };
    const texts = snap.anchors.map((a) => a.visibleText);
    assert.ok(texts.some((txt) => txt.includes('Pierwsza część zdania') && txt.includes('oraz druga część z')), `Case A must merge: ${JSON.stringify(texts)}`);
    assert.ok(texts.some((txt) => txt.includes('Początek sprzed kontrolki ') && txt.includes('i ciąg dalszy w kontrolce.')), `Case D must merge: ${JSON.stringify(texts)}`);

    // Third-party revisions and comment must be untouched; emptied goog_rdk_10/11 gone, untouched goog_rdk_13/14 kept
    const workBytes = fs.readFileSync(path.join(dir, 'umowa-gdocs.asystent.docx'));
    const workXml = await (await JSZip.loadAsync(workBytes)).file('word/document.xml')!.async('string');
    assert.doesNotMatch(workXml, /goog_rdk_10/, 'emptied goog_rdk_10 wrapper removed');
    assert.doesNotMatch(workXml, /goog_rdk_11/, 'emptied goog_rdk_11 wrapper removed');
    assert.match(workXml, /goog_rdk_13/, 'target block sdt goog_rdk_13 preserved');
    assert.match(workXml, /goog_rdk_14/, 'untouched block sdt goog_rdk_14 preserved');

    const fc = await foreignContent(workBytes, ['Asystent', LAWYER, OTHER]);
    assert.deepEqual(fc.revisions, [
      `word/document.xml|ins|${THIRD_PARTY}|${DATE}|strony trzeciej`,
      `word/document.xml|ins|${THIRD_PARTY}|${DATE}|zastrzeżeniem trzeciej strony`,
    ]);
    assert.equal(fc.comments.length, 1);
    assert.ok(fc.comments[0]!.startsWith(`${THIRD_PARTY}|${DATE}|`));
  });

  test(`[${engine}] Google Docs block w:sdt inserted paragraph marks: bulk reject by author leaves other authors untouched and allows clean .final.docx export`, async (t) => {
    const original = await buildBlockSdtInsertedMarksDocx();
    const { dir, hub, opened } = await openWorkspace(t, original, engine);

    const bulk = await hub.rejectAllChanges(opened.docId, OTHER);
    assert.equal(bulk.unresolved.length, 0, bulk.decisionMessage);
    assert.equal(bulk.rejectedCount, 7, 'all 4 block-SDT paragraph marks + 3 inline insertions of OTHER rejected');

    // Third-party revisions and comment must survive untouched
    const workBytes = fs.readFileSync(path.join(dir, 'umowa-gdocs.asystent.docx'));
    const fc = await foreignContent(workBytes, ['Asystent', LAWYER]);
    assert.deepEqual(fc.revisions, [
      `word/document.xml|ins|${THIRD_PARTY}|${DATE}|strony trzeciej`,
      `word/document.xml|ins|${THIRD_PARTY}|${DATE}|zastrzeżeniem trzeciej strony`,
    ]);
    assert.equal(fc.comments.length, 1);
    assert.ok(fc.comments[0]!.startsWith(`${THIRD_PARTY}|${DATE}|`));

    // Accept the third-party changes and verify clean X.final.docx export succeeds
    const accThird = await hub.acceptAllChanges(opened.docId, THIRD_PARTY);
    assert.equal(accThird.unresolved.length, 0, accThird.decisionMessage);

    const snapAfter = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
      docRevision: number;
      anchors: Array<{ anchorId: string; visibleText: string }>;
      trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }>;
      cleanExportBlockers: string[];
    };
    assert.equal(snapAfter.trackedChanges.length, 0);
    assert.deepEqual(snapAfter.cleanExportBlockers, []);
    assert.deepEqual(
      snapAfter.anchors.map((a) => a.visibleText),
      [
        'Pierwsza część zdania oraz druga część z zastrzeżeniem trzeciej strony.',
        'Akapit bazowy po łańcuchu.',
        'Początek sprzed kontrolki i ciąg dalszy w kontrolce.',
        'Klauzula nienaruszona strony trzeciej.',
      ],
    );

    const clean = await hub.exportForClient(opened.docId, 'clean', LAWYER, confirmationOf(snapAfter));
    const finalBytes = fs.readFileSync(clean.outputPath);
    assert.deepEqual(await assistantTraces(finalBytes), []);
    const left = await foreignContent(finalBytes, []);
    assert.deepEqual(left.revisions, []);
    assert.deepEqual(left.comments, []);
  });
}

test('[folio] block w:sdt reject refuses semantic content controls and paragraphs carrying sectPr or foreign pPrChange', async (t) => {
  const semanticBody =
    `<w:sdt><w:sdtPr><w:alias w:val="PoleKlauzuli"/><w:id w:val="99"/></w:sdtPr><w:sdtContent>` +
    `<w:p w14:paraId="00000001"><w:pPr><w:rPr><w:ins w:id="1" w:author="${OTHER}" w:date="${DATE}"/></w:rPr></w:pPr>${run('W kontrolce.')}</w:p>` +
    `</w:sdtContent></w:sdt>` +
    `<w:p w14:paraId="00000002">${run('Następny.')}</w:p>`;
  const zip1 = new JSZip();
  zip1.file('word/document.xml', `${HEAD}<w:document ${DOC_NS}><w:body>${semanticBody}</w:body></w:document>`);
  const bytes1 = Buffer.from(await (await withPackageSkeleton(zip1)).generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const ws1 = await openWorkspace(t, bytes1, 'folio');
  const res1 = await ws1.hub.resolveChange(ws1.opened.docId, 'part:word/document.xml:w:ins:1', 'reject');
  assert.equal(res1.result.status, 'rejected', 'semantic Word content control must not be silently dropped');

  const pPrChangeBody =
    googSdt(
      1,
      `<w:p w14:paraId="00000001"><w:pPr>` +
      `<w:rPr><w:ins w:id="1" w:author="${OTHER}" w:date="${DATE}"/></w:rPr>` +
      `<w:pPrChange w:id="2" w:author="${THIRD_PARTY}" w:date="${DATE}"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange>` +
      `</w:pPr>${run('Z cudzą zmianą właściwości.')}</w:p>`,
    ) +
    `<w:p w14:paraId="00000002">${run('Następny.')}</w:p>`;
  const zip2 = new JSZip();
  zip2.file('word/document.xml', `${HEAD}<w:document ${DOC_NS}><w:body>${pPrChangeBody}</w:body></w:document>`);
  const bytes2 = Buffer.from(await (await withPackageSkeleton(zip2)).generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const ws2 = await openWorkspace(t, bytes2, 'folio');
  const res2 = await ws2.hub.resolveChange(ws2.opened.docId, 'part:word/document.xml:w:ins:1', 'reject');
  assert.equal(res2.result.status, 'rejected', 'paragraph with foreign pPrChange must not be silently discarded');
});

// Review R1: a semantic Word content control is never left or entered by the merge, emptied or not (both engines).
for (const engine of ENGINES) {
  const mark = (id: number) => `<w:pPr><w:rPr><w:ins w:id="${id}" w:author="${OTHER}" w:date="${DATE}"/></w:rPr></w:pPr>`;
  const cases: Array<{ label: string; body: string }> = [
    {
      label: 'P2 inside a data-bound control',
      body: `<w:p w14:paraId="00000001">${mark(1)}${run('Tekst P1.')}</w:p>` +
        `<w:sdt><w:sdtPr><w:alias w:val="Strona"/><w:id w:val="77"/><w:dataBinding w:xpath="/root/strona" w:storeItemID="{00000000-0000-0000-0000-000000000001}"/></w:sdtPr><w:sdtContent>` +
        `<w:p w14:paraId="00000002">${run('Wartość pola.')}</w:p></w:sdtContent></w:sdt>`,
    },
    {
      label: 'P1 leaves a locked control that it does not empty',
      body: `<w:sdt><w:sdtPr><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>` +
        `<w:p w14:paraId="00000003">${run('P0 w kontrolce.')}</w:p>` +
        `<w:p w14:paraId="00000001">${mark(1)}${run('Tekst P1.')}</w:p></w:sdtContent></w:sdt>` +
        `<w:p w14:paraId="00000002">${run('Następny.')}</w:p>`,
    },
    {
      label: 'P2 inside a placeholder control',
      body: `<w:p w14:paraId="00000001">${mark(1)}${run('Tekst P1.')}</w:p>` +
        `<w:sdt><w:sdtPr><w:id w:val="78"/><w:showingPlcHdr/></w:sdtPr><w:sdtContent>` +
        `<w:p w14:paraId="00000002">${run('Kliknij, aby wpisać.')}</w:p></w:sdtContent></w:sdt>`,
    },
  ];
  for (const { label, body } of cases) {
    test(`[${engine}] block w:sdt reject refuses to move text across a semantic content control: ${label}`, async (t) => {
      const zip = new JSZip();
      zip.file('word/document.xml', `${HEAD}<w:document ${DOC_NS}><w:body>${body}</w:body></w:document>`);
      const bytes = Buffer.from(await (await withPackageSkeleton(zip)).generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
      const ws = await openWorkspace(t, bytes, engine);
      const before = await (await JSZip.loadAsync((await ws.hub.getWorkingCopy(ws.opened.docId)).bytes)).file('word/document.xml')!.async('string');
      const res = await ws.hub.resolveChange(ws.opened.docId, 'part:word/document.xml:w:ins:1', 'reject');
      const after = await (await JSZip.loadAsync((await ws.hub.getWorkingCopy(ws.opened.docId)).bytes)).file('word/document.xml')!.async('string');
      assert.equal(res.result.status, 'rejected', `${label}: ${res.decisionMessage}`);
      assert.equal(after, before, `${label}: a refusal leaves the document as it was`);
      const bulk = await ws.hub.rejectAllChanges(ws.opened.docId, OTHER);
      assert.equal(bulk.rejectedCount, 0, `${label}: bulk too`);
    });
  }
}
