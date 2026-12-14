/**
 * Round R-TC: Regression tests for TC-01..TC-14 from docs/review/wywiad-wordcraft.md.
 *
 * All fixtures are generated deterministically by tests/helpers/r-tc-fixtures.ts (100% synthetic Polish
 * legal text; human/party names restricted to "Jan Kowalski", "Anna Nowak", "Prawnik", plus LexDocx's
 * built-in "Asystent" where the test case explicitly tests Assistant artifacts).
 *
 * Tests exposing genuine LexDocx bugs on `main` (not fixed in this test-only round) are marked `todo`
 * with exact code pointers and documented under „Znalezione błędy” in docs/review/runda-r-tc.md.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import type { EngineKind } from '../helpers/engines';
import { compareVersions } from '../../src/core/compare-versions';
import { exportCleanDocxToPdf } from '../../src/core/export-pdf';
import { extractPdfPages } from '../../src/core/pdf-text-extract';
import { documentSegments, viewA, viewR } from '../../src/core/revision-views';
import { LexDocxHubService } from '../../src/hub/hub-service';
import {
  createHubToolCaller,
  formatMcpToolResult,
  MCP_TOOL_ANNOTATIONS,
} from '../../src/mcp/hub-call';
import type { HubDescriptor } from '../../src/hub/discovery';
import { checkPackage, describeFindings, newFindings, parseXml } from '../helpers/ooxml-integrity';
import { assistantTraces } from '../helpers/word-output-checks';
import { getWordcraftCliPath, validateWithWordcraft } from '../helpers/wordcraft-oracle';
import {
  buildTc01Fixtures,
  buildTc02Fixtures,
  buildTc03Fixtures,
  buildTc04Fixtures,
  buildTc05Fixtures,
  buildTc06Fixture,
  buildTc07Fixtures,
  buildTc08Fixture,
  buildTc09Fixture,
  buildTc10Fixtures,
  buildTc11Fixtures,
  buildTc12Fixture,
  buildTc13Fixtures,
} from '../helpers/r-tc-fixtures';
import { call, ENGINES, inspect } from './helpers';

const LAWYER = 'Prawnik';
const FIXED_PDF_TS = '2026-12-08T12:00:00Z';

function sha256(buf: Uint8Array): string {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

interface WorkspaceCase {
  engine: EngineKind;
  hub: LexDocxHubService;
  dir: string;
  fileName: string;
  docId: string;
  original: Buffer;
  workingPath: string;
  cleanup(): void;
}

async function openSynthetic(
  engine: EngineKind,
  name: string,
  bytes: Buffer,
  author = LAWYER,
  mode: 'review' | 'draft' = 'review',
): Promise<WorkspaceCase> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), `lex-r-tc-${engine}-`));
  const fileName = `${name}.docx`;
  fs.writeFileSync(path.join(dir, fileName), bytes);
  const hub = new LexDocxHubService(dir, author);
  const opened = await hub.openDocument(fileName, mode);
  return {
    engine,
    hub,
    dir,
    fileName,
    docId: opened.docId,
    original: bytes,
    workingPath: opened.model.workingPath,
    cleanup: () => fs.rmSync(dir, { recursive: true, force: true }),
  };
}

async function readPartString(bytes: Uint8Array, partName: string): Promise<string | null> {
  const zip = await JSZip.loadAsync(bytes);
  const file = zip.file(partName);
  return file ? file.async('string') : null;
}

// ============================================================================
// Fixture determinism & base package integrity
// ============================================================================
test('R-TC fixtures are deterministic and all non-adversarial base packages have 0 checkPackage findings', async () => {
  const builders: Array<[string, () => Promise<Buffer>]> = [
    ['tc01-a', async () => (await buildTc01Fixtures()).a],
    ['tc01-b', async () => (await buildTc01Fixtures()).b],
    ['tc02-a', async () => (await buildTc02Fixtures()).a],
    ['tc02-b', async () => (await buildTc02Fixtures()).b],
    ['tc03-a', async () => (await buildTc03Fixtures()).a],
    ['tc03-b', async () => (await buildTc03Fixtures()).b],
    ['tc03-nested-a', async () => (await buildTc03Fixtures()).nestedA],
    ['tc03-nested-b', async () => (await buildTc03Fixtures()).nestedB],
    ['tc04-a', async () => (await buildTc04Fixtures()).a],
    ['tc04-b', async () => (await buildTc04Fixtures()).b],
    ['tc05-a', async () => (await buildTc05Fixtures()).a],
    ['tc05-b', async () => (await buildTc05Fixtures()).b],
    ['tc06', buildTc06Fixture],
    ['tc07-two-authors', async () => (await buildTc07Fixtures()).twoAuthors],
    ['tc07-same-assistant', async () => (await buildTc07Fixtures()).sameAuthorAssistant],
    ['tc07-same-lawyer', async () => (await buildTc07Fixtures()).sameAuthorLawyer],
    ['tc07-pure-ins-del', async () => (await buildTc07Fixtures()).pureInsWrappingDel],
    ['tc08', buildTc08Fixture],
    ['tc09', buildTc09Fixture],
    ['tc10-assistant', async () => (await buildTc10Fixtures()).assistantInHeaderAndFootnote],
    ['tc10-lawyer', async () => (await buildTc10Fixtures()).lawyerInHeaderAndFootnote],
    ['tc11-altname', async () => (await buildTc11Fixtures()).withAltNameAndDiacritics],
    ['tc11-nested-if', async () => (await buildTc11Fixtures()).withNestedIfPageField],
    ['tc12', buildTc12Fixture],
  ];

  for (const [label, build] of builders) {
    const first = await build();
    const second = await build();
    assert.equal(sha256(first), sha256(second), `${label}: generator must be byte-deterministic`);
    const findings = await checkPackage(first);
    assert.equal(findings.length, 0, `${label}: expected 0 checkPackage findings, got:\n${describeFindings(findings)}`);
  }
});

// ============================================================================
// TC-01: Expanded tags in word/settings.xml (#6125)
// ============================================================================
for (const engine of ENGINES) {
  test(`[${engine}] TC-01: expanded tags in word/settings.xml survive clean export without breaking XML`, async (t) => {
    const { a } = await buildTc01Fixtures();
    const c = await openSynthetic(engine, 'tc01-clean', a, LAWYER, 'review');
    t.after(c.cleanup);

    const exported = await c.hub.exportForClient(c.docId, 'clean', LAWYER);
    const outBytes = fs.readFileSync(exported.outputPath);
    const findings = await checkPackage(outBytes);
    assert.equal(findings.length, 0, `clean export checkPackage findings:\n${describeFindings(findings)}`);
    const settings = await readPartString(outBytes, 'word/settings.xml');
    assert.ok(settings, 'word/settings.xml should exist');
    assert.doesNotThrow(() => parseXml(settings), 'word/settings.xml must be well-formed XML');
    assert.ok(settings.includes('compatibilityMode'), 'compatSetting must be preserved');
  });
}

test(
  '[folio] TC-01: saving draft copy with expanded <w:trackRevisions></w:trackRevisions> keeps word/settings.xml well-formed',
  async (t) => {
    const { a } = await buildTc01Fixtures();
    const c = await openSynthetic('folio', 'tc01-draft', a, LAWYER, 'draft');
    t.after(c.cleanup);

    const snap = await inspect(c);
    const target = snap.anchors.find((item) => item.visibleText.includes('14 dni'))!;
    const edit = await call(c, 'propose_edit', {
      anchorId: target.anchorId,
      oldText: '14 dni',
      newText: '30 dni',
      reason: 'Zmiana terminu w trybie draft.',
      expectedDocRevision: snap.docRevision,
    });
    assert.equal(edit.status, 'applied', `draft propose_edit failed: ${edit.reason}`);

    const workingBytes = fs.readFileSync(c.workingPath);
    const findings = await checkPackage(workingBytes);
    assert.equal(findings.length, 0, `folio draft save checkPackage findings:\n${describeFindings(findings)}`);
  },
);

test('TC-01: compareVersions handles expanded tags in word/settings.xml cleanly', async () => {
  const { a, b } = await buildTc01Fixtures();
  const res = await compareVersions(a, b, { author: LAWYER });
  assert.equal(res.ok, true, `compareVersions failed: ${res.ok ? '' : res.reason}`);
  const findings = await checkPackage(res.bytes);
  assert.equal(findings.length, 0, `compareVersions output findings:\n${describeFindings(findings)}`);
});

// ============================================================================
// TC-02: Comment in table cell + reply thread (commentsExtended.xml) after compareVersions (#6273, #6274)
// ============================================================================
test('TC-02: compareVersions preserves table-cell comment and reply thread (commentsExtended.xml)', async (t) => {
  const { a, b } = await buildTc02Fixtures();
  const res = await compareVersions(a, b, { author: LAWYER });
  assert.equal(res.ok, true, `compareVersions failed: ${res.ok ? '' : res.reason}`);

  const findings = await checkPackage(res.bytes);
  assert.equal(findings.length, 0, `checkPackage findings:\n${describeFindings(findings)}`);

  const commentsXml = await readPartString(res.bytes, 'word/comments.xml');
  assert.ok(commentsXml, 'word/comments.xml must be preserved after compareVersions');
  assert.ok(commentsXml.includes('Proszę doprecyzować zakres dokumentacji.'), 'root comment body must be preserved');
  assert.ok(commentsXml.includes('Zakres określa załącznik nr 1.'), 'reply comment body must be preserved');

  const commentsExtXml = await readPartString(res.bytes, 'word/commentsExtended.xml');
  assert.ok(commentsExtXml, 'word/commentsExtended.xml must be preserved after compareVersions');
  assert.match(commentsExtXml, /paraIdParent="[0-9A-Fa-f]{8}"/, 'reply paraIdParent link must be preserved');

  // Verify the compared package opens cleanly in every active engine and exposes the comment thread + tracked change.
  for (const engine of ENGINES) {
    const c = await openSynthetic(engine, `tc02-open-${engine}`, Buffer.from(res.bytes), LAWYER);
    t.after(c.cleanup);
    const snap = await inspect(c);
    assert.ok(snap.comments.length >= 1, `${engine}: preserved comment thread must be visible in snapshot`);
    assert.ok(snap.trackedChanges.length >= 1, `${engine}: body diff (14 -> 30) must be visible in snapshot`);
  }
});

// ============================================================================
// TC-03: Content control w:sdt inside table cell in compareVersions and propose_edit (#6291)
// ============================================================================
test('TC-03: compareVersions preserves w:sdt content inside table cell (single and nested)', async () => {
  const { a, b, nestedA, nestedB } = await buildTc03Fixtures();

  for (const [label, left, right] of [
    ['single-sdt', a, b],
    ['nested-sdt', nestedA, nestedB],
  ] as const) {
    const res = await compareVersions(left, right, { author: LAWYER });
    assert.equal(res.ok, true, `${label}: compareVersions failed: ${res.ok ? '' : res.reason}`);

    const findings = await checkPackage(res.bytes);
    assert.equal(findings.length, 0, `${label}: checkPackage findings:\n${describeFindings(findings)}`);

    const outDocXml = await readPartString(res.bytes, 'word/document.xml');
    assert.ok(outDocXml, `${label}: document.xml missing`);
    const segs = documentSegments(outDocXml);
    const acceptedText = viewA(segs);
    const rejectedText = viewR(segs);
    assert.ok(acceptedText.includes('30 dni'), `${label}: Accept view must include updated SDT text "30 dni"`);
    assert.ok(rejectedText.includes('14 dni'), `${label}: Reject view must include original SDT text "14 dni"`);
    assert.ok(acceptedText.includes('Anna Nowak'), `${label}: SDT content must not be wiped`);
  }
});

for (const engine of ENGINES) {
  test(`[${engine}] TC-03: propose_edit inside w:sdt in table cell preserves SDT and exports cleanly`, async (t) => {
    const { a } = await buildTc03Fixtures();
    const c = await openSynthetic(engine, 'tc03-sdt-edit', a, LAWYER);
    t.after(c.cleanup);

    const snap = await inspect(c);
    const cellAnchor = snap.anchors.find((item) => item.visibleText.includes('14 dni'));
    assert.ok(cellAnchor, 'anchor for table cell containing w:sdt must exist');

    const editRes = await call(c, 'propose_edit', {
      anchorId: cellAnchor.anchorId,
      oldText: '14 dni',
      newText: '30 dni',
      reason: 'Wydłużenie terminu zapłaty.',
      expectedDocRevision: snap.docRevision,
    });
    assert.equal(editRes.status, 'applied', `propose_edit inside SDT cell rejected: ${editRes.reason}`);

    const workingBytes = fs.readFileSync(c.workingPath);
    const workingDoc = await readPartString(workingBytes, 'word/document.xml');
    assert.ok(workingDoc?.includes('<w:sdt>'), 'working copy must preserve <w:sdt> wrapper');
    const workingFindings = await checkPackage(workingBytes);
    assert.equal(workingFindings.length, 0, `working copy findings:\n${describeFindings(workingFindings)}`);

    const exported = await c.hub.exportForClient(c.docId, 'redline', LAWYER);
    const clientBytes = fs.readFileSync(exported.outputPath);
    assert.deepEqual(await assistantTraces(clientBytes), [], 'client export must contain 0 assistant traces');
    const clientFindings = await checkPackage(clientBytes);
    assert.equal(clientFindings.length, 0, `client export findings:\n${describeFindings(clientFindings)}`);
  });
}

// ============================================================================
// TC-04: Collisions of numbering.xml, styles.xml and media/image1.png in compareVersions (#5571)
// ============================================================================
test('TC-04: compareVersions handles colliding numbering.xml, styles.xml and media/image1.png without corruption', async (t) => {
  const { a, b, pngA, pngB } = await buildTc04Fixtures();
  const res = await compareVersions(a, b, { author: LAWYER });
  assert.equal(res.ok, true, `compareVersions failed: ${res.ok ? '' : res.reason}`);

  const findings = await checkPackage(res.bytes);
  assert.equal(findings.length, 0, `checkPackage findings:\n${describeFindings(findings)}`);

  // Both engines must open the resulting redline package cleanly.
  for (const engine of ENGINES) {
    const c = await openSynthetic(engine, `tc04-open-${engine}`, Buffer.from(res.bytes), LAWYER);
    t.after(c.cleanup);
    const snap = await inspect(c);
    assert.ok(snap.anchors.length >= 2, `${engine}: expected anchors from compared document`);
  }

  // Verify numbering.xml and styles.xml remain well-formed with the colliding style/num definitions present.
  const numberingXml = await readPartString(res.bytes, 'word/numbering.xml');
  const stylesXml = await readPartString(res.bytes, 'word/styles.xml');
  assert.ok(numberingXml && numberingXml.includes('w:numId'), 'numbering.xml must remain intact');
  assert.ok(stylesXml && stylesXml.includes('Klauzula'), 'styles.xml must preserve Klauzula style');

  // Verify media parts are valid PNGs and version B image bytes are preserved intact.
  const zip = await JSZip.loadAsync(res.bytes);
  const mediaNames = Object.keys(zip.files).filter((name) => name.startsWith('word/media/') && !zip.files[name]!.dir);
  assert.ok(mediaNames.length >= 1, 'at least one media image must remain in output package');
  const mediaBuffers = await Promise.all(mediaNames.map((name) => zip.file(name)!.async('nodebuffer')));
  for (const buf of mediaBuffers) {
    assert.equal(buf.subarray(0, 8).toString('hex'), '89504e470d0a1a0a', 'media file must keep valid PNG magic bytes');
  }
  const hasPngB = mediaBuffers.some((buf) => buf.equals(pngB));
  const hasPngA = mediaBuffers.some((buf) => buf.equals(pngA));
  assert.ok(hasPngB, 'output package must preserve version B image bytes (not silently overwrite with version A)');
  assert.ok(hasPngA || mediaBuffers.length === 1, 'media bytes must be intact');
});

// ============================================================================
// TC-05: Single cell + added row diff readability in 5x3 table (#5921)
// ============================================================================
test('TC-05: compareVersions produces targeted cell/row diff in 5x3 table with exact Accept/Reject reversibility', async (t) => {
  const { a, b } = await buildTc05Fixtures();
  const res = await compareVersions(a, b, { author: LAWYER });
  assert.equal(res.ok, true, `compareVersions failed: ${res.ok ? '' : res.reason}`);

  const findings = await checkPackage(res.bytes);
  assert.equal(findings.length, 0, `checkPackage findings:\n${describeFindings(findings)}`);

  const outDocXml = await readPartString(res.bytes, 'word/document.xml');
  assert.ok(outDocXml, 'document.xml missing');
  const tblCount = (outDocXml.match(/<w:tbl\b/g) ?? []).length;
  assert.equal(tblCount, 1, `expected a single diffed table (not delete-old-table + insert-new-table), got ${tblCount}`);

  const segs = documentSegments(outDocXml);
  const acceptedText = viewA(segs);
  const rejectedText = viewR(segs);
  assert.ok(acceptedText.includes('12 500 PLN'), 'Accept must have updated amount 12 500 PLN');
  assert.ok(!acceptedText.includes('10 000 PLN'), 'Accept must not retain old amount 10 000 PLN');
  assert.ok(acceptedText.includes('Rata 5'), 'Accept must include added row Rata 5');
  assert.ok(rejectedText.includes('10 000 PLN'), 'Reject must restore old amount 10 000 PLN');
  assert.ok(!rejectedText.includes('12 500 PLN'), 'Reject must not include new amount 12 500 PLN');
  assert.ok(!rejectedText.includes('Rata 5'), 'Reject must not include added row Rata 5');

  for (const engine of ENGINES) {
    const c = await openSynthetic(engine, `tc05-open-${engine}`, Buffer.from(res.bytes), LAWYER);
    t.after(c.cleanup);
    const snap = await inspect(c);
    assert.ok(snap.trackedChanges.length >= 1, `${engine}: redline must expose tracked changes`);
  }
});

// ============================================================================
// TC-06: Comment reply anchors in word/document.xml (Word/LO compatibility, #3952)
// ============================================================================
async function runTc06ReplyAnchors(engine: EngineKind, t: { after(fn: () => void): void }) {
  const bytes = await buildTc06Fixture();
  const c = await openSynthetic(engine, 'tc06-replies', bytes, LAWYER);
  t.after(c.cleanup);

  const snap0 = await inspect(c);
  const targetAnchor = snap0.anchors.find((item) => item.visibleText.includes('poufności'));
  assert.ok(targetAnchor, 'target anchor missing');

  // 1. Assistant creates a thread (body intentionally avoids the word "Asystent" so include-mode leak scan verifies metadata scrub)
  const c1 = await call(c, 'propose_comment', {
    anchorId: targetAnchor.anchorId,
    quote: 'poufności',
    body: 'Uwaga dotycząca okresu poufności.',
    expectedDocRevision: snap0.docRevision,
  });
  assert.equal(c1.status, 'applied', `propose_comment failed: ${c1.reason}`);
  assert.ok(c1.commentId, 'commentId missing');

  // 2. Assistant replies in thread
  const c2 = await call(c, 'propose_comment', {
    anchorId: targetAnchor.anchorId,
    quote: 'poufności',
    body: 'Uzupełnienie w tym samym wątku.',
    replyToCommentId: c1.commentId,
    expectedDocRevision: c1.docRevision,
  });
  assert.equal(c2.status, 'applied', `assistant reply failed: ${c2.reason}`);

  // 3. Lawyer replies in thread
  const c3 = await c.hub.applyLawyerProposal('propose_comment', {
    docId: c.docId,
    anchorId: targetAnchor.anchorId,
    quote: 'poufności',
    body: 'Odpowiedź Prawnika w wątku.',
    replyToCommentId: c1.commentId,
  }) as { status: string; reason?: string };
  assert.equal(c3.status, 'applied', `lawyer reply failed: ${c3.reason}`);

  // Verify working copy XML & checkPackage
  const workingBytes = fs.readFileSync(c.workingPath);
  const workingFindings = await checkPackage(workingBytes);
  assert.equal(workingFindings.length, 0, `working copy findings:\n${describeFindings(workingFindings)}`);

  const assertEveryCommentAnchored = async (pkgBytes: Uint8Array, label: string, expectedMinCount: number) => {
    const commentsXml = await readPartString(pkgBytes, 'word/comments.xml');
    const docXml = await readPartString(pkgBytes, 'word/document.xml');
    assert.ok(commentsXml && docXml, `${label}: missing comments.xml or document.xml`);
    const commentIds = [...commentsXml.matchAll(/<w:comment\b[^>]*\bw:id="(\d+)"/g)].map((m) => m[1]!);
    assert.ok(commentIds.length >= expectedMinCount, `${label}: expected >= ${expectedMinCount} comments, got ${commentIds.length}`);
    const refIds = new Set([...docXml.matchAll(/<w:commentReference\b[^>]*\bw:id="(\d+)"/g)].map((m) => m[1]!));
    for (const id of commentIds) {
      assert.ok(refIds.has(id), `${label}: comment w:id="${id}" has no <w:commentReference> in word/document.xml`);
    }
    const starts = new Set([...docXml.matchAll(/<w:commentRangeStart\b[^>]*\bw:id="(\d+)"/g)].map((m) => m[1]!));
    const ends = new Set([...docXml.matchAll(/<w:commentRangeEnd\b[^>]*\bw:id="(\d+)"/g)].map((m) => m[1]!));
    for (const id of starts) assert.ok(ends.has(id), `${label}: commentRangeStart ${id} missing commentRangeEnd`);
    for (const id of ends) assert.ok(starts.has(id), `${label}: commentRangeEnd ${id} missing commentRangeStart`);
  };

  await assertEveryCommentAnchored(workingBytes, 'working copy', 3);

  // Export .klient.docx including assistant comments (remapped to LAWYER) so all 3 comments stay in output
  const exported = await c.hub.exportForClient(c.docId, 'redline', LAWYER, { assistantComments: 'include' });
  const clientBytes = fs.readFileSync(exported.outputPath);
  const clientFindings = await checkPackage(clientBytes);
  assert.equal(clientFindings.length, 0, `client export findings:\n${describeFindings(clientFindings)}`);
  assert.deepEqual(await assistantTraces(clientBytes), [], 'client export must contain 0 assistant traces');
  await assertEveryCommentAnchored(clientBytes, 'client export', 3);
}

for (const engine of ENGINES) {
  test(
    `[${engine}] TC-06: every comment and reply has w:commentReference in word/document.xml (working copy & .klient.docx)`,
    async (t) => runTc06ReplyAnchors(engine, t),
  );
}

// ============================================================================
// TC-07: Nested revision w:ins + w:del UI classification & resolve consistency (#10076)
// ============================================================================
for (const engine of ENGINES) {
  test(`[${engine}] TC-07: nested w:ins + w:del displays consistent kind/oldText/newText and resolves consistently`, async (t) => {
    const { twoAuthors, sameAuthorAssistant, pureInsWrappingDel } = await buildTc07Fixtures();

    for (const [label, fixture, deletedPhrase, outerNewPart] of [
      ['two-authors', twoAuthors, 'karę umowną', 'dodatkową'],
      ['same-author-assistant', sameAuthorAssistant, 'dodatkowy termin', 'rozszerzony'],
      ['pure-ins-del', pureInsWrappingDel, 'karę umowną', ''],
    ] as const) {
      const c = await openSynthetic(engine, `tc07-${label}`, fixture, LAWYER);
      t.after(c.cleanup);

      const snap = await inspect(c);
      const delChange = snap.trackedChanges.find((ch) => ch.oldText.includes(deletedPhrase));
      const insChange = snap.trackedChanges.find((ch) => ch.changeId.startsWith('chg_'));
      assert.ok(delChange, `${label}: expected nested deletion "${deletedPhrase}" to be listed in trackedChanges`);
      assert.equal(delChange.kind, 'delete', `${label}: nested deletion must be classified as kind="delete" (never mislabeled as insertion)`);
      assert.equal(delChange.newText, '', `${label}: deletion card must not display newText`);
      assert.ok(insChange, `${label}: expected outer insertion change to be listed`);
      assert.equal(insChange.oldText, '', `${label}: outer insertion must not list deleted phrase in oldText`);
      if (outerNewPart) {
        assert.ok(insChange.newText.includes(outerNewPart), `${label}: outer insertion must show inserted text`);
      }

      if (engine === 'folio') {
        // folio supports direct resolution of the nested deletion: accept removes deletedPhrase, reject keeps it
        const acceptRes = await c.hub.resolveChange(c.docId, delChange.changeId, 'accept');
        assert.equal(acceptRes.result.status, 'applied', `${label}: accept nested deletion failed: ${acceptRes.result.reason}`);
        const afterAcceptXml = await readPartString(fs.readFileSync(c.workingPath), 'word/document.xml');
        assert.ok(afterAcceptXml && !afterAcceptXml.includes(deletedPhrase), `${label}: accepting deletion must remove "${deletedPhrase}"`);
        const acceptFindings = await checkPackage(fs.readFileSync(c.workingPath));
        assert.equal(acceptFindings.length, 0, `${label}: checkPackage after accept:\n${describeFindings(acceptFindings)}`);

        const cRej = await openSynthetic(engine, `tc07-rej-${label}`, fixture, LAWYER);
        t.after(cRej.cleanup);
        const snapRej = await inspect(cRej);
        const delChangeRej = snapRej.trackedChanges.find((ch) => ch.oldText.includes(deletedPhrase))!;
        const rejectRes = await cRej.hub.resolveChange(cRej.docId, delChangeRej.changeId, 'reject');
        assert.equal(rejectRes.result.status, 'applied', `${label}: reject nested deletion failed: ${rejectRes.result.reason}`);
        const afterRejectXml = await readPartString(fs.readFileSync(cRej.workingPath), 'word/document.xml');
        assert.ok(afterRejectXml && afterRejectXml.includes(deletedPhrase), `${label}: rejecting deletion must keep "${deletedPhrase}"`);
      } else {
        // ooxml safely refuses direct nested resolution with a clear explanation (no silent corruption)
        const directRes = await c.hub.resolveChange(c.docId, delChange.changeId, 'accept');
        assert.equal(directRes.result.status, 'rejected', `${label}: ooxml must refuse direct nested resolution`);
        assert.match(directRes.result.reason ?? '', /zagnieżdżona/i);
      }

      // On BOTH engines: accepting outer w:ins first unwraps it without deleting the inner w:del,
      // and the now-top-level deletion can then be accepted consistently.
      const cOuter = await openSynthetic(engine, `tc07-outer-${label}`, fixture, LAWYER);
      t.after(cOuter.cleanup);
      const snapOuter = await inspect(cOuter);
      const outerIns = snapOuter.trackedChanges.find((ch) => ch.changeId.startsWith('chg_'))!;
      const accOuter = await cOuter.hub.resolveChange(cOuter.docId, outerIns.changeId, 'accept');
      assert.equal(accOuter.result.status, 'applied', `${label}: accepting outer insertion failed: ${accOuter.result.reason}`);
      const afterOuterXml = await readPartString(fs.readFileSync(cOuter.workingPath), 'word/document.xml');
      assert.ok(afterOuterXml && afterOuterXml.includes(deletedPhrase), `${label}: accepting outer w:ins must preserve nested w:del "${deletedPhrase}"`);
      if (outerNewPart) {
        assert.ok(afterOuterXml.includes(outerNewPart), `${label}: accepting outer w:ins must keep "${outerNewPart}"`);
      }
      const snapAfterOuter = await inspect(cOuter);
      const remainingDel = snapAfterOuter.trackedChanges.find((ch) => ch.oldText.includes(deletedPhrase));
      assert.ok(remainingDel, `${label}: inner deletion must remain listed after accepting outer insertion`);
      const accDel = await cOuter.hub.resolveChange(cOuter.docId, remainingDel.changeId, 'accept');
      assert.equal(accDel.result.status, 'applied', `${label}: accepting now-top-level deletion failed: ${accDel.result.reason}`);
      const finalXml = await readPartString(fs.readFileSync(cOuter.workingPath), 'word/document.xml');
      assert.ok(finalXml && !finalXml.includes(deletedPhrase), `${label}: accepting deletion must remove "${deletedPhrase}"`);
      assert.equal((await checkPackage(fs.readFileSync(cOuter.workingPath))).length, 0);
    }
  });
}

// ============================================================================
// TC-08: Paragraph numbering inherited via styles.xml -> basedOn -> w:numPr (#3459, #6017)
// ============================================================================
for (const engine of ENGINES) {
  test(
    `[${engine}] TC-08: run_legal_audit (cross_refs) detects § numbering inherited from styles.xml via basedOn`,
    async (t) => {
      const bytes = await buildTc08Fixture();
      const c = await openSynthetic(engine, 'tc08-style-num', bytes, LAWYER);
      t.after(c.cleanup);

      const snap = await inspect(c);
      assert.equal(snap.anchors.length, 3);
      assert.ok(
        snap.anchors.every((anchor) => anchor.hasAutoNumbering === true),
        `${engine}: all 3 ParagrafUmowy paragraphs inherit w:numPr via basedOn and should report hasAutoNumbering=true`,
      );

      const audit = await c.hub.executeMcpTool('run_legal_audit', {
        docId: c.docId,
        checks: ['cross_refs'],
      }) as {
        findings: Array<{ severity: string; title: string; description: string; isAutoNumberedUnchecked?: boolean }>;
        crossRefSummary?: { brokenReferences: number; uncheckedAutoNumberedCount: number };
      };

      const ref2 = audit.findings.find((f) => f.title.includes('§ 2'));
      const ref9 = audit.findings.find((f) => f.title.includes('§ 9'));
      assert.ok(ref2, 'expected audit finding for auto-numbered reference § 2');
      assert.equal(ref2.isAutoNumberedUnchecked, true, '§ 2 must be classified as covered by automatic § numbering');
      assert.equal(ref2.severity, 'info', '§ 2 must not be flagged as error');
      assert.ok(ref9, 'expected audit finding for out-of-range reference § 9');
      assert.equal(ref9.severity, 'error', '§ 9 (outside 1..3) must be flagged as broken cross-reference error');
      assert.equal(audit.crossRefSummary?.brokenReferences, 1);
    },
  );
}

// ============================================================================
// TC-09: Table with w:gridBefore, w:vMerge and nested 2x2 table (#1174, #10118)
// ============================================================================
for (const engine of ENGINES) {
  test(`[${engine}] TC-09a: table with w:gridBefore, w:vMerge and nested 2x2 table has deterministic anchors`, async (t) => {
    const bytes = await buildTc09Fixture();
    const c1 = await openSynthetic(engine, 'tc09-det-a', bytes, LAWYER);
    const c2 = await openSynthetic(engine, 'tc09-det-b', bytes, LAWYER);
    t.after(c1.cleanup);
    t.after(c2.cleanup);

    const snap1 = await inspect(c1);
    const snap2 = await inspect(c2);
    assert.deepEqual(
      snap1.anchors.map((a) => [a.anchorId, a.visibleText]),
      snap2.anchors.map((a) => [a.anchorId, a.visibleText]),
      'anchors must be deterministic across opens',
    );
    const gridBeforeCell = snap1.anchors.find((a) => a.visibleText.includes('Termin zapłaty wynosi 14 dni.'));
    assert.ok(gridBeforeCell, 'cell after w:gridBefore must have an anchor');
    assert.match(gridBeforeCell.anchorId, /^tbl_0\.r_1\.c_\d+\.p_0$/);
  });

  const runTc09EditAndPdf = async (t: { after(fn: () => void): void }) => {
    const bytes = await buildTc09Fixture();
    const c = await openSynthetic(engine, 'tc09-edit', bytes, LAWYER);
    t.after(c.cleanup);

    const snap = await inspect(c);
    const gridBeforeCell = snap.anchors.find((a) => a.visibleText.includes('Termin zapłaty wynosi 14 dni.'))!;
    const editRes = await call(c, 'propose_edit', {
      anchorId: gridBeforeCell.anchorId,
      oldText: '14 dni',
      newText: '30 dni',
      reason: 'Zmiana terminu w komórce po gridBefore.',
      expectedDocRevision: snap.docRevision,
    });
    assert.equal(editRes.status, 'applied', `propose_edit after gridBefore failed: ${editRes.reason}`);
    assert.ok(editRes.changeId, 'changeId missing');

    const workingBytes = fs.readFileSync(c.workingPath);
    const workingDoc = await readPartString(workingBytes, 'word/document.xml');
    assert.ok(workingDoc?.includes('w:gridBefore'), 'w:gridBefore must be preserved');
    assert.ok(workingDoc?.includes('w:vMerge'), 'w:vMerge must be preserved');
    assert.ok(workingDoc?.includes('Podpozycja A'), 'nested table content must be preserved');
    const workingFindings = await checkPackage(workingBytes);
    assert.equal(workingFindings.length, 0, `working copy findings:\n${describeFindings(workingFindings)}`);

    const acc = await c.hub.resolveChange(c.docId, editRes.changeId, 'accept');
    assert.equal(acc.result.status, 'applied', `accept failed: ${acc.result.reason}`);
    const cleanExp = await c.hub.exportForClient(c.docId, 'clean', LAWYER);
    const cleanBytes = fs.readFileSync(cleanExp.outputPath);
    const cleanFindings = await checkPackage(cleanBytes);
    assert.equal(cleanFindings.length, 0, `clean export findings:\n${describeFindings(cleanFindings)}`);

    const pdfRes = await exportCleanDocxToPdf(new Uint8Array(cleanBytes), { timestamp: FIXED_PDF_TS });
    assert.equal(pdfRes.ok, true, `PDF export failed: ${pdfRes.ok ? '' : `${pdfRes.code}: ${pdfRes.reason}`}`);
    assert.ok(pdfRes.pageCount >= 1);
  };

  test(
    `[${engine}] TC-09b: propose_edit after w:gridBefore preserves gridBefore/vMerge/nested table and exports PDF`,
    runTc09EditAndPdf,
  );
}

// ============================================================================
// TC-10: Assistant / internal comment anchored in header1.xml or footnotes.xml (#2289)
// ============================================================================
for (const engine of ENGINES) {
  test(`[${engine}] TC-10a: Assistant comments in header1.xml and footnotes.xml are detected and scrubbed on client export`, async (t) => {
    const { assistantInHeaderAndFootnote } = await buildTc10Fixtures();
    const c = await openSynthetic(engine, 'tc10-asst', assistantInHeaderAndFootnote, LAWYER);
    t.after(c.cleanup);

    const snap = await inspect(c);
    assert.equal(snap.comments.length, 2, `${engine}: inspect_document must see both Assistant comments (header1 + footnotes)`);

    const info = await c.hub.getExportInfo(c.docId);
    assert.equal(info.assistantComments, 2, `${engine}: getExportInfo must count both Assistant comments in header/footnote`);

    const exported = await c.hub.exportForClient(c.docId, 'redline', LAWYER);
    const clientBytes = fs.readFileSync(exported.outputPath);
    assert.deepEqual(await assistantTraces(clientBytes), [], '0 assistant traces allowed in .klient.docx');
    const clientFindings = await checkPackage(clientBytes);
    assert.equal(clientFindings.length, 0, `client export findings:\n${describeFindings(clientFindings)}`);
    assert.equal(await readPartString(clientBytes, 'word/comments.xml'), null, 'all Assistant comments must be removed from .klient.docx');
  });

  test(`[${engine}] TC-10b: lawyer internal comment in header1.xml and footnotes.xml is excluded from .klient.docx`, async (t) => {
    const { lawyerInHeaderAndFootnote } = await buildTc10Fixtures();
    const c = await openSynthetic(engine, 'tc10-internal', lawyerInHeaderAndFootnote, LAWYER);
    t.after(c.cleanup);

    const snap = await inspect(c);
    assert.equal(snap.comments.length, 2, `${engine}: inspect_document must list both lawyer comments in header/footnote`);

    for (const comment of snap.comments) {
      await c.hub.setCommentInternal(c.docId, comment.id, true);
    }

    const exported = await c.hub.exportForClient(c.docId, 'redline', LAWYER);
    const clientBytes = fs.readFileSync(exported.outputPath);
    const clientFindings = await checkPackage(clientBytes);
    assert.equal(clientFindings.length, 0, `client export findings:\n${describeFindings(clientFindings)}`);
    assert.equal(await readPartString(clientBytes, 'word/comments.xml'), null, 'internal comments in header/footnote must be removed from .klient.docx');
    const hdr = await readPartString(clientBytes, 'word/header1.xml');
    const fn = await readPartString(clientBytes, 'word/footnotes.xml');
    assert.ok(hdr && !hdr.includes('commentReference'), 'header1.xml must not retain stripped comment markers');
    assert.ok(fn && !fn.includes('commentReference'), 'footnotes.xml must not retain stripped comment markers');
  });
}

// ============================================================================
// TC-11: Missing font with w:altName, Polish diacritics, §, nested IF/PAGE field in PDF (#2702, #2029)
// ============================================================================
test('TC-11a: exportCleanDocxToPdf passes Guard 1 & Guard 2 with KancelariaCustomSans (w:altName="Calibri"), Polish diacritics and §', async () => {
  const { withAltNameAndDiacritics } = await buildTc11Fixtures();
  // Since R-PDF-F the substituted font is a confirmable warning (Guard 4); confirm it with the bound fingerprint.
  const first = await exportCleanDocxToPdf(new Uint8Array(withAltNameAndDiacritics), { timestamp: FIXED_PDF_TS });
  assert.equal(first.ok, false);
  assert.equal(first.ok ? '' : first.code, 'font_warnings');
  const fingerprint = first.ok ? undefined : first.warningFingerprint;
  assert.ok(fingerprint, 'font warning must carry a warningFingerprint');
  const res = await exportCleanDocxToPdf(new Uint8Array(withAltNameAndDiacritics), { timestamp: FIXED_PDF_TS, confirmWarningsFingerprint: fingerprint });
  assert.equal(res.ok, true, `exportCleanDocxToPdf failed: ${res.ok ? '' : `${res.code}: ${res.reason}`}`);
  assert.equal(res.pageCount, 1);

  const extracted = extractPdfPages(res.bytes);
  assert.equal(extracted.pages.length, 1);
  const text = extracted.pages[0]!.text;
  for (const expected of ['§ 1.', 'Jan Kowalski', 'Anna Nowak', 'Prawnik', 'Zażółć gęślą jaźń', 'ZAŻÓŁĆ GĘŚLĄ JAŹŃ', 'ąćęłńóśźż', 'ĄĆĘŁŃÓŚŹŻ', 'Numer strony:']) {
    assert.ok(text.includes(expected), `PDF text must contain "${expected}"; got: ${text}`);
  }
});

// BUG (TC-11b): src/core/export-pdf.ts:859-874 pushes a rendered `dynamic` marker on `<w:fldChar w:fldCharType="separate"/>`
// for an inner PAGE field even while an enclosing IF field on `fieldStack` is still in `phase === 'instr'`.
// The PDF itself renders "Oznaczenie strony: Strona pierwsza" accurately, but Guard 1 falsely refuses with `incomplete_text`.
test(
  'TC-11b: exportCleanDocxToPdf Guard 1 accepts valid PDF rendered from nested IF/PAGE field',
  // Fixed in R-PDF-F (nested IF/PAGE no longer emits a dynamic atom); was todo in R-TC.
  async () => {
    const { withNestedIfPageField } = await buildTc11Fixtures();
    const first = await exportCleanDocxToPdf(new Uint8Array(withNestedIfPageField), { timestamp: FIXED_PDF_TS });
    // Guard 1 must not refuse; only the confirmable R-PDF-F font warning may stand in the way.
    assert.notEqual(first.ok ? '' : first.code, 'incomplete_text');
    const res = first.ok
      ? first
      : await exportCleanDocxToPdf(new Uint8Array(withNestedIfPageField), { timestamp: FIXED_PDF_TS, confirmWarningsFingerprint: first.warningFingerprint });
    assert.equal(res.ok, true, `exportCleanDocxToPdf failed: ${res.ok ? '' : `${res.code}: ${res.reason}`}`);
    assert.equal(res.pageCount, 1);
    const extracted = extractPdfPages(res.bytes);
    assert.ok(extracted.pages[0]!.text.includes('Strona pierwsza'));
  },
);

// R-PDF-F: font fallback / w:altName warning is implemented in a separate branch (round R-PDF-F).
test.todo('TC-11c (R-PDF-F): exportCleanDocxToPdf warns when KancelariaCustomSans (w:altName="Calibri") falls back to a bundled font');

// ============================================================================
// TC-12: Performance on 2000 styles (depth 16), 1000 numbering defs, 200 paras, 500 revisions (#3614, #3615)
// ============================================================================
for (const engine of ENGINES) {
  test(`[${engine}] TC-12a: stress doc (2000 styles depth-16, 1000 lists, 200 paras, 500 revisions) opens, inspects, audits and exports cleanly`, async (t) => {
    const bytes = await buildTc12Fixture();
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), `lex-r-tc12-${engine}-`));
    t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
    fs.writeFileSync(path.join(dir, 'tc12-stress.docx'), bytes);

    const hub = new LexDocxHubService(dir, LAWYER);
    const opened = await hub.openDocument('tc12-stress.docx', 'review');

    const snap = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
      anchors: unknown[];
      trackedChanges: unknown[];
    };
    const audit = await hub.executeMcpTool('run_legal_audit', { docId: opened.docId }) as { findings: unknown[] };
    const exported = await hub.exportForClient(opened.docId, 'redline', LAWYER);

    assert.equal(snap.anchors.length, 200, 'expected 200 anchors');
    assert.equal(snap.trackedChanges.length, 500, 'expected 500 tracked changes');
    assert.ok(Array.isArray(audit.findings));

    const clientBytes = fs.readFileSync(exported.outputPath);
    assert.deepEqual(await assistantTraces(clientBytes), [], 'client export must contain 0 assistant traces');
    const origFindings = await checkPackage(bytes);
    const outFindings = await checkPackage(clientBytes);
    assert.deepEqual(newFindings(origFindings, outFindings), [], 'client export must introduce 0 integrity findings');
  });
}

for (const engine of ENGINES) {
  test(`[${engine}] TC-12b: openDocument + inspect_document + run_legal_audit + exportForClient stays within performance budget and caches trial export`, async (t) => {
    const bytes = await buildTc12Fixture();
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), `lex-r-tc12b-${engine}-`));
    t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
    fs.writeFileSync(path.join(dir, 'tc12-perf.docx'), bytes);

    const hub = new LexDocxHubService(dir, LAWYER);
    const t0 = performance.now();
    const opened = await hub.openDocument('tc12-perf.docx', 'review');
    const tOpen = performance.now();
    const snap = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
      anchors: unknown[];
      trackedChanges: unknown[];
    };
    const tInspect = performance.now();
    const audit = await hub.executeMcpTool('run_legal_audit', { docId: opened.docId }) as { findings: unknown[] };
    const tAudit = performance.now();
    const exported = await hub.exportForClient(opened.docId, 'redline', LAWYER);
    const tExport = performance.now();

    assert.equal(snap.anchors.length, 200);
    assert.equal(snap.trackedChanges.length, 500);
    assert.ok(Array.isArray(audit.findings));
    const clientBytes = fs.readFileSync(exported.outputPath);
    assert.deepEqual(await assistantTraces(clientBytes), []);

    // Strict < 2000ms budget in isolation (opt-in via LEX_STRICT_PERF=1); generous ceiling under parallel npm test.
    const totalMs = tExport - t0;
    const budgetMs = process.env.LEX_STRICT_PERF ? 2000 : 10000;
    assert.ok(
      totalMs < budgetMs,
      `[${engine}] TC-12b exceeded ${budgetMs}ms budget: total=${Math.round(totalMs)}ms (open=${Math.round(tOpen - t0)}ms, inspect=${Math.round(tInspect - tOpen)}ms, audit=${Math.round(tAudit - tInspect)}ms, export=${Math.round(tExport - tAudit)}ms)`,
    );
  });
}

// ============================================================================
// TC-13: Unbalanced w:fldChar (begin without end) & duplicate w:comment w:id (EVIDENCE.md)
// ============================================================================
test('TC-13a: checkPackage catches duplicate w:comment w:id (14-comment-dup)', async () => {
  const { commentDup } = await buildTc13Fixtures();
  const dupFindings = await checkPackage(commentDup);
  assert.ok(
    dupFindings.some((f) => f.code === 'comment-id-duplicate'),
    `expected comment-id-duplicate finding, got:\n${describeFindings(dupFindings)}`,
  );
});

test(
  'TC-13b: checkPackage catches unbalanced w:fldChar (22-fld-unbalanced: begin without end)',
  async () => {
    const { fldUnbalanced } = await buildTc13Fixtures();
    const fldFindings = await checkPackage(fldUnbalanced);
    assert.ok(
      fldFindings.some((f) => /fld|field/i.test(f.code)),
      `expected unbalanced w:fldChar finding from checkPackage, got:\n${describeFindings(fldFindings)}`,
    );
  },
);

for (const engine of ENGINES) {
  test(`[${engine}] TC-13c: LexDocx handles duplicate comment w:id and unbalanced w:fldChar without producing worse corruption`, async (t) => {
    const { commentDup, fldUnbalanced } = await buildTc13Fixtures();

    // Duplicate comment w:id: either refuses cleanly with a Polish sentence, or does not crash and does not create new comment duplicates on propose_comment.
    {
      const dir = fs.mkdtempSync(path.join(os.tmpdir(), `lex-r-tc13-dup-${engine}-`));
      t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
      fs.writeFileSync(path.join(dir, 'tc13-dup.docx'), commentDup);
      const hub = new LexDocxHubService(dir, LAWYER);
      let opened: Awaited<ReturnType<typeof hub.openDocument>> | null = null;
      try {
        opened = await hub.openDocument('tc13-dup.docx', 'review');
      } catch (error) {
        const msg = error instanceof Error ? error.message : String(error);
        assert.ok(msg.length > 10, `${engine}: refusal must explain why`);
      }
      if (opened) {
        const snap = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
          docRevision: number;
          anchors: Array<{ anchorId: string; visibleText: string }>;
        };
        const anchor = snap.anchors[0]!;
        const ans = await hub.executeMcpTool('propose_comment', {
          docId: opened.docId,
          anchorId: anchor.anchorId,
          quote: 'Klauzula',
          body: 'Dodatkowa uwaga.',
          expectedDocRevision: snap.docRevision,
        }) as { status: string };
        if (ans.status === 'applied') {
          const outBytes = fs.readFileSync(opened.model.workingPath);
          const before = await checkPackage(commentDup);
          const after = await checkPackage(outBytes);
          const addedDupes = newFindings(before, after).filter((f) => f.code === 'comment-id-duplicate');
          assert.equal(addedDupes.length, 0, 'propose_comment must not introduce additional duplicate comment IDs');
        }
      }
    }

    // Unbalanced w:fldChar: editing plain paragraph after the unbalanced field must not corrupt or silently lose text.
    {
      const c = await openSynthetic(engine, 'tc13-fld', fldUnbalanced, LAWYER);
      t.after(c.cleanup);
      const snap = await inspect(c);
      const plainAnchor = snap.anchors.find((a) => a.visibleText.includes('14 dni'));
      assert.ok(plainAnchor, `${engine}: plain paragraph after unbalanced field should still be discoverable`);
      const editRes = await call(c, 'propose_edit', {
        anchorId: plainAnchor.anchorId,
        oldText: '14 dni',
        newText: '30 dni',
        reason: 'Zmiana terminu poza uszkodzonym polem.',
        expectedDocRevision: snap.docRevision,
      });
      if (editRes.status === 'applied') {
        const before = await checkPackage(fldUnbalanced);
        const after = await checkPackage(fs.readFileSync(c.workingPath));
        assert.deepEqual(newFindings(before, after), [], 'edit must not add new package integrity findings');
      } else {
        assert.ok(editRes.reason && editRes.reason.length > 10, 'refusal must give a clear reason');
      }
    }
  });
}

// ============================================================================
// TC-14: No retry of mutating MCP tools after post-send network failure (docs/mcp.md)
// ============================================================================
test('TC-14: MCP client never retries mutating tools after post-send socket drop and returns isError=true', async () => {
  const hub: HubDescriptor = {
    port: 3914,
    token: 'tok-r-tc14-synthetic',
    pid: 99999,
    startedAt: '2026-12-08T00:00:00Z',
    workspace: '/tmp/lex-r-tc14',
    author: LAWYER,
  };

  // Verify additive ToolAnnotations
  assert.equal(MCP_TOOL_ANNOTATIONS.inspect_document.readOnlyHint, true);
  assert.equal(MCP_TOOL_ANNOTATIONS.run_legal_audit.readOnlyHint, true);
  assert.equal(MCP_TOOL_ANNOTATIONS.propose_edit.readOnlyHint, false);
  assert.equal(MCP_TOOL_ANNOTATIONS.propose_insert_paragraph.readOnlyHint, false);
  assert.equal(MCP_TOOL_ANNOTATIONS.propose_comment.readOnlyHint, false);

  for (const mutatingTool of ['propose_edit', 'propose_insert_paragraph', 'propose_comment'] as const) {
    let calls = 0;
    const callHubTool = createHubToolCaller({
      resolveHub: async () => hub,
      fetchImpl: async () => {
        calls += 1;
        // Simulate hub applying the mutation, then dropping the socket before HTTP 200 arrives.
        const cause = Object.assign(new Error('socket hang up'), { code: 'ECONNRESET' });
        throw new TypeError('fetch failed', { cause });
      },
    });

    const result = await callHubTool(mutatingTool, { docId: 'doc_1', anchorId: 'p_001' }) as {
      status: string;
      reason: string;
    };
    assert.equal(calls, 1, `${mutatingTool}: must NOT be retried after ECONNRESET`);
    assert.equal(result.status, 'rejected');
    assert.match(result.reason, /inspect_document/, `${mutatingTool}: reason must instruct calling inspect_document`);
    assert.match(result.reason, /Nie ponowiono/, `${mutatingTool}: reason must state it was not retried`);

    const formatted = formatMcpToolResult(result);
    assert.equal(formatted.isError, true, `${mutatingTool}: rejected MCP result must set isError: true`);
  }

  // Also test dropped connection mid-response-body on propose_edit
  {
    let calls = 0;
    const callHubTool = createHubToolCaller({
      resolveHub: async () => hub,
      fetchImpl: async () => {
        calls += 1;
        return {
          ok: true,
          status: 200,
          json: async () => {
            throw new Error('premature close');
          },
        } as unknown as Response;
      },
    });
    const result = await callHubTool('propose_edit', { docId: 'doc_1', anchorId: 'p_001' }) as {
      status: string;
      reason: string;
    };
    assert.equal(calls, 1, 'propose_edit must NOT retry when response body read fails');
    assert.equal(result.status, 'rejected');
    assert.match(result.reason, /inspect_document/);
    assert.equal(formatMcpToolResult(result).isError, true);
  }

  // Contrast: read-only inspect_document DOES retry once on transient drop and succeeds
  {
    let calls = 0;
    const callHubTool = createHubToolCaller({
      resolveHub: async () => hub,
      fetchImpl: async () => {
        calls += 1;
        if (calls === 1) {
          const cause = Object.assign(new Error('socket hang up'), { code: 'ECONNRESET' });
          throw new TypeError('fetch failed', { cause });
        }
        return new Response(JSON.stringify({ result: { docRevision: 1, anchors: [] } }), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        });
      },
    });
    const result = await callHubTool('inspect_document', { docId: 'doc_1' }) as { docRevision: number };
    assert.equal(calls, 2, 'read-only inspect_document should retry once on transient socket drop');
    assert.equal(result.docRevision, 1);
    assert.equal(formatMcpToolResult(result).isError, undefined);
  }
});

// ============================================================================
// Optional external oracle: wordcraft-cli validate (opt-in via LEX_WORDCRAFT_CLI)
// ============================================================================
test(
  'R-TC optional oracle: wordcraft-cli validate passes on LexDocx outputs (.klient.docx, .final.docx, .redline.docx)',
  {
    skip: !process.env.LEX_WORDCRAFT_CLI
      ? 'opt-in: ustaw LEX_WORDCRAFT_CLI=<ścieżka do wordcraft-cli>, aby uruchomić zewnętrzną walidację OOXML'
      : false,
  },
  async (t) => {
    const cliPath = getWordcraftCliPath();
    assert.ok(cliPath);

    // 1. Validate a .klient.docx and .final.docx produced by folio from TC-06
    const tc06 = await buildTc06Fixture();
    const c = await openSynthetic('folio', 'tc-oracle-06', tc06, LAWYER);
    t.after(c.cleanup);
    const snap = await inspect(c);
    const target = snap.anchors.find((a) => a.visibleText.includes('24 miesięcy'))!;
    const edit = await call(c, 'propose_edit', {
      anchorId: target.anchorId,
      oldText: '24 miesięcy',
      newText: '36 miesięcy',
      reason: 'Wydłużenie okresu poufności.',
      expectedDocRevision: snap.docRevision,
    });
    assert.equal(edit.status, 'applied');

    const redlineExp = await c.hub.exportForClient(c.docId, 'redline', LAWYER);
    const redlineVal = await validateWithWordcraft(fs.readFileSync(redlineExp.outputPath), 'tc06-klient', cliPath);
    assert.equal(redlineVal.passed, true, `wordcraft-cli validate failed on .klient.docx:\n${redlineVal.stdout}\n${redlineVal.stderr}`);

    const acc = await c.hub.resolveChange(c.docId, edit.changeId!, 'accept');
    assert.equal(acc.result.status, 'applied');
    const cleanExp = await c.hub.exportForClient(c.docId, 'clean', LAWYER);
    const cleanVal = await validateWithWordcraft(fs.readFileSync(cleanExp.outputPath), 'tc06-final', cliPath);
    assert.equal(cleanVal.passed, true, `wordcraft-cli validate failed on .final.docx:\n${cleanVal.stdout}\n${cleanVal.stderr}`);

    // 2. Validate a .redline.docx produced by compareVersions from TC-05
    const { a, b } = await buildTc05Fixtures();
    const cmp = await compareVersions(a, b, { author: LAWYER });
    assert.equal(cmp.ok, true);
    const cmpVal = await validateWithWordcraft(cmp.bytes, 'tc05-redline', cliPath);
    assert.equal(cmpVal.passed, true, `wordcraft-cli validate failed on .redline.docx:\n${cmpVal.stdout}\n${cmpVal.stderr}`);
  },
);
