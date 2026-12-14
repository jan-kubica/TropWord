/**
 * R-WC6 (G6): Regression round-trip acceptance tests for genuine WordCraft-saved `.docx` fixtures
 * (`tests/fixtures/wordcraft/`):
 *   1. `umowa-wc-plain.docx` — plain document edited and saved by WordCraft 0.20.2.
 *   2. `umowa-wc-track-changes.docx` — document with WordCraft Track Changes (`w16du:dateUtc`)
 *      and a WordCraft comment by `Kontrahent Testowy`.
 *
 * Verifies the full R7a-style pipeline on both engines (`folio` and `ooxml`):
 *   open -> propose_edit (accept / reject / leave pending) -> propose_comment -> saveWorkingCopy ->
 *   reopenCase -> export X.klient.docx & X.final.docx -> checkPackage (0 new findings) +
 *   0 folio traces + 0 assistantTraces + 0 WordCraft docProps leaks + 100% foreignContent preserved
 *   + LibreOffice conversion (when installed).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, inspect, occurrenceOf, openCase, reopenCase, type Case, type InspectedAnchor } from './helpers';
import { traceCount, zipTexts } from './r4-helpers';
import { SOFFICE, convertToPdf } from './soffice';
import { checkPackage, describeFindings, newFindings, type Finding } from '../helpers/ooxml-integrity';
import { assistantTraces, foreignContent } from '../helpers/word-output-checks';

const EXPORT_AUTHOR = 'mec. Anna Nowak';
const dir = path.join(import.meta.dirname, '..', 'fixtures', 'wordcraft');
const FIXTURES = ['umowa-wc-plain', 'umowa-wc-track-changes'] as const;
const bytesOf = (fixture: string): Buffer => fs.readFileSync(path.join(dir, `${fixture}.docx`));
const sha256 = (bytes: Uint8Array): string => crypto.createHash('sha256').update(bytes).digest('hex');

const LO_AVAILABLE = spawnSync(SOFFICE, ['--version'], { timeout: 60_000 }).status === 0;

interface Snapshot {
  docRevision: number;
  anchors: InspectedAnchor[];
  trackedChanges: Array<{ changeId: string; author: string; anchorId: string; oldText: string; newText: string }>;
  comments: Array<{ id: string; author: string; body?: string }>;
  clientExportBlockers: string[];
  cleanExportBlockers: string[];
}

const snapshotOf = async (c: Case): Promise<Snapshot> => (await inspect(c)) as unknown as Snapshot;

async function assertNoNewFindings(label: string, original: Finding[], output: Uint8Array): Promise<void> {
  const found = await checkPackage(output);
  const added = newFindings(original, found);
  assert.deepEqual(
    added.map((f) => f.code),
    [],
    `${label}: structural findings the original did not have:\n${describeFindings(added)}`,
  );
}

async function assertNoWordCraftAppLeak(label: string, bytes: Uint8Array): Promise<void> {
  const zip = await JSZip.loadAsync(bytes);
  const appXml = (await zip.file('docProps/app.xml')?.async('string')) ?? '';
  assert.doesNotMatch(appXml, /WordCraft/i, `${label}: docProps/app.xml must not leak WordCraft application name`);
}

function assertLibreOfficeConverts(label: string, file: string): void {
  if (!LO_AVAILABLE) return;
  const out = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-rwc6-pdf-'));
  try {
    const converted = convertToPdf(file, out);
    assert.equal(converted.status, 0, `${label}: LibreOffice conversion failed: ${converted.stderr.slice(0, 300)}`);
    assert.ok(fs.readdirSync(out).some((name) => name.endsWith('.pdf')), `${label}: LibreOffice wrote a PDF`);
  } finally {
    fs.rmSync(out, { recursive: true, force: true });
  }
}

test('R-WC6 provenance: both frozen WordCraft fixtures match OPIS.md sha256, carry WordCraft XML traits and zero PII', async () => {
  const opis = fs.readFileSync(path.join(dir, 'OPIS.md'), 'utf8');
  for (const fixture of FIXTURES) {
    const bytes = bytesOf(fixture);
    const row = opis.split('\n').find((line) => line.startsWith(`| \`${fixture}.docx\``));
    assert.ok(row, `${fixture}.docx must have a row in OPIS.md`);
    assert.ok(row.includes(`\`${sha256(bytes)}\``), `${fixture}.docx sha256 must match OPIS.md`);

    const zip = await JSZip.loadAsync(bytes);
    const appXml = await zip.file('docProps/app.xml')!.async('string');
    const coreXml = await zip.file('docProps/core.xml')!.async('string');
    const docXml = await zip.file('word/document.xml')!.async('string');

    assert.match(appXml, /<Application>WordCraft<\/Application>/, `${fixture} must be saved by WordCraft`);
    assert.match(coreXml, /Syntetyczny Autor/, `${fixture} must be synthetic`);
    assert.doesNotMatch(docXml, /w14:paraId=/, `${fixture} represents WordCraft body without w14:paraId`);

    if (fixture === 'umowa-wc-track-changes') {
      assert.match(docXml, /<w:ins\b[^>]*w:author="Kontrahent Testowy"/);
      assert.match(docXml, /w16du:dateUtc=/);
      const commXml = await zip.file('word/comments.xml')!.async('string');
      assert.match(commXml, /w:author="Kontrahent Testowy"/);
      assert.match(commXml, /Komentarz testowy dodany w WordCraft/);
    }
  }
});

for (const engine of ENGINES) {
  for (const fixture of FIXTURES) {
    test(`[${engine}] R-WC6 ${fixture}: full round-trip (open, propose_edit, accept/reject, comment, export klient & final, integrity, no traces, foreign preserved)`, async (t) => {
      const original = bytesOf(fixture);
      const originalFindings = await checkPackage(original);
      const foreignBefore = await foreignContent(original, ['Asystent', EXPORT_AUTHOR]);
      const c = await openCase(engine, fixture, LAWYER, original);
      t.after(c.cleanup);

      const before = await snapshotOf(c);
      const usable = before.anchors.filter(
        (a) => !a.hasTrackedChanges && a.visibleText.trim().length >= 20,
      );
      assert.ok(usable.length >= 3, `${fixture}: expected at least 3 clean body anchors`);

      // 1. Propose three edits: one to accept, one to reject, one to leave pending for .klient.docx.
      const pickWord = (anchor: InspectedAnchor): { word: string; idx: number } => {
        const m = /\p{L}{5,}/u.exec(anchor.visibleText);
        assert.ok(m, `no 5-letter word in ${anchor.anchorId}: ${anchor.visibleText}`);
        return { word: m[0], idx: m.index };
      };

      const wAccept = pickWord(usable[0]);
      const editAccept = await call(c, 'propose_edit', {
        anchorId: usable[0].anchorId,
        ...occurrenceOf(usable[0].visibleText, wAccept.idx, wAccept.word.length),
        newText: `${wAccept.word} przyjęty`,
        reason: 'Poprawka testowa R-WC6 (do przyjęcia).',
      });
      assert.equal(editAccept.status, 'applied', editAccept.reason);

      const wReject = pickWord(usable[1]);
      const editReject = await call(c, 'propose_edit', {
        anchorId: usable[1].anchorId,
        ...occurrenceOf(usable[1].visibleText, wReject.idx, wReject.word.length),
        newText: `${wReject.word} odrzucony`,
        reason: 'Poprawka testowa R-WC6 (do odrzucenia).',
      });
      assert.equal(editReject.status, 'applied', editReject.reason);

      const wKeep = pickWord(usable[2]);
      const editKeep = await call(c, 'propose_edit', {
        anchorId: usable[2].anchorId,
        ...occurrenceOf(usable[2].visibleText, wKeep.idx, wKeep.word.length),
        newText: `${wKeep.word} pozostawiony`,
        reason: 'Poprawka testowa R-WC6 (pozostawiona otwarta).',
      });
      assert.equal(editKeep.status, 'applied', editKeep.reason);

      const commentTarget = usable[usable.length - 1];
      const commentWord = pickWord(commentTarget).word;
      const commentRes = await call(c, 'propose_comment', {
        anchorId: commentTarget.anchorId,
        quote: commentWord,
        body: 'Uwaga testowa do tej klauzuli w rundzie R-WC6.',
        category: 'question',
      });
      assert.equal(commentRes.status, 'applied', commentRes.reason);

      // 2. Decide accept and reject; leave editKeep pending.
      const accepted = await c.hub.resolveChange(c.docId, editAccept.changeId!, 'accept');
      assert.equal(accepted.result.status, 'applied', accepted.result.reason);
      const rejected = await c.hub.resolveChange(c.docId, editReject.changeId!, 'reject');
      assert.equal(rejected.result.status, 'applied', rejected.result.reason);

      // 3. Save working copy & verify integrity + foreign preservation.
      await c.hub.saveWorkingCopy(c.docId);
      const workingBytes = fs.readFileSync(c.workingPath);
      await assertNoNewFindings(`${fixture} working`, originalFindings, workingBytes);
      const foreignWorking = await foreignContent(workingBytes, ['Asystent', EXPORT_AUTHOR]);
      assert.deepEqual(foreignWorking.revisions, foreignBefore.revisions, 'foreign revisions preserved in working copy');
      assert.deepEqual(foreignWorking.comments, foreignBefore.comments, 'foreign comments preserved in working copy');

      // 4. Reopen working copy (hub restart simulation).
      const restarted = await reopenCase(c);
      const afterRestart = await snapshotOf(restarted);
      const pendingAssistant = afterRestart.trackedChanges.filter((ch) => ch.author === 'Asystent');
      assert.ok(
        pendingAssistant.some((ch) => ch.newText.includes('pozostawiony')),
        'pending Assistant edit survives restart',
      );
      assert.ok(
        !pendingAssistant.some((ch) => ch.newText.includes('odrzucony')),
        'rejected Assistant edit does not reappear after restart',
      );
      assert.equal(
        afterRestart.comments.filter((cm) => cm.author === 'Asystent').length,
        1,
        'Assistant comment survives restart',
      );

      // 5. Export X.klient.docx (both default without Assistant comment and with Assistant comment included).
      const redline = await c.hub.exportForClient(c.docId, 'redline', EXPORT_AUTHOR);
      const klientBytes = fs.readFileSync(redline.outputPath);
      await assertNoNewFindings(`${fixture} klient`, originalFindings, klientBytes);
      assert.equal(traceCount(await zipTexts(klientBytes)), 0, 'klient: 0 folio traces');
      assert.deepEqual(await assistantTraces(klientBytes), [], 'klient: 0 Assistant traces');
      await assertNoWordCraftAppLeak(`${fixture} klient`, klientBytes);
      const foreignKlient = await foreignContent(klientBytes, ['Asystent', EXPORT_AUTHOR]);
      assert.deepEqual(foreignKlient.revisions, foreignBefore.revisions, 'klient: foreign revisions preserved 100%');
      assert.deepEqual(foreignKlient.comments, foreignBefore.comments, 'klient: foreign comments preserved 100%');
      assertLibreOfficeConverts(`${fixture} klient`, redline.outputPath);

      const redlineWithComment = await c.hub.exportForClient(c.docId, 'redline', EXPORT_AUTHOR, {
        assistantComments: 'include',
        overwrite: true,
      });
      const klientCommBytes = fs.readFileSync(redlineWithComment.outputPath);
      await assertNoNewFindings(`${fixture} klient+comment`, originalFindings, klientCommBytes);
      assert.equal(traceCount(await zipTexts(klientCommBytes)), 0, 'klient+comment: 0 folio traces');
      assert.deepEqual(await assistantTraces(klientCommBytes), [], 'klient+comment: 0 Assistant traces');
      await assertNoWordCraftAppLeak(`${fixture} klient+comment`, klientCommBytes);

      // 6. Export X.final.docx:
      //    - On umowa-wc-track-changes, clean export MUST refuse while Kontrahent Testowy's change is open;
      //      after resolving foreign changes, clean export succeeds.
      if (fixture === 'umowa-wc-track-changes') {
        await assert.rejects(
          () => c.hub.exportForClient(c.docId, 'clean', EXPORT_AUTHOR),
          /Eksport czysty .* zablokowany|innych autorów/i,
          'clean export must refuse while foreign WordCraft tracked change is unresolved',
        );
        const acceptForeign = await c.hub.acceptAllChanges(c.docId, 'Kontrahent Testowy');
        assert.equal(acceptForeign.acceptedCount, 2, 'both coalesced WordCraft insertions count as accepted');
        assert.equal(acceptForeign.unresolved.length, 0, 'Kontrahent Testowy tracked change resolves cleanly');
      }

      const clean = await c.hub.exportForClient(c.docId, 'clean', EXPORT_AUTHOR);
      const finalBytes = fs.readFileSync(clean.outputPath);
      await assertNoNewFindings(`${fixture} final`, originalFindings, finalBytes);
      assert.equal(traceCount(await zipTexts(finalBytes)), 0, 'final: 0 folio traces');
      assert.deepEqual(await assistantTraces(finalBytes), [], 'final: 0 Assistant traces');
      await assertNoWordCraftAppLeak(`${fixture} final`, finalBytes);
      assertLibreOfficeConverts(`${fixture} final`, clean.outputPath);

      // Reopen final.docx as a clean document: 0 pending tracked changes, 0 comments, accepted text present.
      const finalCopyName = `${fixture}-final-reopen.docx`;
      fs.copyFileSync(clean.outputPath, path.join(c.dir, finalCopyName));
      const reopenedFinal = await c.hub.openDocument(finalCopyName, 'review');
      assert.equal(reopenedFinal.snapshot.trackedChanges.length, 0, 'final.docx has 0 tracked changes');
      assert.equal(reopenedFinal.snapshot.comments.length, 0, 'final.docx has 0 comments');
      assert.ok(
        reopenedFinal.snapshot.anchors.some((a) => a.visibleText.includes(`${wAccept.word} przyjęty`)),
        'final.docx retains accepted edit',
      );
      assert.ok(
        reopenedFinal.snapshot.anchors.some((a) => a.visibleText.includes(`${wKeep.word} pozostawiony`)),
        'final.docx accepts remaining own edit cleanly',
      );
      assert.ok(
        !reopenedFinal.snapshot.anchors.some((a) => a.visibleText.includes(`${wReject.word} odrzucony`)),
        'final.docx omits rejected edit',
      );
    });
  }
}

test('[folio] R-WC6 coalesced WordCraft insertion split by comment: single decision stays strict (R2d), bulk accept/reject resolves both cleanly', async (t) => {
  const original = bytesOf('umowa-wc-track-changes');

  // 1. Single-change decision on chg_1 or chg_2 must still refuse (R2d: never silently resolve another w:id),
  //    leaving both open in the document.
  const c1 = await openCase('folio', 'umowa-wc-track-changes', LAWYER, original);
  t.after(c1.cleanup);
  const single1 = await c1.hub.resolveChange(c1.docId, 'chg_1', 'accept');
  assert.equal(single1.result.status, 'rejected', 'single accept on coalesced chg_1 must stay refused (R2d)');
  const single2 = await c1.hub.resolveChange(c1.docId, 'chg_2', 'accept');
  assert.equal(single2.result.status, 'rejected', 'single accept on coalesced chg_2 must stay refused (R2d)');
  const stillOpen = await snapshotOf(c1);
  assert.equal(
    stillOpen.trackedChanges.filter((ch) => ch.author === 'Kontrahent Testowy').length,
    2,
    'both chg_1 and chg_2 remain open after refused single decisions',
  );

  // 2. Bulk acceptAllChanges for Kontrahent Testowy resolves both chg_1 and chg_2 and preserves the comment.
  const accepted = await c1.hub.acceptAllChanges(c1.docId, 'Kontrahent Testowy');
  assert.equal(accepted.acceptedCount, 2, 'bulk accept resolves both coalesced parts');
  assert.deepEqual(accepted.unresolved, [], 'no unresolved changes after bulk accept');
  const afterAccept = await snapshotOf(c1);
  assert.equal(afterAccept.trackedChanges.length, 0, '0 tracked changes left after bulk accept');
  assert.equal(afterAccept.comments.length, 1, 'WordCraft comment survives bulk accept');
  assert.match(afterAccept.anchors[0]!.visibleText, /— dopisek z WordCraft/, 'accepted text kept in p_001');

  // 3. D15: Bulk rejectAllChanges for Kontrahent Testowy rejects both coalesced parts and keeps Kontrahent Testowy's
  //    comment (anchored exclusively to the inserted word "WordCraft") collapsed to a point in place of the removed text.
  const c2 = await openCase('folio', 'umowa-wc-track-changes', LAWYER, original);
  t.after(c2.cleanup);
  const rejected = await c2.hub.rejectAllChanges(c2.docId, 'Kontrahent Testowy');
  assert.equal(rejected.rejectedCount, 2, rejected.decisionMessage);
  assert.deepEqual(rejected.unresolved, [], 'both coalesced parts are rejected cleanly under D15');
  assert.match(rejected.decisionMessage, /Komentarze zostawione w miejscu usuniętego tekstu: 1 \(akapit 1\)\./);
  const afterReject = await snapshotOf(c2);
  assert.equal(afterReject.trackedChanges.length, 0, '0 tracked changes left after D15 bulk reject');
  assert.equal(afterReject.comments.length, 1, 'anchored foreign comment stays intact after D15 bulk reject');
  assert.doesNotMatch(afterReject.anchors[0]!.visibleText, /— dopisek z WordCraft/, 'rejected insertion text is gone');
});
