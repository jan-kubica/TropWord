/**
 * R5: FX-6 [GEN] frozen as files (tests/fixtures/gen/*.docx) and the property T-22 over them, on every engine:
 *
 *   "folio resolves correctly or refuses with an explanation, never a silent change of foreign bytes."
 *
 * For every frozen case and every engine:
 *   1. opening either succeeds or is refused with a sentence, and a refused open writes nothing next to the file;
 *   2. the lists of what blocks the two exports are empty exactly when the export succeeds (T-22), and a refusal says why;
 *      an export that succeeds leaves every foreign element as it was (byte for byte on the old engine, canonically on folio);
 *   3. every decision (accept, reject) on each change either applies and leaves every foreign element that it did not resolve
 *      as it was, or is refused with a sentence and leaves the working copy byte for byte as it was;
 *   4. an edit, a comment and a new paragraph by the assistant do the same.
 * The test also holds the generator to the frozen files: the definitions in tests/fixtures/gen/cases.ts give the same bytes.
 * This is the test that docs/review/triage-testow-folio.md names as the guard of every foreign-* test of bin (b).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { collectForeignElements, describeForeignInvariantViolation, readForeignPackageParts } from '../../src/core/foreign-invariant';
import { normalizeDuplicateRevisions } from '../../src/core/noop-revisions';
import { foreignChangeKeys, type ForeignChangeKey } from '../../src/core/ooxml-engine';
import { LexDocxHubService } from '../../src/hub/hub-service';
import type { EngineKind } from '../../src/core/engine-session';
import { buildFx6, FX6_CASES, type Fx6Case } from '../fixtures/gen/cases';
import { ENGINES, LAWYER } from './helpers';
import { foreignContent } from '../helpers/word-output-checks';

const frozenDir = path.join(import.meta.dirname, '..', 'fixtures', 'gen');
const OWN = new Set(['Asystent', LAWYER]);
const MAX_DECISIONS = 6;

/**
 * The foreign elements that a decision on this change resolves, read from the original package: the elements with the
 * change's w:id and author. The old engine also names them from its own model (foreignChangeKeys), which does not know
 * the nested and package changes that folio shows, so the keys are taken from the bytes, the same way for every engine.
 */
async function resolvedKeys(original: Buffer, change: { changeId: string; author: string }): Promise<ForeignChangeKey[]> {
  const id = /(?:^chg_|:)(\d+)(?::[a-z0-9]+)?$/.exec(change.changeId)?.[1];
  if (!id) return [];
  const baseline = await normalizeDuplicateRevisions(original);
  return collectForeignElements(await readForeignPackageParts(baseline), OWN)
    .filter((element) => element.kind === 'authored' && element.revisionId === id && element.author === change.author)
    .map((element) => ({ part: element.part, name: element.name, revisionId: id, author: element.author }));
}

const sentence = (text: string | undefined): boolean => typeof text === 'string' && text.trim().length > 20;

interface Workspace {
  dir: string;
  fileName: string;
  working: string;
  frozen: Buffer;
  hub: LexDocxHubService;
  cleanup(): void;
}

function workspaceOf(fx6: Fx6Case, engine: EngineKind): Workspace {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), `lex-r5-fx6-${engine}-`));
  const fileName = `${fx6.name}.docx`;
  const frozen = fs.readFileSync(path.join(frozenDir, fileName));
  fs.writeFileSync(path.join(dir, fileName), frozen);
  return {
    dir,
    fileName,
    working: path.join(dir, fileName.replace(/\.docx$/, '.asystent.docx')),
    frozen,
    hub: new LexDocxHubService(dir, LAWYER, engine),
    cleanup: () => fs.rmSync(dir, { recursive: true, force: true }),
  };
}

/** The bytes that the package has now: the working copy when it exists, otherwise the original. */
const currentBytes = (w: Workspace): Buffer => fs.readFileSync(fs.existsSync(w.working) ? w.working : path.join(w.dir, w.fileName));
const directory = (w: Workspace): string => fs.readdirSync(w.dir).sort().join(',');

async function foreignViolation(before: Buffer, after: Buffer, keys: readonly ForeignChangeKey[], engine: EngineKind, options: { dropComments?: boolean; allowAddedCopies?: boolean } = {}): Promise<string | null> {
  // Owner decision: packages whose revision elements reuse the same w:id (e.g. fx6-repeated-ids, Google Docs exports)
  // are normalized once at open (unique revision w:ids, empty marks and author-less no-op tblGridChange dropped);
  // packages without duplicated ids stay byte-for-byte strict (normalizeDuplicateRevisions is a no-op for them).
  const baseline = await normalizeDuplicateRevisions(before);
  return describeForeignInvariantViolation(
    collectForeignElements(await readForeignPackageParts(baseline), OWN),
    collectForeignElements(await readForeignPackageParts(after), OWN),
    keys,
    { ...options, canonical: engine === 'folio' },
  );
}

test('R5 the frozen FX-6 files are exactly what the generator gives, and every case is listed in OPIS.md with its SHA-256', () => {
  const description = fs.readFileSync(path.join(frozenDir, 'OPIS.md'), 'utf8');
  return Promise.all(FX6_CASES.map(async (fx6) => {
    const frozen = fs.readFileSync(path.join(frozenDir, `${fx6.name}.docx`));
    const generated = await buildFx6(fx6);
    assert.ok(generated.equals(frozen), `${fx6.name}: the generator and the frozen file differ; run npx tsx tests/fixtures/gen/build.ts and update OPIS.md`);
    assert.ok(description.includes(crypto.createHash('sha256').update(frozen).digest('hex')), `${fx6.name}: OPIS.md has no SHA-256 of the frozen file`);
  })).then(() => undefined);
});

test('R5 the property can fail: a changed foreign deletion, a dropped foreign comment and a changed author are reported on both modes', async () => {
  const mutate = async (name: string, part: string, change: (xml: string) => string): Promise<Buffer> => {
    const zip = await JSZip.loadAsync(fs.readFileSync(path.join(frozenDir, `${name}.docx`)));
    zip.file(part, change(await zip.file(part)!.async('string')));
    return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
  };
  const cases: Array<[string, string, (xml: string) => string]> = [
    ['fx6-nested-revisions', 'word/document.xml', (xml) => xml.replace('CudzeSkreslenie', 'CudzeSkreslenieZmienione')],
    ['fx6-foreign-comments', 'word/comments.xml', (xml) => xml.replace(/<w:comment w:id="7".*?<\/w:comment>/s, '')],
    ['fx6-nested-revisions', 'word/document.xml', (xml) => xml.replace('w:id="61" w:author="Anna Nowak"', 'w:id="61" w:author="Ktoś Inny"')],
  ];
  for (const [name, part, change] of cases) {
    const original = fs.readFileSync(path.join(frozenDir, `${name}.docx`));
    const mutant = await mutate(name, part, change);
    for (const engine of ['ooxml', 'folio'] as const) assert.notEqual(await foreignViolation(original, mutant, [], engine), null, `${name} ${part} ${engine}`);
    for (const engine of ['ooxml', 'folio'] as const) assert.equal(await foreignViolation(original, original, [], engine), null, `${name} unchanged ${engine}`);
  }
});

for (const engine of ENGINES) {
  for (const fx6 of FX6_CASES) {
    test(`[${engine}] T-22 ${fx6.name}: opens or is refused with a reason; lists agree with both exports; foreign bytes kept`, async (t) => {
      const w = workspaceOf(fx6, engine);
      t.after(w.cleanup);
      let docId: string;
      try {
        docId = (await w.hub.openDocument(w.fileName, 'review')).docId;
      } catch (error) {
        assert.ok(sentence((error as Error).message), `${fx6.name}: the refusal to open has no explanation`);
        assert.equal(directory(w), w.fileName, 'a refused open writes nothing');
        return;
      }
      const snapshot = await w.hub.executeMcpTool('inspect_document', { docId }) as { clientExportBlockers: string[]; cleanExportBlockers: string[] };
      for (const [mode, list] of [['redline', snapshot.clientExportBlockers], ['clean', snapshot.cleanExportBlockers]] as const) {
        const before = currentBytes(w);
        const files = directory(w);
        let refusal: Error | undefined;
        let output: { outputPath: string } | undefined;
        try {
          output = await w.hub.exportForClient(docId, mode, LAWYER);
        } catch (error) {
          refusal = error as Error;
        }
        assert.equal(list.length === 0, !refusal, `${fx6.name} ${mode}: list ${JSON.stringify(list)} against export ${refusal ? `refused: ${refusal.message}` : 'done'}`);
        for (const item of list) assert.ok(sentence(item), `${fx6.name} ${mode}: a full sentence, got "${item}"`);
        if (refusal) {
          assert.ok(sentence(refusal.message), `${fx6.name} ${mode}: the refusal has no explanation`);
          assert.ok(currentBytes(w).equals(before), `${fx6.name} ${mode}: a refused export changed the package`);
          assert.equal(directory(w), files, `${fx6.name} ${mode}: a refused export wrote a file`);
        } else {
          const exportedBytes = fs.readFileSync(output!.outputPath);
          const violation = await foreignViolation(before, exportedBytes, [], engine, { dropComments: mode === 'clean', allowAddedCopies: mode === 'redline' });
          assert.equal(violation, null, `${fx6.name} ${mode}: foreign content changed in the export: ${violation}`);
          if (fx6.name === 'fx6-repeated-ids' && mode === 'redline') {
            const rawBefore = await foreignContent(before, ['Asystent', LAWYER]);
            const rawAfter = await foreignContent(exportedBytes, ['Asystent', LAWYER]);
            assert.deepEqual(rawAfter.revisions, rawBefore.revisions, `${fx6.name} ${mode}: author/kind/date/text of other authors' revisions must stay identical`);
          }
        }
      }
    });

    test(`[${engine}] T-22 ${fx6.name}: every decision and every edit is applied without touching foreign bytes, or refused with a reason`, async (t) => {
      const probe = workspaceOf(fx6, engine);
      t.after(probe.cleanup);
      let opened;
      try {
        opened = await probe.hub.openDocument(probe.fileName, 'review');
      } catch (error) {
        assert.ok(sentence((error as Error).message));
        return;
      }
      const snapshot = await probe.hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
        anchors: Array<{ anchorId: string; visibleText: string }>;
        trackedChanges: Array<{ changeId: string; author: string }>;
      };
      const original = currentBytes(probe);

      /** One action in a fresh workspace; returns what happened and checks the property. */
      async function attempt(label: string, act: (w: Workspace, docId: string, model: Awaited<ReturnType<LexDocxHubService['openDocument']>>['model']) => Promise<{ refused: boolean; reason?: string; keys: ForeignChangeKey[] }>) {
        const w = workspaceOf(fx6, engine);
        try {
          const open = await w.hub.openDocument(w.fileName, 'review');
          const before = currentBytes(w);
          const files = directory(w);
          let outcome: { refused: boolean; reason?: string; keys: ForeignChangeKey[] };
          try {
            outcome = await act(w, open.docId, open.model);
          } catch (error) {
            outcome = { refused: true, reason: (error as Error).message, keys: [] };
          }
          if (outcome.refused) {
            assert.ok(sentence(outcome.reason), `${fx6.name} ${label}: refused without an explanation (${outcome.reason})`);
            assert.ok(currentBytes(w).equals(before), `${fx6.name} ${label}: a refusal changed the working copy`);
            assert.equal(directory(w), files, `${fx6.name} ${label}: a refusal wrote a file`);
          } else {
            const violation = await foreignViolation(original, currentBytes(w), outcome.keys, engine);
            assert.equal(violation, null, `${fx6.name} ${label}: a foreign element changed silently: ${violation}`);
          }
        } finally {
          w.cleanup();
        }
      }

      for (const change of snapshot.trackedChanges.slice(0, MAX_DECISIONS)) {
        for (const action of ['accept', 'reject'] as const) {
          await attempt(`${action} ${change.changeId}`, async (w, docId, model) => {
            const keys = [...foreignChangeKeys(model, [change.changeId]), ...(await resolvedKeys(original, change))];
            const { result } = await w.hub.resolveChange(docId, change.changeId, action);
            return { refused: result.status === 'rejected', reason: (result as { reason?: string }).reason, keys };
          });
        }
      }
      const anchor = snapshot.anchors.find((item) => item.visibleText.trim().length > 8);
      if (anchor) {
        const word = /\p{L}{4,}/u.exec(anchor.visibleText)?.[0];
        if (word) {
          await attempt('propose_edit', async (w, docId) => {
            const answer = await w.hub.executeMcpTool('propose_edit', { docId, anchorId: anchor.anchorId, oldText: word, newText: 'Zapis', reason: 'Próba.' }) as { status: string; reason?: string };
            return { refused: answer.status === 'rejected', reason: answer.reason, keys: [] };
          });
          await attempt('propose_comment', async (w, docId) => {
            const answer = await w.hub.executeMcpTool('propose_comment', { docId, anchorId: anchor.anchorId, quote: word, body: 'Uwaga próbna.', category: 'question' }) as { status: string; reason?: string };
            return { refused: answer.status === 'rejected', reason: answer.reason, keys: [] };
          });
        }
        await attempt('propose_insert_paragraph', async (w, docId) => {
          const answer = await w.hub.executeMcpTool('propose_insert_paragraph', { docId, afterAnchorId: anchor.anchorId, text: 'Nowy akapit próbny.', reason: 'Próba.' }) as { status: string; reason?: string };
          return { refused: answer.status === 'rejected', reason: answer.reason, keys: [] };
        });
      }
    });
  }
}
