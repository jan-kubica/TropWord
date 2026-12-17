/**
 * Zero-leak privacy tests for "Zadania dla Asystenta":
 * - Canary string in task instruction & 1A selection MUST NEVER appear in:
 *   - X.asystent.docx
 *   - X.klient.docx
 *   - X.final.docx
 *   - X.redline.docx
 *   - saveSessionAsCopy (.docx)
 *   - session log summaries
 * - Positive control: canary MUST appear in X.asystent.session.json (`lawyerInstructions`).
 * - Static import guard: export-*, compare-*, pdf-* modules NEVER import `lawyer-tasks`.
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { DocumentSnapshot } from '../core/types';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const FIXTURES = path.join(REPO_ROOT, 'tests/fixtures/edytor');
const CANARY = 'TAJNA_DYREKTYWA_KANAREK_9F3A7C11';

async function assertDocxContainsNoSecrets(docxPath: string, secrets: readonly string[], label: string): Promise<void> {
  const bytes = fs.readFileSync(docxPath);
  const zip = await JSZip.loadAsync(bytes);
  for (const [entryName, file] of Object.entries(zip.files)) {
    if (file.dir) continue;
    const text = await file.async('string');
    for (const secret of secrets) {
      assert.equal(text.includes(secret), false, `${label} (${entryName}): XML leaked secret ${secret}`);
    }
  }
}

test('Canary & li_ id zero-leak across propose_edit/comment/batch, .asystent.docx, .klient.docx, .final.docx, .redline.docx, saveSessionAsCopy, and session log', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-tasks-leak-'));
  fs.copyFileSync(path.join(FIXTURES, 'umowa-lo.docx'), path.join(dir, 'Umowa.docx'));
  fs.copyFileSync(path.join(FIXTURES, 'recenzja-lo.docx'), path.join(dir, 'Umowa_v2.docx'));

  const hub = new LexDocxHubService(dir, 'r.pr. Jan Testowy', { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  const opened = await hub.openDocument('Umowa.docx', 'review');
  const docId = opened.docId;
  const p2 = opened.snapshot.anchors.find((a) => a.anchorId === 'p_002')!;
  const p3 = opened.snapshot.anchors.find((a) => a.anchorId === 'p_003')!;
  assert.ok(p2?.stableId && p3?.stableId);

  // Set 1A selection with canary & create 1B task with canary.
  hub.setWindowSelection(docId, 'win1', {
    kind: 'range',
    stableIds: [p2.stableId!],
    quote: CANARY,
    docRevision: opened.docRevision,
  });

  const created = await hub.createLawyerInstruction(docId, {
    instruction: `Poufna uwaga dla asystenta: ${CANARY}`,
    anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 20) },
  });
  const taskId = created.task.id;
  assert.match(taskId, /^li_/);
  const secrets = [CANARY, taskId, 'li_'];

  // Link task through propose_comment and propose_batch (propose_edit + propose_insert_paragraph) before exporting.
  const commentRes = (await hub.executeMcpTool('propose_comment', {
    docId,
    anchorId: p2.stableId!,
    quote: p2.visibleText.slice(0, 12),
    body: 'Komentarz techniczny do weryfikacji.',
    category: 'suggestion',
    instructionIds: [taskId],
  })) as { status: string; linkedInstructionIds?: string[] };
  assert.equal(commentRes.status, 'applied');
  assert.deepEqual(commentRes.linkedInstructionIds, [taskId]);

  const batchRes = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      {
        stepId: 's1',
        tool: 'propose_insert_paragraph',
        args: {
          afterAnchorId: p3.stableId!,
          text: 'Dodatkowe postanowienie testowe.',
          reason: 'Uzupełnienie umowy.',
          instructionIds: [taskId],
        },
      },
    ],
  })) as { status: string; steps: Array<{ changeId?: string; linkedInstructionIds?: string[] }> };
  assert.equal(batchRes.status, 'applied');
  assert.deepEqual(batchRes.steps[0]?.linkedInstructionIds, [taskId]);

  // Approve the Assistant change so clean export succeeds while link remains in session.json.
  if (batchRes.steps[0]?.changeId) {
    await hub.approveChange(docId, batchRes.steps[0].changeId);
  }

  // Save working copy so X.asystent.docx exists on disk.
  await hub.saveWorkingCopy(docId);

  const workingPath = path.join(dir, 'Umowa.asystent.docx');
  const sessionPath = path.join(dir, 'Umowa.asystent.session.json');

  // Positive control: canary & taskId MUST exist inside X.asystent.session.json (`lawyerInstructions`).
  const sidecarRaw = JSON.parse(fs.readFileSync(sessionPath, 'utf8')) as {
    lawyerInstructions?: unknown[];
    log?: unknown[];
  };
  assert.equal(JSON.stringify(sidecarRaw.lawyerInstructions ?? []).includes(CANARY), true, 'positive control: canary in lawyerInstructions');
  assert.equal(JSON.stringify(sidecarRaw.lawyerInstructions ?? []).includes(taskId), true, 'positive control: taskId in lawyerInstructions');

  // Negative check on session logs (both in-memory and persisted in session.json): NEVER leak canary or `li_` ids.
  for (const entry of [...hub.getSessionLogs(docId), ...(sidecarRaw.log ?? [])]) {
    const serialized = JSON.stringify(entry);
    assert.equal(serialized.includes(CANARY), false, `session log leaked canary: ${serialized}`);
    assert.equal(serialized.includes('li_'), false, `session log leaked li_ id: ${serialized}`);
  }

  // Negative check on X.asystent.docx.
  await assertDocxContainsNoSecrets(workingPath, secrets, 'X.asystent.docx');

  // Export redline (X.klient.docx) and clean (X.final.docx).
  const redlineExp = await hub.exportForClient(docId, 'redline', 'r.pr. Jan Testowy');
  await assertDocxContainsNoSecrets(redlineExp.outputPath, secrets, 'X.klient.docx');

  const cleanExp = await hub.exportForClient(docId, 'clean', 'r.pr. Jan Testowy');
  await assertDocxContainsNoSecrets(cleanExp.outputPath, secrets, 'X.final.docx');

  // Save session as copy.
  const copyRes = await hub.saveSessionAsCopy(docId);
  await assertDocxContainsNoSecrets(copyRes.outputPath, secrets, 'saveSessionAsCopy');

  // Compare workspace documents (X.redline.docx).
  const cmpRes = await hub.compareWorkspaceDocuments({
    left: 'Umowa.docx',
    right: 'Umowa_v2.docx',
    openChanges: 'accept',
  });
  assert.equal(cmpRes.ok, true, cmpRes.ok ? '' : cmpRes.reason);
  if (cmpRes.ok) {
    await assertDocxContainsNoSecrets(cmpRes.outputPath, secrets, 'X.redline.docx');
  }
});

test('Static import guard: export-*, compare-*, pdf-* modules never import lawyer-tasks', () => {
  const dirs = [path.join(REPO_ROOT, 'src/core'), path.join(REPO_ROOT, 'src/hub'), path.join(REPO_ROOT, 'src/hub/service')];
  const checked: string[] = [];
  for (const dir of dirs) {
    if (!fs.existsSync(dir)) continue;
    for (const entry of fs.readdirSync(dir)) {
      if (!entry.endsWith('.ts') && !entry.endsWith('.mjs')) continue;
      if (entry.endsWith('.test.ts')) continue;
      if (/^(export|compare|pdf)[-.]/i.test(entry)) {
        const full = path.join(dir, entry);
        checked.push(path.relative(REPO_ROOT, full));
        const content = fs.readFileSync(full, 'utf8');
        assert.doesNotMatch(
          content,
          /lawyer-tasks/,
          `${path.relative(REPO_ROOT, full)} must never import lawyer-tasks`,
        );
      }
    }
  }
  assert.ok(checked.length >= 4, `Expected at least 4 export/compare/pdf modules to check, found: ${checked.join(', ')}`);
});
