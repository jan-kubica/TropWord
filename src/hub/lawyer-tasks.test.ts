/**
 * Unit & integration tests for "Zadania dla Asystenta" (1A live selection + 1B private task queue):
 * - CRUD, withWindowsFlushed, 409 expectedUpdatedAt conflict, clear-done
 * - Tolerant sidecar restore (one malformed entry dropped, rest preserved, seq monotonic)
 * - Preservation across reloadDocument and resetToOriginal (pruning vanished change links -> open)
 * - Stale/merged paragraph reconciliation via D17 ledger & unique-quote fallback
 * - 1A multi-window selection, disconnect cleanup, TTL & stale flag
 * - MCP open_document & inspect_document (unfiltered by sectionFilter)
 * - MCP instructionIds linking on propose_edit, propose_insert_paragraph, propose_comment, propose_batch
 *   (fail-open unknown id, rollback-safe failed batch, approve/accept -> done, reject -> open)
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { AddressInfo } from 'node:net';
import { fileURLToPath } from 'node:url';
import {
  LexDocxHubService,
  LawyerTaskConflictError,
  LawyerTaskNotFoundError,
} from './hub-service';
import { LawyerTasksStore } from './lawyer-tasks-store';
import { LAWYER_INSTRUCTIONS_NOTE, LAWYER_TASK_LIMITS, reconcileLawyerInstructions } from '../core/lawyer-tasks';
import type {
  ActiveSelectionView,
  ApplyResult,
  DocumentSnapshot,
  LawyerInstruction,
  LawyerInstructionView,
  ProposeBatchResult,
} from '../core/types';
import type { HubEvent, PersistedSessionSidecar } from './hub-types';
import { createServer } from '../../server';

const FIXTURES = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../tests/fixtures/edytor');

interface InspectWithTasks extends DocumentSnapshot {
  lawyerSelection?: ActiveSelectionView;
  openInstructionsCount?: number;
  lawyerInstructionsNote?: string;
}

async function setupFixtureHub(t: TestContext, fixtureName: 'umowa-lo.docx' | 'recenzja-lo.docx' = 'umowa-lo.docx') {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-tasks-'));
  const filePath = path.join(dir, fixtureName);
  fs.copyFileSync(path.join(FIXTURES, fixtureName), filePath);
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Testowy', { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });
  const opened = (await hub.executeMcpTool('open_document', { filePath: fixtureName })) as {
    docId: string;
    docRevision: number;
    openInstructionsCount?: number;
  };
  const workingPath = path.join(dir, fixtureName.replace(/\.docx$/, '.asystent.docx'));
  const sessionPath = path.join(dir, fixtureName.replace(/\.docx$/, '.asystent.session.json'));
  const inspect = (extra: Record<string, unknown> = {}) =>
    hub.executeMcpTool('inspect_document', { docId: opened.docId, ...extra }) as Promise<InspectWithTasks>;
  return { dir, hub, docId: opened.docId, fixtureName, workingPath, sessionPath, inspect };
}

test('CRUD, withWindowsFlushed, 409 conflict, light doc:instructions event, and clear-done', async (t) => {
  const { hub, docId, inspect } = await setupFixtureHub(t);
  const snap = await inspect();
  const p2 = snap.anchors.find((a) => a.anchorId === 'p_002')!;
  assert.ok(p2?.stableId);

  let flushCalls = 0;
  hub.setEditorFlushGate(async () => {
    flushCalls += 1;
    return null;
  });

  const events: HubEvent[] = [];
  hub.subscribe((ev) => events.push(ev));

  const created = await hub.createLawyerInstruction(docId, {
    instruction: 'Skróć termin do 7 dni i dodaj odsetki ustawowe.',
    anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 20) },
  });
  assert.equal(flushCalls, 1, 'createLawyerInstruction must flush windows first');
  assert.equal(created.task.seq, 1);
  assert.match(created.task.id, /^li_[0-9a-f]{8}$/);
  assert.equal(created.task.status, 'open');
  assert.equal(created.lawyerInstructions.length, 1);
  assert.ok(events.some((ev) => ev.type === 'doc:instructions'), 'emits light doc:instructions');
  assert.ok(!events.some((ev) => ev.type === 'doc:state'), 'does not emit heavy doc:state on task CRUD');

  // Update text & verify 409 conflict on stale expectedUpdatedAt.
  const staleUpdatedAt = created.task.updatedAt;
  await new Promise((resolve) => setTimeout(resolve, 5));
  const updated = await hub.updateLawyerInstruction(docId, created.task.id, {
    instruction: 'Skróć termin do 5 dni roboczych.',
    expectedUpdatedAt: staleUpdatedAt,
  });
  assert.equal(updated.task.instruction, 'Skróć termin do 5 dni roboczych.');

  await assert.rejects(
    () =>
      hub.updateLawyerInstruction(docId, created.task.id, {
        instruction: 'Stara wersja z innej karty',
        expectedUpdatedAt: staleUpdatedAt,
      }),
    LawyerTaskConflictError,
  );

  // Mark done, then reopen, then mark done and clear-done.
  const markedDone = await hub.updateLawyerInstruction(docId, created.task.id, { done: true });
  assert.equal(markedDone.task.status, 'done');

  const reopened = await hub.updateLawyerInstruction(docId, created.task.id, { done: false });
  assert.equal(reopened.task.status, 'open');

  await hub.updateLawyerInstruction(docId, created.task.id, { done: true });
  const cleared = await hub.clearDoneLawyerInstructions(docId);
  assert.equal(cleared.removedCount, 1);
  assert.equal(cleared.lawyerInstructions.length, 0);

  await assert.rejects(() => hub.deleteLawyerInstruction(docId, created.task.id), LawyerTaskNotFoundError);
});

test('REST routes: 201 create, 409 conflict on PATCH, DELETE, clear-done, and /api/documents/active keeps done tasks', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-tasks-rest-'));
  const stateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-tasks-state-'));
  fs.copyFileSync(path.join(FIXTURES, 'umowa-lo.docx'), path.join(dir, 'umowa-lo.docx'));
  const token = 'a'.repeat(64);
  const srv = await createServer({
    workspace: dir,
    port: 0,
    author: 'r.pr. Jan Testowy',
    token,
    stateDir,
    serveUi: false,
  });
  t.after(async () => {
    await srv.close();
    fs.rmSync(dir, { recursive: true, force: true });
    fs.rmSync(stateDir, { recursive: true, force: true });
  });

  const { port } = srv.server.address() as AddressInfo;
  const origin = `http://127.0.0.1:${port}`;
  const headers = { 'X-LexDocx-Token': token, 'Content-Type': 'application/json' };
  const opened = (await (
    await fetch(`${origin}/api/documents/open`, {
      method: 'POST',
      headers,
      body: JSON.stringify({ filePath: 'umowa-lo.docx' }),
    })
  ).json()) as { docId: string; snapshot: DocumentSnapshot };
  const p2 = opened.snapshot.anchors.find((a) => a.anchorId === 'p_002')!;

  const createRes = await fetch(`${origin}/api/documents/${opened.docId}/instructions`, {
    method: 'POST',
    headers,
    body: JSON.stringify({
      instruction: 'Sprawdź wysokość kary umownej.',
      anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 18) },
    }),
  });
  assert.equal(createRes.status, 201);
  const created = (await createRes.json()) as { task: LawyerInstructionView };
  assert.equal(created.task.seq, 1);

  const patchDone = await fetch(`${origin}/api/documents/${opened.docId}/instructions/${created.task.id}`, {
    method: 'PATCH',
    headers,
    body: JSON.stringify({ done: true, expectedUpdatedAt: created.task.updatedAt }),
  });
  assert.equal(patchDone.status, 200);

  // Stale expectedUpdatedAt -> 409 Conflict.
  const conflictRes = await fetch(`${origin}/api/documents/${opened.docId}/instructions/${created.task.id}`, {
    method: 'PATCH',
    headers,
    body: JSON.stringify({ instruction: 'Konflikt', expectedUpdatedAt: created.task.updatedAt }),
  });
  assert.equal(conflictRes.status, 409);

  // GET /api/documents/active keeps done tasks for the browser UI (unlike MCP inspect_document).
  const activeRes = (await (
    await fetch(`${origin}/api/documents/active?docId=${opened.docId}`, { headers })
  ).json()) as { active: { snapshot: DocumentSnapshot } };
  assert.equal(activeRes.active.snapshot.lawyerInstructions?.length, 1);
  assert.equal(activeRes.active.snapshot.lawyerInstructions?.[0]?.status, 'done');

  // Clear done via REST.
  const clearRes = await fetch(`${origin}/api/documents/${opened.docId}/instructions/clear-done`, {
    method: 'POST',
    headers,
    body: JSON.stringify({}),
  });
  assert.equal(clearRes.status, 200);
  const cleared = (await clearRes.json()) as { removedCount: number; lawyerInstructions: LawyerInstructionView[] };
  assert.equal(cleared.removedCount, 1);
  assert.equal(cleared.lawyerInstructions.length, 0);
});

test('Tolerant sidecar restore drops malformed entry without bricking valid tasks, and preserves monotonic seq', async (t) => {
  const { dir, hub, docId, fixtureName, sessionPath, inspect } = await setupFixtureHub(t);
  await hub.saveWorkingCopy(docId);
  const snap = await inspect();
  const p2 = snap.anchors.find((a) => a.anchorId === 'p_002')!;

  const t1 = await hub.createLawyerInstruction(docId, {
    instruction: 'Pierwsze poprawne zadanie.',
    anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 15) },
  });
  await hub.close();

  // Inject one malformed task into X.asystent.session.json alongside the valid one.
  const rawSidecar = JSON.parse(fs.readFileSync(sessionPath, 'utf8')) as PersistedSessionSidecar & {
    lawyerInstructions: unknown[];
  };
  rawSidecar.lawyerInstructions.push({ id: 'li_bad', seq: -5, instruction: '', anchor: null });
  rawSidecar.lawyerInstructionSeq = 7;
  fs.writeFileSync(sessionPath, JSON.stringify(rawSidecar, null, 2));

  const hub2 = new LexDocxHubService(dir, 'r.pr. Jan Testowy', { enableDiskWatch: false });
  t.after(() => hub2.close());
  const reopened = (await hub2.executeMcpTool('open_document', { filePath: fixtureName })) as {
    docId: string;
    openInstructionsCount?: number;
  };
  assert.equal(reopened.openInstructionsCount, 1);

  const insp = (await hub2.executeMcpTool('inspect_document', { docId: reopened.docId })) as InspectWithTasks;
  assert.equal(insp.lawyerInstructions?.length, 1);
  assert.equal(insp.lawyerInstructions?.[0]?.id, t1.task.id);

  // Next created task gets seq #8 (monotonic, never reuses).
  const t2 = await hub2.createLawyerInstruction(reopened.docId, {
    instruction: 'Drugie zadanie po restarcie.',
    anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 15) },
  });
  assert.equal(t2.task.seq, 8);
});

test('Tasks survive reloadDocument and resetToOriginal; vanished change links revert status to open', async (t) => {
  const { hub, docId, inspect } = await setupFixtureHub(t, 'recenzja-lo.docx');
  const snap = await inspect();
  const pay = snap.anchors.find((a) => a.visibleText.includes('14 dni'))!;
  assert.ok(pay?.stableId);

  const task = await hub.createLawyerInstruction(docId, {
    instruction: 'Zmień termin płatności na 21 dni.',
    anchor: { stableIds: [pay.stableId!], quote: '14 dni' },
  });

  // Link a proposal -> task transitions open -> proposed.
  const edit = (await hub.executeMcpTool('propose_edit', {
    docId,
    anchorId: pay.stableId!,
    oldText: '14 dni',
    newText: '21 dni',
    reason: 'Zgodnie z zadaniem prawnika.',
    instructionIds: [task.task.id],
  })) as ApplyResult;
  assert.equal(edit.status, 'applied');
  assert.deepEqual(edit.linkedInstructionIds, [task.task.id]);

  const afterPropose = await inspect();
  assert.equal(afterPropose.lawyerInstructions?.[0]?.status, 'proposed');

  // Reset to original -> Assistant change vanishes, task stays and reverts to open!
  const reset = await hub.resetToOriginal(docId);
  assert.equal(reset.snapshot.lawyerInstructions?.length, 1);
  assert.equal(reset.snapshot.lawyerInstructions?.[0]?.id, task.task.id);
  assert.equal(reset.snapshot.lawyerInstructions?.[0]?.status, 'open');

  // Reload from disk -> task still preserved!
  const reloaded = await hub.reloadDocument(docId, { confirm: true });
  assert.equal(reloaded.snapshot.lawyerInstructions?.length, 1);
  assert.equal(reloaded.snapshot.lawyerInstructions?.[0]?.id, task.task.id);
  assert.equal(reloaded.snapshot.lawyerInstructions?.[0]?.status, 'open');
});

test('Reconciliation follows D17 mergedInto ledger, unique-quote fallback, and text_changed / missing states', () => {
  const taskMerged: LawyerInstruction = {
    id: 'li_11111111',
    seq: 1,
    instruction: 'Sprawdź po scaleniu.',
    anchor: { stableIds: ['pid_AAAAAAAA'], quote: 'kara umowna wynosi' },
    locationLabelAtPin: '§ 5',
    docRevisionAtPin: 1,
    createdAt: '2026-12-17T08:00:00Z',
    updatedAt: '2026-12-17T08:00:00Z',
  };
  const taskMissing: LawyerInstruction = {
    id: 'li_22222222',
    seq: 2,
    instruction: 'Sprawdź usunięty akapit.',
    anchor: { stableIds: ['pid_CCCCCCCC'], quote: 'zupełnie nieistniejący cytat' },
    locationLabelAtPin: '§ 9',
    docRevisionAtPin: 1,
    createdAt: '2026-12-17T08:00:00Z',
    updatedAt: '2026-12-17T08:00:00Z',
  };
  const taskUniqueQuote: LawyerInstruction = {
    id: 'li_33333333',
    seq: 3,
    instruction: 'Sprawdź po unikalnym cytacie.',
    anchor: { stableIds: ['pid_DDDDDDDD'], quote: 'unikalna klauzula poufności przez 5 lat' },
    locationLabelAtPin: '§ 7',
    docRevisionAtPin: 1,
    createdAt: '2026-12-17T08:00:00Z',
    updatedAt: '2026-12-17T08:00:00Z',
  };
  const taskChanged: LawyerInstruction = {
    id: 'li_44444444',
    seq: 4,
    instruction: 'Sprawdź po zmianie tekstu.',
    anchor: { stableIds: ['pid_BBBBBBBB'], quote: 'stary cytat' },
    locationLabelAtPin: '§ 5',
    docRevisionAtPin: 1,
    createdAt: '2026-12-17T08:00:00Z',
    updatedAt: '2026-12-17T08:00:00Z',
  };

  const views = reconcileLawyerInstructions(
    [taskMerged, taskMissing, taskUniqueQuote, taskChanged],
    {
      anchors: [
        {
          anchorId: 'p_001',
          stableId: 'pid_BBBBBBBB',
          kind: 'paragraph',
          style: 'Normal',
          locationLabel: '§ 5 ust. 1',
          visibleText: 'Strony ustalają, że kara umowna wynosi 10%.',
          hasTrackedChanges: false,
        },
        {
          anchorId: 'p_002',
          stableId: 'pid_EEEEEEEE',
          kind: 'paragraph',
          style: 'Normal',
          locationLabel: '§ 7 ust. 1',
          visibleText: 'Obowiązuje unikalna klauzula poufności przez 5 lat od rozwiązania.',
          hasTrackedChanges: false,
        },
      ],
      trackedChanges: [],
      comments: [],
    },
    {
      removed: {
        pid_AAAAAAAA: { kind: 'merged', into: 'pid_BBBBBBBB', rev: 2 },
      },
    },
  );

  assert.equal(views[0]?.anchorState, 'ok');
  assert.equal(views[0]?.mergedIntoStableId, 'pid_BBBBBBBB');
  assert.equal(views[0]?.anchorId, 'p_001');

  assert.equal(views[1]?.anchorState, 'missing');
  assert.equal(views[1]?.anchorId, undefined);

  assert.equal(views[2]?.anchorState, 'ok');
  assert.equal(views[2]?.anchorId, 'p_002');

  assert.equal(views[3]?.anchorState, 'text_changed');
});

test('1A live selection: multi-window latest-wins, window disconnect cleanup, stale flag, and 2h TTL expiry', () => {
  const store = new LawyerTasksStore();
  const anchors = [
    {
      anchorId: 'p_001',
      stableId: 'pid_11111111',
      kind: 'paragraph' as const,
      style: 'Normal' as const,
      locationLabel: '§ 1',
      visibleText: 'Pierwszy akapit umowy.',
      hasTrackedChanges: false,
    },
    {
      anchorId: 'p_002',
      stableId: 'pid_22222222',
      kind: 'paragraph' as const,
      style: 'Normal' as const,
      locationLabel: '§ 2',
      visibleText: 'Drugi akapit umowy.',
      hasTrackedChanges: false,
    },
  ];

  const t0 = new Date('2026-12-17T10:00:00.000Z');
  const t1 = new Date('2026-12-17T10:00:10.000Z');
  store.setSelection('doc1', 'winA', { kind: 'range', stableIds: ['pid_11111111'], quote: 'Pierwszy', docRevision: 1 }, t0);
  store.setSelection('doc1', 'winB', { kind: 'range', stableIds: ['pid_22222222'], quote: 'Drugi', docRevision: 1 }, t1);

  const latest = store.getActiveSelection('doc1', anchors, t1.getTime() + 5_000);
  assert.equal(latest?.quote, 'Drugi');
  assert.equal(latest?.anchorId, 'p_002');
  assert.equal(latest?.stale, false);

  // Closing winB falls back to winA.
  store.clearWindow('winB');
  const afterClose = store.getActiveSelection('doc1', anchors, t0.getTime() + LAWYER_TASK_LIMITS.selectionStaleMs + 1000);
  assert.equal(afterClose?.quote, 'Pierwszy');
  assert.equal(afterClose?.stale, true);

  // Past 2h TTL -> pruned and returns undefined.
  const expired = store.getActiveSelection('doc1', anchors, t0.getTime() + LAWYER_TASK_LIMITS.selectionTtlMs + 1000);
  assert.equal(expired, undefined);
});

test('MCP inspect_document (unfiltered by sectionFilter) + propose_batch linking (fail-open, rollback-safe, approve->done, reject->open)', async (t) => {
  const { hub, docId, inspect } = await setupFixtureHub(t, 'recenzja-lo.docx');
  const snap = await inspect();
  const pay = snap.anchors.find((a) => a.visibleText.includes('14 dni'))!;
  const copy = snap.anchors.find((a) => a.visibleText.includes('dwóch'))!;

  const t1 = await hub.createLawyerInstruction(docId, {
    instruction: 'Wydłuż termin płatności do 21 dni.',
    anchor: { stableIds: [pay.stableId!], quote: '14 dni' },
  });
  const t2 = await hub.createLawyerInstruction(docId, {
    instruction: 'Zmień liczbę egzemplarzy na trzy.',
    anchor: { stableIds: [copy.stableId!], quote: 'dwóch' },
  });

  // Publish 1A live selection.
  hub.setWindowSelection(docId, 'win1', {
    kind: 'range',
    stableIds: [pay.stableId!],
    quote: '14 dni',
    docRevision: snap.docRevision,
  });

  // inspect_document with a non-matching sectionFilter STILL includes lawyerSelection, lawyerInstructions, openInstructionsCount & note.
  const filtered = await inspect({ sectionFilter: 'nieistniejąca-sekcja-xyz' });
  assert.equal(filtered.anchors.length, 0);
  assert.equal(filtered.lawyerSelection?.quote, '14 dni');
  assert.equal(filtered.lawyerInstructions?.length, 2);
  assert.equal(filtered.openInstructionsCount, 2);
  assert.equal(filtered.lawyerInstructionsNote, LAWYER_INSTRUCTIONS_NOTE);

  // Failed batch (invalid oldText on step 2) must NOT link step 1's task (rollback-safe).
  const failedBatch = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      {
        stepId: 's1',
        tool: 'propose_edit',
        args: {
          anchorId: pay.stableId!,
          oldText: '14 dni',
          newText: '21 dni',
          reason: 'Termin płatności.',
          instructionIds: [t1.task.id],
        },
      },
      {
        stepId: 's2',
        tool: 'propose_edit',
        args: {
          anchorId: copy.stableId!,
          oldText: 'NIEISTNIEJACY_FRAGMENT',
          newText: 'trzech',
          reason: 'Błędny krok.',
          instructionIds: [t2.task.id],
        },
      },
    ],
  })) as ProposeBatchResult;
  assert.equal(failedBatch.status, 'rejected');
  const afterFailed = await inspect();
  assert.equal(afterFailed.lawyerInstructions?.find((x) => x.id === t1.task.id)?.status, 'open');
  assert.equal(afterFailed.lawyerInstructions?.find((x) => x.id === t2.task.id)?.status, 'open');

  // Valid batch with one unknown instructionId (fail-open: proposal still applies and reports instructionWarnings).
  const appliedBatch = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      {
        stepId: 's1',
        tool: 'propose_edit',
        args: {
          anchorId: pay.stableId!,
          oldText: '14 dni',
          newText: '21 dni',
          reason: 'Termin płatności.',
          instructionIds: [t1.task.id, 'li_deadbeef'],
        },
      },
      {
        stepId: 's2',
        tool: 'propose_edit',
        args: {
          anchorId: copy.stableId!,
          oldText: 'dwóch',
          newText: 'trzech',
          reason: 'Liczba egzemplarzy.',
          instructionIds: [t2.task.id],
        },
      },
    ],
  })) as ProposeBatchResult;
  assert.equal(appliedBatch.status, 'applied');
  assert.deepEqual(appliedBatch.steps[0]?.linkedInstructionIds, [t1.task.id]);
  assert.equal(appliedBatch.steps[0]?.instructionWarnings?.length, 1);
  assert.deepEqual(appliedBatch.steps[1]?.linkedInstructionIds, [t2.task.id]);

  const change1Id = appliedBatch.steps[0]?.changeId!;
  const change2Id = appliedBatch.steps[1]?.changeId!;
  assert.ok(change1Id && change2Id);

  const afterApplied = await inspect();
  assert.equal(afterApplied.lawyerInstructions?.find((x) => x.id === t1.task.id)?.status, 'proposed');
  assert.equal(afterApplied.lawyerInstructions?.find((x) => x.id === t2.task.id)?.status, 'proposed');

  // Approve change 1 (as UI does for Assistant changes) -> t1 becomes done (and disappears from MCP open+proposed list!).
  const approved = await hub.approveChange(docId, change1Id);
  assert.equal(approved.snapshot.lawyerInstructions?.find((x) => x.id === t1.task.id)?.status, 'done');

  // Reject change 2 -> t2 cleanly reverts to open!
  const rejected = await hub.resolveChange(docId, change2Id, 'reject');
  assert.equal(rejected.snapshot.lawyerInstructions?.find((x) => x.id === t2.task.id)?.status, 'open');

  // inspect_document returns only open + proposed (t2 is open, t1 is done and excluded).
  const afterDecisions = await inspect();
  assert.deepEqual(
    afterDecisions.lawyerInstructions?.map((x) => ({ id: x.id, status: x.status })),
    [{ id: t2.task.id, status: 'open' }],
  );
  assert.equal(afterDecisions.openInstructionsCount, 1);
});

test('Reopen clears resolved linked comment thread, delete+restore preserves verbatim id/seq/links/createdAt, and logs omit li_ & raw p_NNN', async (t) => {
  const { hub, docId, inspect } = await setupFixtureHub(t, 'recenzja-lo.docx');
  const snap = await inspect();
  const pay = snap.anchors.find((a) => a.visibleText.includes('14 dni'))!;
  assert.ok(pay?.stableId);

  const created = await hub.createLawyerInstruction(docId, {
    instruction: 'Wyjaśnij termin płatności w komentarzu.',
    anchor: { stableIds: [pay.stableId!], quote: '14 dni' },
  });
  const taskId = created.task.id;

  // Link via propose_comment -> proposed -> resolve comment thread -> done -> reopen (done: false) -> open!
  const commentRes = (await hub.executeMcpTool('propose_comment', {
    docId,
    anchorId: pay.stableId!,
    quote: '14 dni',
    body: 'Proponuję wydłużenie terminu do 21 dni.',
    category: 'suggestion',
    instructionIds: [taskId],
  })) as ApplyResult & { commentId?: string };
  assert.equal(commentRes.status, 'applied');
  assert.ok(commentRes.commentId);

  const afterComment = await inspect();
  assert.equal(afterComment.lawyerInstructions?.find((x) => x.id === taskId)?.status, 'proposed');

  const resolved = await hub.resolveCommentThread(docId, commentRes.commentId!, true);
  assert.equal(resolved.snapshot.lawyerInstructions?.find((x) => x.id === taskId)?.status, 'done');

  const reopened = await hub.updateLawyerInstruction(docId, taskId, { done: false });
  assert.equal(reopened.task.status, 'open', 'reopening a task completed by a resolved comment thread must return it to open');

  // Link a change so task is `proposed`, then delete & restore verbatim: id, seq, links, status & createdAt survive intact!
  const editRes = (await hub.executeMcpTool('propose_edit', {
    docId,
    anchorId: pay.stableId!,
    oldText: '14 dni',
    newText: '21 dni',
    reason: 'Wydłużenie terminu.',
    instructionIds: [taskId],
  })) as ApplyResult;
  assert.equal(editRes.status, 'applied');

  const beforeDelete = (await inspect()).lawyerInstructions?.find((x) => x.id === taskId)!;
  assert.equal(beforeDelete.status, 'proposed');
  assert.deepEqual(beforeDelete.linkedChangeIds, [editRes.changeId]);

  await hub.deleteLawyerInstruction(docId, taskId);
  assert.equal((await inspect()).lawyerInstructions?.length ?? 0, 0);

  const restored = await hub.restoreLawyerInstruction(docId, taskId);
  assert.equal(restored.task.id, taskId);
  assert.equal(restored.task.seq, created.task.seq);
  assert.equal(restored.task.createdAt, created.task.createdAt);
  assert.equal(restored.task.status, 'proposed');
  assert.deepEqual(restored.task.linkedChangeIds, [editRes.changeId]);

  // Session log summaries must never include `li_` ids or raw positional `p_NNN`.
  const taskLogs = hub.getSessionLogs(docId).filter((entry) => entry.tool === 'lawyer_task');
  assert.ok(taskLogs.length >= 4);
  for (const entry of taskLogs) {
    assert.equal(entry.summary.includes('li_'), false, `summary leaked li_ id: ${entry.summary}`);
    assert.equal(/\bp_\d{3,}\b/.test(entry.summary), false, `summary leaked raw anchorId: ${entry.summary}`);
  }
});

test('Comment-linked task persists commentIdentities in session.json and stays proposed across Hub restart', async (t) => {
  const { dir, hub, docId, fixtureName, inspect } = await setupFixtureHub(t, 'recenzja-lo.docx');
  const snap = await inspect();
  const pay = snap.anchors.find((a) => a.visibleText.includes('14 dni'))!;
  assert.ok(pay?.stableId);

  const created = await hub.createLawyerInstruction(docId, {
    instruction: 'Skomentuj termin płatności.',
    anchor: { stableIds: [pay.stableId!], quote: '14 dni' },
  });
  const commentRes = (await hub.executeMcpTool('propose_comment', {
    docId,
    anchorId: pay.stableId!,
    quote: '14 dni',
    body: 'Warto doprecyzować termin w dniach roboczych.',
    category: 'suggestion',
    instructionIds: [created.task.id],
  })) as ApplyResult & { commentId?: string };
  assert.equal(commentRes.status, 'applied');
  assert.equal((await inspect()).lawyerInstructions?.find((x) => x.id === created.task.id)?.status, 'proposed');
  await hub.close();

  // Reopen in a fresh Hub instance (no internal comments in doc): linked comment identity must survive!
  const hub2 = new LexDocxHubService(dir, 'r.pr. Jan Testowy', { enableDiskWatch: false });
  t.after(() => hub2.close());
  const reopened = (await hub2.executeMcpTool('open_document', { filePath: fixtureName })) as { docId: string };
  const afterRestart = (await hub2.executeMcpTool('inspect_document', { docId: reopened.docId })) as InspectWithTasks;
  assert.equal(afterRestart.lawyerInstructions?.find((x) => x.id === created.task.id)?.status, 'proposed');
});
