/**
 * D18: additive 9th MCP tool `propose_batch` — all-or-nothing validation, v1 conflict rules,
 * single folio batch commit + single writeVerifiedCopy, attribution parity with single proposals,
 * caret/unsaved window flush gate, foreign-author protection, commit-time guard rollback,
 * individual accept/reject, and MCP stdio end-to-end registration.
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { LexDocxHubService } from './hub-service';
import { paraIdsByAnchor } from './editor-sync';
import type { EngineSession } from '../core/engine-session';
import type { DocumentSnapshot, ProposeBatchResult, ValidatedBatchStep } from '../core/types';
import { collectForeignElements, describeForeignInvariantViolation, readForeignPackageParts } from '../core/foreign-invariant';
import { generateSampleDocxBytes } from '../core/sample-contracts';
import { createServer } from '../../server';
import { writeHubDescriptor } from './discovery';

const FIXTURES = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../tests/fixtures/edytor');
const STDIO_ENTRY = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../mcp/stdio-server.ts');

async function setupFixtureHub(
  t: TestContext,
  fixtureName: 'umowa-lo.docx' | 'recenzja-lo.docx' | 'a1-lo.docx' = 'umowa-lo.docx',
) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-d18-'));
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
  };
  await hub.saveWorkingCopy(opened.docId);
  const workingPath = path.join(dir, fixtureName.replace(/\.docx$/, '.asystent.docx'));
  const sessionPath = path.join(dir, fixtureName.replace(/\.docx$/, '.asystent.session.json'));
  const inspect = () =>
    hub.executeMcpTool('inspect_document', { docId: opened.docId }) as Promise<DocumentSnapshot>;
  return { dir, hub, docId: opened.docId, workingPath, sessionPath, inspect };
}

test('D18 happy path: mixed edit + insert + comment + reply matches single proposals, docRevision +1, per-step verificationDisplay', async (t) => {
  const batchEnv = await setupFixtureHub(t, 'umowa-lo.docx');
  const singleEnv = await setupFixtureHub(t, 'umowa-lo.docx');

  // Seed one comment thread in both environments so we can also test replyToCommentId in the same batch.
  const seedSnapB = await batchEnv.inspect();
  const seedSnapS = await singleEnv.inspect();
  const seedParaB = seedSnapB.anchors.find((a) => a.anchorId === 'p_002')!;
  const seedParaS = seedSnapS.anchors.find((a) => a.anchorId === 'p_002')!;
  const seedQuote = seedParaB.visibleText.slice(0, 12);

  const seedB = (await batchEnv.hub.executeMcpTool('propose_comment', {
    docId: batchEnv.docId,
    anchorId: seedParaB.stableId!,
    quote: seedQuote,
    body: 'Wątek bazowy do odpowiedzi.',
    category: 'question',
  })) as { status: string; commentId: string };
  const seedS = (await singleEnv.hub.executeMcpTool('propose_comment', {
    docId: singleEnv.docId,
    anchorId: seedParaS.stableId!,
    quote: seedQuote,
    body: 'Wątek bazowy do odpowiedzi.',
    category: 'question',
  })) as { status: string; commentId: string };
  assert.equal(seedB.status, 'applied');
  assert.equal(seedS.status, 'applied');

  const beforeB = await batchEnv.inspect();
  const beforeS = await singleEnv.inspect();

  const p3B = beforeB.anchors.find((a) => a.anchorId === 'p_003')!;
  const p4B = beforeB.anchors.find((a) => a.anchorId === 'p_004')!;
  const p5B = beforeB.anchors.find((a) => a.anchorId === 'p_005')!;
  const p6B = beforeB.anchors.find((a) => a.anchorId === 'p_006')!;

  const p3S = beforeS.anchors.find((a) => a.anchorId === 'p_003')!;
  const p4S = beforeS.anchors.find((a) => a.anchorId === 'p_004')!;
  const p5S = beforeS.anchors.find((a) => a.anchorId === 'p_005')!;
  const p6S = beforeS.anchors.find((a) => a.anchorId === 'p_006')!;

  const verificationInput = [
    {
      citation: { kind: 'act' as const, text: 'art. 471 k.c.' },
      checks: [{ check: 'in_force' as const, status: 'in_force' as const }],
      words: 'Zweryfikowano w ELI: art. 471 k.c. obowiązuje.',
    },
  ];

  // Run batch (mix of pid_ and p_ positional anchors: insert on p_003, edit on pid_ of p_004, comment on p_005, edit on p_006, reply to seed thread on p_002).
  const batchRes = (await batchEnv.hub.executeMcpTool('propose_batch', {
    docId: batchEnv.docId,
    expectedDocRevision: beforeB.docRevision,
    steps: [
      {
        stepId: 'ins_after_p3',
        tool: 'propose_insert_paragraph',
        args: {
          afterAnchorId: p3B.stableId!,
          text: 'Klauzula poufności dodana w partii zgodnie z art. 471 k.c.',
          reason: 'Dodano klauzulę poufności.',
          legalBasis: ['art. 471 k.c.'],
          verifications: verificationInput,
        },
      },
      {
        stepId: 'edit_p4',
        tool: 'propose_edit',
        args: {
          anchorId: p4B.stableId!,
          oldText: '14 dni',
          newText: '21 dni',
          reason: 'Wydłużono termin wykonania na podstawie art. 353(1) k.c.',
          legalBasis: ['art. 353(1) k.c.'],
        },
      },
      {
        stepId: 'comment_p5',
        tool: 'propose_comment',
        args: {
          anchorId: p5B.anchorId,
          quote: 'dokumentacji powykonawczej',
          body: 'Doprecyzować format przekazania dokumentacji.',
          category: 'risk',
        },
      },
      {
        stepId: 'edit_p6',
        tool: 'propose_edit',
        args: {
          anchorId: p6B.anchorId,
          oldText: '7 dni',
          newText: '10 dni',
          reason: 'Urealniono termin usunięcia wad.',
        },
      },
      {
        stepId: 'reply_seed',
        tool: 'propose_comment',
        args: {
          anchorId: '',
          quote: '',
          body: 'Odpowiedź Asystenta w partii.',
          replyToCommentId: seedB.commentId,
          category: 'question',
        },
      },
    ],
  })) as ProposeBatchResult;

  assert.equal(batchRes.status, 'applied', batchRes.reason);
  assert.equal(batchRes.docRevision, beforeB.docRevision + 1, 'batch bumps docRevision by exactly +1');
  assert.equal(batchRes.steps.length, 5);
  for (const s of batchRes.steps) {
    assert.equal(s.status, 'applied');
    assert.ok(s.anchorId, `step ${s.stepId} has anchorId`);
    assert.ok(s.stableId?.startsWith('pid_'), `step ${s.stepId} has stableId`);
  }

  // Because ins_after_p3 inserted at p_004, edit_p4 shifted to p_005, comment_p5 to p_006, edit_p6 to p_007!
  assert.equal(batchRes.steps[0]!.anchorId, 'p_004');
  assert.equal(batchRes.steps[1]!.anchorId, 'p_005');
  assert.equal(batchRes.steps[1]!.stableId, p4B.stableId);
  assert.equal(batchRes.steps[2]!.anchorId, 'p_006');
  assert.equal(batchRes.steps[3]!.anchorId, 'p_007');
  assert.ok(batchRes.steps[0]!.changeId);
  assert.ok(batchRes.steps[1]!.changeId);
  assert.ok(batchRes.steps[2]!.commentId);
  assert.ok(batchRes.steps[3]!.changeId);
  assert.ok(batchRes.steps[4]!.commentId);

  // verificationDisplay mapped per step by executeMcpTool!
  assert.equal(batchRes.steps[0]!.needsVerification, false);
  assert.deepEqual(batchRes.steps[0]!.verificationDisplay, ['Zweryfikowano w ELI: art. 471 k.c. obowiązuje.']);
  assert.equal(batchRes.steps[1]!.needsVerification, true);
  assert.ok(Array.isArray(batchRes.steps[1]!.verificationDisplay) && batchRes.steps[1]!.verificationDisplay!.length > 0);

  // Now run the exact same 5 proposals singly on singleEnv (using stableIds so insert doesn't shift targets).
  const singleCalls = [
    singleEnv.hub.executeMcpTool('propose_insert_paragraph', {
      docId: singleEnv.docId,
      afterAnchorId: p3S.stableId!,
      text: 'Klauzula poufności dodana w partii zgodnie z art. 471 k.c.',
      reason: 'Dodano klauzulę poufności.',
      legalBasis: ['art. 471 k.c.'],
      verifications: verificationInput,
    }),
    singleEnv.hub.executeMcpTool('propose_edit', {
      docId: singleEnv.docId,
      anchorId: p4S.stableId!,
      oldText: '14 dni',
      newText: '21 dni',
      reason: 'Wydłużono termin wykonania na podstawie art. 353(1) k.c.',
      legalBasis: ['art. 353(1) k.c.'],
    }),
    singleEnv.hub.executeMcpTool('propose_comment', {
      docId: singleEnv.docId,
      anchorId: p5S.stableId!,
      quote: 'dokumentacji powykonawczej',
      body: 'Doprecyzować format przekazania dokumentacji.',
      category: 'risk',
    }),
    singleEnv.hub.executeMcpTool('propose_edit', {
      docId: singleEnv.docId,
      anchorId: p6S.stableId!,
      oldText: '7 dni',
      newText: '10 dni',
      reason: 'Urealniono termin usunięcia wad.',
    }),
    singleEnv.hub.executeMcpTool('propose_comment', {
      docId: singleEnv.docId,
      anchorId: '',
      quote: '',
      body: 'Odpowiedź Asystenta w partii.',
      replyToCommentId: seedS.commentId,
      category: 'question',
    }),
  ];
  for (const p of singleCalls) {
    const r = (await p) as { status: string; reason?: string };
    assert.equal(r.status, 'applied', r.reason);
  }

  const afterB = await batchEnv.inspect();
  const afterS = await singleEnv.inspect();
  assert.equal(afterS.docRevision, beforeS.docRevision + 5);

  // Visible texts identical across all anchors.
  assert.deepEqual(
    afterB.anchors.map((a) => [a.anchorId, a.visibleText]),
    afterS.anchors.map((a) => [a.anchorId, a.visibleText]),
  );

  // Tracked changes identical in kind, anchor, texts, reason, legalBasis, needsVerification.
  const normChanges = (snap: DocumentSnapshot) =>
    snap.trackedChanges
      .map((c) => ({
        anchorId: c.anchorId,
        kind: c.kind,
        oldText: c.oldText,
        newText: c.newText,
        reason: c.reason,
        legalBasis: c.legalBasis,
        needsVerification: c.needsVerification,
      }))
      .sort((a, b) => a.anchorId.localeCompare(b.anchorId) || a.newText.localeCompare(b.newText));
  assert.deepEqual(normChanges(afterB), normChanges(afterS));

  // Comments & replies identical.
  const normComments = (snap: DocumentSnapshot) =>
    snap.comments
      .map((c) => ({
        anchorId: c.anchorId,
        quote: c.quote,
        body: c.body,
        category: c.category,
        replies: c.replies.map((r) => ({ author: r.author, body: r.body })),
      }))
      .sort((a, b) => a.anchorId.localeCompare(b.anchorId) || a.body.localeCompare(b.body));
  assert.deepEqual(normComments(afterB), normComments(afterS));

  // session.json changeReasons populated for all 3 change-producing steps.
  const sessionJsonB = JSON.parse(fs.readFileSync(batchEnv.sessionPath, 'utf8')) as {
    changeReasons: Record<string, { reason: string; needsVerification: boolean }>;
    commentMeta: Record<string, { category: string }>;
  };
  assert.equal(Object.keys(sessionJsonB.changeReasons).length, 3);
  assert.equal(sessionJsonB.changeReasons[batchRes.steps[0]!.changeId!]?.reason, 'Dodano klauzulę poufności.');
  assert.equal(sessionJsonB.changeReasons[batchRes.steps[0]!.changeId!]?.needsVerification, false);
  assert.equal(sessionJsonB.changeReasons[batchRes.steps[1]!.changeId!]?.reason, 'Wydłużono termin wykonania na podstawie art. 353(1) k.c.');
  assert.equal(sessionJsonB.changeReasons[batchRes.steps[1]!.changeId!]?.needsVerification, true);
  assert.equal(sessionJsonB.changeReasons[batchRes.steps[3]!.changeId!]?.reason, 'Urealniono termin usunięcia wad.');

  // Activity log: one entry per step, same tool names & summaries as N single calls, no propose_batch clutter.
  const logsB = batchEnv.hub.getSessionLogs(batchEnv.docId).slice(0, 5);
  const logsS = singleEnv.hub.getSessionLogs(singleEnv.docId).slice(0, 5);
  assert.equal(logsB.some((e) => e.tool === 'propose_batch'), false, 'applied batch writes no extra propose_batch log entry');
  assert.deepEqual(
    logsB.map((e) => [e.tool, e.status, e.anchorId, e.summary]),
    logsS.map((e) => [e.tool, e.status, e.anchorId, e.summary]),
  );

  // Individual accept/reject works on each change produced by the batch.
  const accept1 = await batchEnv.hub.resolveChange(batchEnv.docId, batchRes.steps[1]!.changeId!, 'accept');
  assert.equal(accept1.result.status, 'applied', accept1.result.reason);
  const rejectIns = await batchEnv.hub.resolveChange(batchEnv.docId, batchRes.steps[0]!.changeId!, 'reject');
  assert.equal(rejectIns.result.status, 'applied', rejectIns.result.reason);
  const rejectEdit6 = await batchEnv.hub.resolveChange(batchEnv.docId, batchRes.steps[3]!.changeId!, 'reject');
  assert.equal(rejectEdit6.result.status, 'applied', rejectEdit6.result.reason);
  const finalSnap = await batchEnv.inspect();
  // Inserted paragraph was rejected and removed; edit_p6 was rejected back to '7 dni'; edit_p4 stays approved as '21 dni'.
  assert.equal(finalSnap.anchors.some((a) => a.visibleText.includes('Klauzula poufności dodana w partii')), false);
  assert.ok(finalSnap.anchors.find((a) => a.stableId === p4B.stableId)!.visibleText.includes('21 dni'));
  assert.ok(finalSnap.anchors.find((a) => a.stableId === p6B.stableId)!.visibleText.includes('7 dni'));
});

test('D18 all-or-nothing: invalid steps collect ALL errors and apply nothing', async (t) => {
  const { hub, docId, workingPath, inspect } = await setupFixtureHub(t, 'umowa-lo.docx');
  const beforeSnap = await inspect();
  const beforeBytes = fs.readFileSync(workingPath);

  const res = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      {
        stepId: 's1',
        tool: 'propose_edit',
        args: { anchorId: 'p_004', oldText: '14 dni', newText: '21 dni', reason: 'Poprawny krok.' },
      },
      {
        stepId: 's2',
        tool: 'propose_edit',
        args: { anchorId: 'p_005', oldText: 'NIEISTNIEJĄCY_FRAGMENT', newText: 'X', reason: 'Błędny cytat.' },
      },
      {
        stepId: 's3',
        tool: 'propose_comment',
        args: { anchorId: 'p_006', quote: 'NIE_MA_CYTATU', body: 'Komentarz.', category: 'risk' },
      },
      {
        stepId: 's4',
        tool: 'propose_edit',
        args: { anchorId: 'p_003', oldText: 'Wykonawca', newText: 'Zleceniobiorca', reason: 'Próba podszycia.', author: 'Prawnik' },
      },
    ],
  })) as ProposeBatchResult;

  assert.equal(res.status, 'rejected');
  assert.equal(res.docRevision, beforeSnap.docRevision);
  assert.match(res.reason ?? '', /3 kroki nie przeszły walidacji/);
  assert.match(res.reason ?? '', /„s2”.*„s3”.*„s4”/);
  assert.equal(res.steps.length, 4);
  assert.equal(res.steps[0]!.status, 'not_applied');
  assert.equal(res.steps[1]!.status, 'rejected');
  assert.match(res.steps[1]!.reason ?? '', /oldText nie występuje/);
  assert.equal(res.steps[2]!.status, 'rejected');
  assert.match(res.steps[2]!.reason ?? '', /cytat .* nie występuje/);
  assert.equal(res.steps[3]!.status, 'rejected');
  assert.match(res.steps[3]!.reason ?? '', /pole author/);

  assert.equal(fs.readFileSync(workingPath).equals(beforeBytes), true, 'working copy bytes unchanged');
  const afterSnap = await inspect();
  assert.equal(afterSnap.docRevision, beforeSnap.docRevision);
  assert.equal(afterSnap.trackedChanges.length, beforeSnap.trackedChanges.length);
  assert.equal(afterSnap.comments.length, beforeSnap.comments.length);
});

test('D18 single-step validator failure uses house-style top-level refusal naming the step', async (t) => {
  const { hub, docId, inspect } = await setupFixtureHub(t, 'umowa-lo.docx');
  const beforeSnap = await inspect();
  const res = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      {
        stepId: 's1',
        tool: 'propose_edit',
        args: { anchorId: 'p_004', oldText: '14 dni', newText: '21 dni', reason: 'OK.' },
      },
      {
        stepId: 's2',
        tool: 'propose_edit',
        args: { anchorId: 'p_005', oldText: 'BRAK', newText: 'X', reason: 'Błąd.' },
      },
    ],
  })) as ProposeBatchResult;

  assert.equal(res.status, 'rejected');
  assert.equal(res.docRevision, beforeSnap.docRevision);
  assert.match(res.reason ?? '', /^nie zastosowano: krok „s2” — /);
  assert.match(res.reason ?? '', /sprawdzono kroki 1–2 przed zapisem/);
  assert.match(res.reason ?? '', /Dokument się nie zmienił\.$/);
  assert.equal(res.steps[0]!.status, 'not_applied');
  assert.equal(res.steps[1]!.status, 'rejected');
});

test('D18 conflict rules v1: same paragraph, edit+comment, edit+insert, same insert slot, same thread reply, duplicate stepId, ref to inserted para, >50 steps', async (t) => {
  const { hub, docId, inspect } = await setupFixtureHub(t, 'umowa-lo.docx');
  const snap = await inspect();
  const p4 = snap.anchors.find((a) => a.anchorId === 'p_004')!;
  const p5 = snap.anchors.find((a) => a.anchorId === 'p_005')!;
  const p6 = snap.anchors.find((a) => a.anchorId === 'p_006')!;

  // 1. Two edits on same paragraph (one by pid_, one by p_) -> conflict naming stableId
  const samePara = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_edit', args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 's2', tool: 'propose_edit', args: { anchorId: p5.stableId!, oldText: 'dokumentacji', newText: 'dokumentów', reason: 'OK' } },
      { stepId: 's3', tool: 'propose_edit', args: { anchorId: p4.anchorId, oldText: 'wykonania', newText: 'realizacji', reason: 'E2' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(samePara.status, 'rejected');
  assert.match(samePara.reason ?? '', new RegExp(`kroki „s1” i „s3” dotyczą tego samego akapitu ${p4.stableId}`));
  assert.equal(samePara.steps[0]!.status, 'rejected');
  assert.equal(samePara.steps[1]!.status, 'not_applied');
  assert.equal(samePara.steps[2]!.status, 'rejected');

  // 2. Edit + comment on same paragraph
  const editPlusComment = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 'e1', tool: 'propose_edit', args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 'c1', tool: 'propose_comment', args: { anchorId: p4.stableId!, quote: '14 dni', body: 'Uwaga.', category: 'risk' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(editPlusComment.status, 'rejected');
  assert.match(editPlusComment.reason ?? '', /kroki „e1” i „c1” dotyczą tego samego akapitu/);

  // 3. Edit + insert-after on same paragraph
  const editPlusInsert = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 'e1', tool: 'propose_edit', args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 'i1', tool: 'propose_insert_paragraph', args: { afterAnchorId: p4.stableId!, text: 'Nowy ustęp.', reason: 'I1' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(editPlusInsert.status, 'rejected');
  assert.match(editPlusInsert.reason ?? '', /kroki „e1” i „i1” dotyczą tego samego akapitu/);

  // 4. Two inserts after the same paragraph
  const twoInserts = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 'i1', tool: 'propose_insert_paragraph', args: { afterAnchorId: p4.stableId!, text: 'Akapit A.', reason: 'I1' } },
      { stepId: 'i2', tool: 'propose_insert_paragraph', args: { afterAnchorId: p4.anchorId, text: 'Akapit B.', reason: 'I2' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(twoInserts.status, 'rejected');
  assert.match(twoInserts.reason ?? '', /kroki „i1” i „i2” dotyczą tego samego akapitu/);

  // 5. Duplicate stepId
  const dupStepId = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 'dup', tool: 'propose_edit', args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 'dup', tool: 'propose_edit', args: { anchorId: p5.stableId!, oldText: 'dokumentacji', newText: 'dokumentów', reason: 'E2' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(dupStepId.status, 'rejected');
  assert.match(dupStepId.reason ?? '', /powtórzony identyfikator kroku „dup”/);

  // 6. Reference to paragraph inserted earlier in the same batch (3 forms: stepId, out-of-range p_NNN, shifted p_NNN with inserted text)
  const lastBodyNum = Math.max(
    ...snap.anchors.map((a) => (/^p_(\d+)$/.exec(a.anchorId) ? Number(a.anchorId.slice(2)) : 0)),
  );
  const nextP = `p_${String(lastBodyNum + 1).padStart(3, '0')}`;
  const refByStepId = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_insert_paragraph', args: { afterAnchorId: p4.stableId!, text: 'Nowa klauzula karna.', reason: 'I1' } },
      { stepId: 's4', tool: 'propose_edit', args: { anchorId: 's1', oldText: 'karna', newText: 'umowna', reason: 'E' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(refByStepId.status, 'rejected');
  assert.equal(
    refByStepId.reason,
    'nie zastosowano: krok „s4” odwołuje się do akapitu dodanego w tej samej partii (sprawdzono kotwice względem dokumentu przed partią); wyślij to w osobnym wywołaniu, używając zwróconego stableId.',
  );

  const refByNewP = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_insert_paragraph', args: { afterAnchorId: p6.stableId!, text: 'Nowy końcowy akapit.', reason: 'I1' } },
      { stepId: 's2', tool: 'propose_comment', args: { anchorId: nextP, quote: 'końcowy', body: 'Uwaga.', category: 'risk' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(refByNewP.status, 'rejected');
  assert.match(refByNewP.reason ?? '', /krok „s2” odwołuje się do akapitu dodanego w tej samej partii/);

  const refByShiftedText = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_insert_paragraph', args: { afterAnchorId: p4.anchorId, text: 'Unikalny tekst nowo wstawiony.', reason: 'I1' } },
      { stepId: 's2', tool: 'propose_edit', args: { anchorId: 'p_005', oldText: 'Unikalny tekst', newText: 'Inny tekst', reason: 'E' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(refByShiftedText.status, 'rejected');
  assert.match(refByShiftedText.reason ?? '', /krok „s2” odwołuje się do akapitu dodanego w tej samej partii/);

  // 7. >50 steps (73 steps) -> exact house-style Polish refusal
  const manySteps = Array.from({ length: 73 }, (_, i) => ({
    stepId: `s${i + 1}`,
    tool: 'propose_edit',
    args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '21 dni', reason: 'Test' },
  }));
  const overLimit = (await hub.executeMcpTool('propose_batch', { docId, steps: manySteps })) as ProposeBatchResult;
  assert.equal(overLimit.status, 'rejected');
  assert.equal(
    overLimit.reason,
    'nie zastosowano: partia ma 73 kroki, a limit wynosi 50 (sprawdzono liczbę elementów steps); podziel ją na kilka wywołań. Dokument się nie zmienił.',
  );

  // 8. Two replies to the same comment thread
  const seedComment = (await hub.executeMcpTool('propose_comment', {
    docId,
    anchorId: p4.stableId!,
    quote: '14 dni',
    body: 'Wątek bazowy.',
    category: 'question',
  })) as { status: string; commentId: string };
  assert.equal(seedComment.status, 'applied');
  const twoReplies = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 'r1', tool: 'propose_comment', args: { anchorId: '', quote: '', body: 'Odp 1.', replyToCommentId: seedComment.commentId } },
      { stepId: 'r2', tool: 'propose_comment', args: { anchorId: '', quote: '', body: 'Odp 2.', replyToCommentId: seedComment.commentId } },
    ],
  })) as ProposeBatchResult;
  assert.equal(twoReplies.status, 'rejected');
  assert.match(twoReplies.reason ?? '', /kroki „r1” i „r2” dotyczą tego samego wątku komentarza/);

  // 9. Top-level author refused
  const topAuthor = (await hub.executeMcpTool('propose_batch', {
    docId,
    author: 'Prawnik',
    steps: [{ stepId: 's1', tool: 'propose_edit', args: { anchorId: p5.stableId!, oldText: 'dokumentacji', newText: 'dokumentów', reason: 'E' } }],
  })) as { status: string; reason: string };
  assert.equal(topAuthor.status, 'rejected');
  assert.match(topAuthor.reason, /pole author/);
});

test('D18 expectedDocRevision mismatch refuses whole batch without mutation', async (t) => {
  const { hub, docId, workingPath, inspect } = await setupFixtureHub(t, 'umowa-lo.docx');
  const snap = await inspect();
  const beforeBytes = fs.readFileSync(workingPath);

  const stale = (await hub.executeMcpTool('propose_batch', {
    docId,
    expectedDocRevision: snap.docRevision + 99,
    steps: [
      { stepId: 's1', tool: 'propose_edit', args: { anchorId: 'p_004', oldText: '14 dni', newText: '21 dni', reason: 'Test' } },
    ],
  })) as ProposeBatchResult;

  assert.equal(stale.status, 'rejected');
  assert.equal(stale.docRevision, snap.docRevision);
  assert.match(stale.reason ?? '', /propozycja dotyczy wersji/);
  assert.equal(stale.steps[0]!.status, 'not_applied');
  assert.equal(fs.readFileSync(workingPath).equals(beforeBytes), true);
});

test('D18 window flush gate runs ONCE per batch and refuses caret/unsaved target naming the paragraph', async (t) => {
  const { hub, docId, workingPath, inspect } = await setupFixtureHub(t, 'umowa-lo.docx');
  const snap = await inspect();
  const p4 = snap.anchors.find((a) => a.anchorId === 'p_004')!;
  const p5 = snap.anchors.find((a) => a.anchorId === 'p_005')!;
  const p6 = snap.anchors.find((a) => a.anchorId === 'p_006')!;
  const session = (hub as unknown as { sessions: Map<string, EngineSession> }).sessions.get(docId)!;
  const paraIds = await paraIdsByAnchor(session.lastGoodBytes);

  let flushCalls = 0;
  hub.setEditorFlushGate(async () => {
    flushCalls += 1;
    return { pendingParaIds: [], caretParaIds: [paraIds[p5.anchorId]!], flushId: 'fl_1' };
  });

  const beforeBytes = fs.readFileSync(workingPath);
  const caretRefused = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_edit', args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 's2', tool: 'propose_edit', args: { anchorId: p5.stableId!, oldText: 'dokumentacji', newText: 'dokumentów', reason: 'E2' } },
    ],
  })) as ProposeBatchResult;

  assert.equal(flushCalls, 1, 'window flush gate called exactly once for the whole batch');
  assert.equal(caretRefused.status, 'rejected');
  assert.match(caretRefused.reason ?? '', /prawnik ma kursor w akapicie p_005/);
  assert.equal(caretRefused.steps[0]!.status, 'not_applied');
  assert.equal(caretRefused.steps[1]!.status, 'rejected');
  assert.equal(fs.readFileSync(workingPath).equals(beforeBytes), true);

  // Unsaved edits in p_005 also refuse and name p_005.
  hub.setEditorFlushGate(async () => {
    flushCalls += 1;
    return { pendingParaIds: [paraIds[p5.anchorId]!], caretParaIds: [], flushId: 'fl_2' };
  });
  const pendingRefused = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_edit', args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 's2', tool: 'propose_edit', args: { anchorId: p5.stableId!, oldText: 'dokumentacji', newText: 'dokumentów', reason: 'E2' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(flushCalls, 2);
  assert.equal(pendingRefused.status, 'rejected');
  assert.match(pendingRefused.reason ?? '', /niezapisane poprawki w akapicie p_005/);
  assert.equal(pendingRefused.steps[1]!.status, 'rejected');

  // Caret in an UNRELATED paragraph (p_006) allows batch on p_004 + p_005!
  hub.setEditorFlushGate(async () => {
    flushCalls += 1;
    return { pendingParaIds: [], caretParaIds: [paraIds[p6.anchorId]!], flushId: 'fl_3' };
  });
  const allowed = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_edit', args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 's2', tool: 'propose_edit', args: { anchorId: p5.stableId!, oldText: 'dokumentacji', newText: 'dokumentów', reason: 'E2' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(flushCalls, 3);
  assert.equal(allowed.status, 'applied', allowed.reason);
});

test('D18 foreign-author protection: step touching another author change refuses entire batch', async (t) => {
  const { hub, docId, workingPath, inspect } = await setupFixtureHub(t, 'recenzja-lo.docx');
  const beforeSnap = await inspect();
  const beforeBytes = fs.readFileSync(workingPath);

  const foreign = beforeSnap.trackedChanges.find((c) => c.author === 'Jan Kowalski' && c.newText.trim().length > 0)!;
  assert.ok(foreign, 'fixture has foreign tracked change');
  const cleanPara = beforeSnap.anchors.find(
    (a) => a.anchorId !== foreign.anchorId && !a.hasTrackedChanges && a.kind === 'paragraph' && /\p{L}{5,}/u.test(a.visibleText),
  )!;
  const cleanWord = /\p{L}{5,}/u.exec(cleanPara.visibleText)![0];

  const res = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      {
        stepId: 'clean_ok',
        tool: 'propose_edit',
        args: { anchorId: cleanPara.stableId!, oldText: cleanWord, occurrence: 1, newText: 'ZMIANA', reason: 'OK.' },
      },
      {
        stepId: 'touches_foreign',
        tool: 'propose_edit',
        args: { anchorId: foreign.anchorId, oldText: foreign.newText.trim(), occurrence: 1, newText: 'NADPISANE', reason: 'Niedozwolone.' },
      },
    ],
  })) as ProposeBatchResult;

  assert.equal(res.status, 'rejected');
  assert.equal(res.docRevision, beforeSnap.docRevision);
  assert.equal(res.steps[0]!.status, 'not_applied');
  assert.equal(res.steps[1]!.status, 'rejected');
  assert.match(res.steps[1]!.reason ?? '', /innego autora|Jan Kowalski/);
  assert.equal(fs.readFileSync(workingPath).equals(beforeBytes), true, 'working copy untouched');
});

test('D18 guard refusal at commit rolls back cleanly with zero partial result', async (t) => {
  const { hub, docId, workingPath, inspect } = await setupFixtureHub(t, 'umowa-lo.docx');
  const beforeSnap = await inspect();
  const beforeBytes = fs.readFileSync(workingPath);

  // Inject a one-shot save mutant on folio's reviewer so scope-guard refuses at commit.
  type Reviewer = { save: (options: { repack: 'allow' | 'refuse' }) => Promise<{ type: string; buffer: ArrayBuffer }> };
  const session = (hub as unknown as { sessions: Map<string, EngineSession & { reviewer: Reviewer }> }).sessions.get(docId)!;
  const origSave = session.reviewer.save.bind(session.reviewer);
  let mutated = false;
  session.reviewer.save = async (options) => {
    const result = await origSave(options);
    if (!mutated && result.type !== 'repackRefused') {
      mutated = true;
      const zip = await JSZip.loadAsync(result.buffer);
      const xml = await zip.file('word/document.xml')!.async('string');
      zip.file('word/document.xml', xml.replace('UMOWA O ŚWIADCZENIE', 'UMOWA O DZIEŁO'));
      const bytes = await zip.generateAsync({ type: 'uint8array' });
      return { ...result, buffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer };
    }
    return result;
  };

  const refused = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_edit', args: { anchorId: 'p_004', oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 's2', tool: 'propose_edit', args: { anchorId: 'p_006', oldText: '7 dni', newText: '10 dni', reason: 'E2' } },
    ],
  })) as ProposeBatchResult;

  assert.equal(refused.status, 'rejected');
  assert.equal(refused.docRevision, beforeSnap.docRevision);
  assert.match(refused.reason ?? '', /spoza zakresu operacji/);
  assert.equal(fs.readFileSync(workingPath).equals(beforeBytes), true, 'disk working copy unchanged after guard rollback');

  const afterRefusal = await inspect();
  assert.equal(afterRefusal.docRevision, beforeSnap.docRevision);
  assert.deepEqual(afterRefusal.anchors.map((a) => a.visibleText), beforeSnap.anchors.map((a) => a.visibleText));

  // Subsequent valid batch succeeds cleanly on the rolled-back session.
  const next = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 's1', tool: 'propose_edit', args: { anchorId: 'p_004', oldText: '14 dni', newText: '21 dni', reason: 'E1' } },
      { stepId: 's2', tool: 'propose_edit', args: { anchorId: 'p_006', oldText: '7 dni', newText: '10 dni', reason: 'E2' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(next.status, 'applied', next.reason);
  assert.equal(next.docRevision, beforeSnap.docRevision + 1);
});

test('D18 story anchor, table insert slot conflict, and draft mode mixed batch', async (t) => {
  const { hub, docId, inspect } = await setupFixtureHub(t, 'umowa-lo.docx');
  const snap = await inspect();

  // 1. Two inserts after the same table (tbl_0) refused if table exists in fixture.
  const hasTable = snap.anchors.some((a) => a.tableId === 'tbl_0');
  if (hasTable) {
    const tblConflict = (await hub.executeMcpTool('propose_batch', {
      docId,
      steps: [
        { stepId: 't1', tool: 'propose_insert_paragraph', args: { afterAnchorId: 'tbl_0', text: 'Po tabeli 1.', reason: 'R1' } },
        { stepId: 't2', tool: 'propose_insert_paragraph', args: { afterAnchorId: 'tbl_0', text: 'Po tabeli 2.', reason: 'R2' } },
      ],
    })) as ProposeBatchResult;
    assert.equal(tblConflict.status, 'rejected');
    assert.match(tblConflict.reason ?? '', /kroki „t1” i „t2” wstawiają akapit w to samo miejsce po tbl_0/);
  }

  // 2. Story anchor in a batch step is refused without applying any step.
  const story = snap.storyAnchors?.[0];
  if (story) {
    const storyRes = (await hub.executeMcpTool('propose_batch', {
      docId,
      steps: [
        { stepId: 's1', tool: 'propose_edit', args: { anchorId: 'p_004', oldText: '14 dni', newText: '21 dni', reason: 'OK' } },
        { stepId: 's2', tool: 'propose_edit', args: { anchorId: story.anchorId, oldText: story.visibleText.slice(0, 4) || 'a', newText: 'X', reason: 'Nagłówek' } },
      ],
    })) as ProposeBatchResult;
    assert.equal(storyRes.status, 'rejected');
    assert.equal(storyRes.steps[0]!.status, 'not_applied');
    assert.equal(storyRes.steps[1]!.status, 'rejected');
  }

  // 3. Draft mode mixed batch (edit + insert + comment) succeeds and bumps docRevision by +1.
  await hub.setWorkMode(docId, 'draft');
  const beforeDraft = await inspect();
  const p4 = beforeDraft.anchors.find((a) => a.anchorId === 'p_004')!;
  const p5 = beforeDraft.anchors.find((a) => a.anchorId === 'p_005')!;
  const p6 = beforeDraft.anchors.find((a) => a.anchorId === 'p_006')!;
  const draftBatch = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      { stepId: 'd_edit', tool: 'propose_edit', args: { anchorId: p4.stableId!, oldText: '14 dni', newText: '28 dni', reason: 'Draft edit' } },
      { stepId: 'd_ins', tool: 'propose_insert_paragraph', args: { afterAnchorId: p5.stableId!, text: 'Nowy akapit w trybie draft.', reason: 'Draft insert' } },
      { stepId: 'd_com', tool: 'propose_comment', args: { anchorId: p6.stableId!, quote: '7 dni', body: 'Komentarz w draft.', category: 'question' } },
    ],
  })) as ProposeBatchResult;
  assert.equal(draftBatch.status, 'applied', draftBatch.reason);
  assert.equal(draftBatch.docRevision, beforeDraft.docRevision + 1);
  const afterDraft = await inspect();
  assert.ok(afterDraft.anchors.find((a) => a.stableId === p4.stableId)!.visibleText.includes('28 dni'));
  assert.ok(afterDraft.anchors.some((a) => a.visibleText.includes('Nowy akapit w trybie draft.')));
  assert.ok(afterDraft.comments.some((c) => c.body === 'Komentarz w draft.'));
});

test('D18 MCP stdio end-to-end: propose_batch works over stdio and sets isError on rejection', async (t) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-d18-stdio-ws-'));
  const stateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-d18-stdio-st-'));
  const token = 'a'.repeat(64);
  const { server, close } = await createServer({ workspace, token, port: 0, serveUi: false, author: 'r.pr. Jan Testowy' });
  t.after(async () => {
    await close();
    fs.rmSync(workspace, { recursive: true, force: true });
    fs.rmSync(stateDir, { recursive: true, force: true });
  });
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  writeHubDescriptor(
    { port: address.port, token, pid: process.pid, workspace, author: 'r.pr. Jan Testowy', startedAt: new Date().toISOString() },
    stateDir,
  );
  const [sample] = await generateSampleDocxBytes();
  const sampleName = 'Umowa_batch_stdio.docx';
  fs.writeFileSync(path.join(workspace, sampleName), sample.bytes);

  const transport = new StdioClientTransport({
    command: process.execPath,
    args: ['--import', import.meta.resolve('tsx'), STDIO_ENTRY],
    cwd: workspace,
    env: { ...(process.env as Record<string, string>), LEX_HUB_STATE_DIR: stateDir },
    stderr: 'pipe',
  });
  const client = new Client({ name: 'd18-test', version: '1' });
  await client.connect(transport);
  t.after(() => client.close());

  const openRes = await client.callTool({ name: 'open_document', arguments: { filePath: sampleName } });
  const opened = JSON.parse((openRes.content as Array<{ text: string }>)[0]!.text) as { docId: string; docRevision: number };
  const inspectRes = await client.callTool({ name: 'inspect_document', arguments: { docId: opened.docId } });
  const snap = JSON.parse((inspectRes.content as Array<{ text: string }>)[0]!.text) as DocumentSnapshot;
  const cleanParas = snap.anchors.filter(
    (a) => a.kind === 'paragraph' && !a.hasTrackedChanges && a.stableId && /\p{L}{6,}/u.test(a.visibleText),
  );
  assert.ok(cleanParas.length >= 2);
  const pA = cleanParas[0]!;
  const pB = cleanParas[1]!;
  const wA = /\p{L}{6,}/u.exec(pA.visibleText)![0];
  const wB = /\p{L}{6,}/u.exec(pB.visibleText)![0];

  const okResp = await client.callTool({
    name: 'propose_batch',
    arguments: {
      docId: opened.docId,
      expectedDocRevision: opened.docRevision,
      steps: [
        {
          stepId: 'eA',
          tool: 'propose_edit',
          args: {
            anchorId: pA.stableId!,
            oldText: wA,
            occurrence: 1,
            newText: 'ZMIANA_A',
            reason: 'Test stdio art. 471 k.c.',
            verifications: [
              {
                citation: { kind: 'act', text: 'art. 471 k.c.' },
                checks: [{ check: 'in_force', status: 'in_force' }],
                words: 'Potwierdzono w ELI.',
              },
            ],
          },
        },
        {
          stepId: 'cB',
          tool: 'propose_comment',
          args: { anchorId: pB.stableId!, quote: wB, body: 'Komentarz przez stdio.', category: 'drafting' },
        },
      ],
    },
  });
  assert.notEqual(okResp.isError, true);
  const okBody = JSON.parse((okResp.content as Array<{ text: string }>)[0]!.text) as ProposeBatchResult;
  assert.equal(okBody.status, 'applied');
  assert.equal(okBody.docRevision, opened.docRevision + 1);
  assert.deepEqual(okBody.steps[0]!.verificationDisplay, ['Potwierdzono w ELI.']);

  const rejResp = await client.callTool({
    name: 'propose_batch',
    arguments: {
      docId: opened.docId,
      steps: [
        { stepId: 's1', tool: 'propose_edit', args: { anchorId: pA.stableId!, oldText: 'BRAK_TEKSTU', newText: 'X', reason: 'Test' } },
      ],
    },
  });
  assert.equal(rejResp.isError, true);
  const rejBody = JSON.parse((rejResp.content as Array<{ text: string }>)[0]!.text) as ProposeBatchResult;
  assert.equal(rejBody.status, 'rejected');
  assert.equal(rejBody.steps[0]!.status, 'rejected');
});

test('D18 Major 1: draft-mode batch inserting before edited paragraph with foreign comment applies and matches single calls', async (t) => {
  const batchEnv = await setupFixtureHub(t, 'recenzja-lo.docx');
  const singleEnv = await setupFixtureHub(t, 'recenzja-lo.docx');

  await batchEnv.hub.setWorkMode(batchEnv.docId, 'draft');
  await singleEnv.hub.setWorkMode(singleEnv.docId, 'draft');

  const beforeB = await batchEnv.inspect();
  const beforeS = await singleEnv.inspect();

  // Verify recenzja-lo.docx has a foreign comment in p_002 (Recenzent Testowy).
  const foreignComment = beforeB.comments.find((c) => c.anchorId === 'p_002');
  assert.ok(foreignComment, 'recenzja-lo fixture has foreign comment in p_002');
  const p1B = beforeB.anchors.find((a) => a.anchorId === 'p_001')!;
  const p2B = beforeB.anchors.find((a) => a.anchorId === 'p_002')!;
  const p1S = beforeS.anchors.find((a) => a.anchorId === 'p_001')!;
  const p2S = beforeS.anchors.find((a) => a.anchorId === 'p_002')!;

  // Pick a plain trailing phrase at the end of p_002 (after the foreign comment range).
  const tailMatch = /\S+\s+\S+$/.exec(p2B.visibleText.trim());
  assert.ok(tailMatch, 'p_002 has trailing text');
  const oldTail = tailMatch[0];
  const newTail = `${oldTail} (uzupełnienie)`;

  const batchRes = (await batchEnv.hub.executeMcpTool('propose_batch', {
    docId: batchEnv.docId,
    steps: [
      {
        stepId: 'ins_after_p1',
        tool: 'propose_insert_paragraph',
        args: { afterAnchorId: p1B.stableId!, text: 'Wstawiony akapit przed p_002.', reason: 'Wstawka draft.' },
      },
      {
        stepId: 'edit_p2_tail',
        tool: 'propose_edit',
        args: { anchorId: p2B.stableId!, oldText: oldTail, occurrence: 1, newText: newTail, reason: 'Edycja końca p_002.' },
      },
    ],
  })) as ProposeBatchResult;

  assert.equal(batchRes.status, 'applied', batchRes.reason);
  assert.equal(batchRes.docRevision, beforeB.docRevision + 1);
  assert.equal(batchRes.steps[0]!.anchorId, 'p_002');
  assert.equal(batchRes.steps[1]!.anchorId, 'p_003');
  assert.equal(batchRes.steps[1]!.stableId, p2B.stableId);

  // Compare against the exact same two single calls in draft mode.
  const s1 = (await singleEnv.hub.executeMcpTool('propose_insert_paragraph', {
    docId: singleEnv.docId,
    afterAnchorId: p1S.stableId!,
    text: 'Wstawiony akapit przed p_002.',
    reason: 'Wstawka draft.',
  })) as { status: string; reason?: string };
  assert.equal(s1.status, 'applied', s1.reason);
  const s2 = (await singleEnv.hub.executeMcpTool('propose_edit', {
    docId: singleEnv.docId,
    anchorId: p2S.stableId!,
    oldText: oldTail,
    occurrence: 1,
    newText: newTail,
    reason: 'Edycja końca p_002.',
  })) as { status: string; reason?: string };
  assert.equal(s2.status, 'applied', s2.reason);

  const afterB = await batchEnv.inspect();
  const afterS = await singleEnv.inspect();
  assert.deepEqual(
    afterB.anchors.map((a) => [a.anchorId, a.visibleText]),
    afterS.anchors.map((a) => [a.anchorId, a.visibleText]),
  );
  assert.deepEqual(
    afterB.comments.map((c) => [c.anchorId, c.author, c.body, c.quote]),
    afterS.comments.map((c) => [c.anchorId, c.author, c.body, c.quote]),
  );

  // Also verify markerCrossedByEdit iterates over OperationEdit.batch and respects afterAnchorId.
  const xmlBefore = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>
    <w:p w14:paraId="10000001"><w:r><w:t>Pierwszy.</w:t></w:r></w:p>
    <w:p w14:paraId="10000002"><w:r><w:t>abc</w:t></w:r><w:commentRangeStart w:id="1"/><w:r><w:t>def</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>
  </w:body>
</w:document>`;
  const xmlAfter = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>
    <w:p w14:paraId="10000001"><w:r><w:t>Pierwszy.</w:t></w:r></w:p>
    <w:p w14:paraId="20000001"><w:r><w:t>Nowy akapit.</w:t></w:r></w:p>
    <w:p w14:paraId="10000002"><w:commentRangeStart w:id="1"/><w:r><w:t>XY</w:t></w:r><w:r><w:t>def</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>
  </w:body>
</w:document>`;
  const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="Jan Obcy" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>Uwaga</w:t></w:r></w:p></w:comment>
</w:comments>`;
  const makeZip = async (docXml: string) => {
    const z = new JSZip();
    z.file('word/document.xml', docXml);
    z.file('word/comments.xml', commentsXml);
    return z.generateAsync({ type: 'uint8array' });
  };
  const [leftParts, rightParts] = await Promise.all([
    readForeignPackageParts(await makeZip(xmlBefore)),
    readForeignPackageParts(await makeZip(xmlAfter)),
  ]);
  const own = new Set(['Asystent', 'Prawnik']);
  const violation = describeForeignInvariantViolation(
    collectForeignElements(leftParts, own),
    collectForeignElements(rightParts, own),
    [],
    {
      canonical: true,
      edit: {
        anchorId: '',
        start: 0,
        end: 0,
        delta: 0,
        batch: [
          { anchorId: 'p_002', afterAnchorId: 'p_002', start: 0, end: 0, delta: 0, newParagraph: true },
          { anchorId: 'p_002', afterAnchorId: 'p_003', start: 0, end: 3, delta: -1 },
        ],
      },
    },
  );
  assert.ok(violation, 'crossed marker inside OperationEdit.batch is refused');
  assert.match(violation, /po drugiej stronie granicy komentarza innego autora \(Jan Obcy\) w miejscu p_002/);
});

test('D18 Major 2: whole-paragraph delete of last body paragraph conflicts with insert after previous paragraph (hub conflict + session safety nets)', async (t) => {
  const { hub, docId, workingPath, inspect } = await setupFixtureHub(t, 'a1-lo.docx');
  const beforeSnap = await inspect();
  const beforeBytes = fs.readFileSync(workingPath);

  const bodyParas = beforeSnap.anchors.filter((a) => /^p_\d+$/.test(a.anchorId));
  assert.ok(bodyParas.length >= 2, 'a1-lo has at least 2 body paragraphs');
  const prevPara = bodyParas[bodyParas.length - 2]!;
  const lastPara = bodyParas[bodyParas.length - 1]!;

  // (a) Hub-level conflict detection refuses insert after prevPara + delete all text of lastPara.
  const refused = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      {
        stepId: 'ins_prev',
        tool: 'propose_insert_paragraph',
        args: { afterAnchorId: prevPara.anchorId, text: 'Wstawka.', reason: 'Nowy akapit.' },
      },
      {
        stepId: 'del_last',
        tool: 'propose_edit',
        args: { anchorId: lastPara.anchorId, oldText: lastPara.visibleText, newText: '', reason: 'Usunięcie ostatniego akapitu.' },
      },
    ],
  })) as ProposeBatchResult;

  assert.equal(refused.status, 'rejected');
  assert.equal(refused.docRevision, beforeSnap.docRevision);
  assert.match(refused.reason ?? '', /kroki „ins_prev” i „del_last” dotyczą tego samego akapitu/);
  assert.equal(refused.steps[0]!.status, 'rejected');
  assert.equal(refused.steps[1]!.status, 'rejected');
  assert.equal(fs.readFileSync(workingPath).equals(beforeBytes), true, 'working copy untouched');

  // (b) Engine-level safety net: calling session.proposeBatch directly also refuses before mutating reviewer.
  const session = (hub as unknown as { sessions: Map<string, EngineSession> }).sessions.get(docId)!;
  const directSteps: ValidatedBatchStep[] = [
    {
      stepId: 'ins_prev',
      index: 0,
      tool: 'propose_insert_paragraph',
      command: {
        docId,
        afterAnchorId: prevPara.anchorId,
        text: 'Wstawka.',
        style: 'Normal',
        styleGiven: false,
        reason: 'Nowy akapit.',
        legalBasis: [],
        author: 'Asystent',
        needsVerification: false,
        detectedCitations: [],
        verifications: [],
      },
    },
    {
      stepId: 'del_last',
      index: 1,
      tool: 'propose_edit',
      command: {
        docId,
        anchorId: lastPara.anchorId,
        oldText: lastPara.visibleText,
        newText: '',
        matchStart: 0,
        matchEnd: lastPara.visibleText.length,
        reason: 'Usunięcie ostatniego akapitu.',
        legalBasis: [],
        author: 'Asystent',
        needsVerification: false,
        detectedCitations: [],
        verifications: [],
      },
    },
  ];
  const directRefused = await session.proposeBatch(directSteps);
  assert.equal(directRefused.status, 'rejected');
  assert.match(directRefused.reason, /kroki „ins_prev” i „del_last” dotyczą tego samego akapitu/);
  assert.equal(session.projection.docRevision, beforeSnap.docRevision);

  // (c) Safety net: an insert whose created block is missing after commit rolls back and never returns anchorId "".
  type ReviewerWithApply = {
    applyDocumentOperations: (...args: unknown[]) => { applied: Array<{ id: string }>; skipped: unknown[] };
  };
  const reviewer = (session as unknown as { reviewer: ReviewerWithApply }).reviewer;
  const origApply = reviewer.applyDocumentOperations.bind(reviewer);
  reviewer.applyDocumentOperations = () => ({ applied: [{ id: 'step_0' }], skipped: [] });
  try {
    const missingBlock = await session.proposeBatch([directSteps[0]!]);
    assert.equal(missingBlock.status, 'rejected');
    assert.match(missingBlock.reason, /nie utworzył oczekiwanego nowego akapitu dla kroku „ins_prev”/);
    assert.equal(session.projection.docRevision, beforeSnap.docRevision);
  } finally {
    reviewer.applyDocumentOperations = origApply;
  }

  const afterSafety = await inspect();
  assert.equal(afterSafety.docRevision, beforeSnap.docRevision);
  assert.deepEqual(
    afterSafety.anchors.map((a) => a.visibleText),
    beforeSnap.anchors.map((a) => a.visibleText),
  );
});

test('D18 Minor: two replies to different comment IDs of the same thread are grouped by thread root and refused', async (t) => {
  const { hub, docId, workingPath, inspect } = await setupFixtureHub(t, 'umowa-lo.docx');
  const snap0 = await inspect();
  const p4 = snap0.anchors.find((a) => a.anchorId === 'p_004')!;

  // Create root thread c_0 and one reply c_1 in that thread.
  const root = (await hub.executeMcpTool('propose_comment', {
    docId,
    anchorId: p4.stableId!,
    quote: '14 dni',
    body: 'Wątek główny.',
    category: 'question',
  })) as { status: string; commentId: string };
  assert.equal(root.status, 'applied');

  const firstReply = (await hub.executeMcpTool('propose_comment', {
    docId,
    anchorId: '',
    quote: '',
    body: 'Pierwsza odpowiedź.',
    replyToCommentId: root.commentId,
    category: 'question',
  })) as { status: string; commentId: string };
  assert.equal(firstReply.status, 'applied');
  assert.notEqual(firstReply.commentId, root.commentId);

  const beforeSnap = await inspect();
  const beforeBytes = fs.readFileSync(workingPath);

  // Batch replying to root.commentId AND to firstReply.commentId (different IDs in the same thread).
  const res = (await hub.executeMcpTool('propose_batch', {
    docId,
    steps: [
      {
        stepId: 'r_root',
        tool: 'propose_comment',
        args: { anchorId: '', quote: '', body: 'Odpowiedź do korzenia.', replyToCommentId: root.commentId },
      },
      {
        stepId: 'r_child',
        tool: 'propose_comment',
        args: { anchorId: '', quote: '', body: 'Odpowiedź do odpowiedzi.', replyToCommentId: firstReply.commentId },
      },
    ],
  })) as ProposeBatchResult;

  assert.equal(res.status, 'rejected');
  assert.equal(res.docRevision, beforeSnap.docRevision);
  assert.match(res.reason ?? '', new RegExp(`kroki „r_root” i „r_child” dotyczą tego samego wątku komentarza ${root.commentId}`));
  assert.equal(res.steps[0]!.status, 'rejected');
  assert.equal(res.steps[1]!.status, 'rejected');
  assert.equal(fs.readFileSync(workingPath).equals(beforeBytes), true);
});
