/**
 * Break-it round 1, item 1: the redline export (`X.klient.docx`) passes through the same server-side
 * "do sprawdzenia" gate as the clean export. The instruction says that both export buttons need the confirmation and
 * that it expires when the document changes; before this fix only the clean export checked it on the server.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { LexDocxHubService } from './hub-service';
import { exportOptionsWithConfirmation } from '../core/export-gate';

const LAWYER = 'r.pr. Testowa Prawniczka';

async function openWithFlaggedProposal(dir: string) {
  const hub = new LexDocxHubService(dir, LAWYER);
  await hub.ensureSampleContracts();
  const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
  const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { anchors: Array<{ anchorId: string; visibleText: string; hasTrackedChanges: boolean }> };
  const anchor = inspected.anchors.find((a) => !a.hasTrackedChanges && /\p{L}{6,}/u.test(a.visibleText) && a.visibleText.length > 30)!;
  const word = anchor.visibleText.match(/\p{L}{6,}/u)![0];
  const out = await hub.executeMcpTool('propose_edit', {
    docId: opened.docId, anchorId: anchor.anchorId, oldText: word, newText: 'KARAUMOWNAXYZ',
    reason: 'Zgodnie z art. 484 § 1 k.c.', legalBasis: ['art. 484 § 1 k.c.'],
  }) as { status: string; changeId?: string; reason?: string };
  assert.equal(out.status, 'applied', out.reason);
  return { hub, opened };
}

async function confirmation(hub: LexDocxHubService, docId: string) {
  const inspected = await hub.executeMcpTool('inspect_document', { docId }) as {
    docRevision: number;
    trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }>;
  };
  const flagged = inspected.trackedChanges.filter((change) => change.author === 'Asystent' && change.needsVerification);
  assert.ok(flagged.length > 0, 'the proposal carries an open verification flag');
  return {
    confirmFlaggedAcceptance: true as const,
    confirmedChangeIds: flagged.map((change) => change.changeId).sort(),
    confirmedDocRevision: inspected.docRevision,
    confirmedFingerprints: Object.fromEntries(flagged.map((change) => [change.changeId, change.fingerprint ?? ''])),
  };
}

test('break-it 1.1: redline export is refused while a "do sprawdzenia" change is unconfirmed', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi1-redline-'));
  try {
    const { hub, opened } = await openWithFlaggedProposal(dir);
    await assert.rejects(
      () => hub.exportForClient(opened.docId, 'redline', LAWYER),
      /zmiany oznaczone jako „do sprawdzenia”/,
    );
    await assert.rejects(
      () => hub.exportForClient(opened.docId, 'redline', LAWYER, { assistantComments: 'exclude' }),
      /zmiany oznaczone jako „do sprawdzenia”/,
    );
    assert.equal(fs.existsSync(path.join(dir, 'Umowa_wspolpracy_IT_2026.klient.docx')), false, 'no file was written');
    // the prepared trial export of the dialog (exportInfo) must not make the real export skip the gate
    await hub.getExportInfo(opened.docId);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', LAWYER), /do sprawdzenia/);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('break-it 1.1: redline export succeeds with a confirmation for exactly these changes and refuses it once the document changed', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi1-redline-ok-'));
  try {
    const { hub, opened } = await openWithFlaggedProposal(dir);
    const confirmed = await confirmation(hub, opened.docId);
    const redline = await hub.exportForClient(opened.docId, 'redline', LAWYER, { ...confirmed, assistantComments: 'exclude' });
    assert.equal(redline.leakAudit.passed, true);
    assert.ok(fs.existsSync(path.join(dir, redline.outputFileName)));

    // a stale revision is refused with the same Polish sentence as for the clean export
    const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { anchors: Array<{ anchorId: string; visibleText: string; hasTrackedChanges: boolean }> };
    const other = inspected.anchors.find((a) => !a.hasTrackedChanges && /\p{L}{6,}/u.test(a.visibleText) && a.visibleText.length > 30)!;
    const word = other.visibleText.match(/\p{L}{6,}/u)![0];
    const second = await hub.executeMcpTool('propose_edit', {
      docId: opened.docId, anchorId: other.anchorId, oldText: word, newText: 'INNAZMIANA', reason: 'Inna zmiana.', legalBasis: [],
    }) as { status: string };
    assert.equal(second.status, 'applied');
    await assert.rejects(
      () => hub.exportForClient(opened.docId, 'redline', LAWYER, { ...confirmed, overwrite: true }),
      /Dokument zmienił się po potwierdzeniu/,
    );
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('break-it 1.1: redline export without any flag is not asked for a confirmation, also from the prepared trial', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi1-redline-none-'));
  try {
    const hub = new LexDocxHubService(dir, LAWYER);
    await hub.ensureSampleContracts();
    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    // the sample carries one change "do sprawdzenia": reject it, so nothing is flagged any more
    const flagged = opened.snapshot.trackedChanges.find((change) => change.author === 'Asystent' && change.needsVerification)!;
    const rejected = await hub.resolveChange(opened.docId, flagged.changeId, 'reject');
    assert.equal(rejected.result.status, 'applied');
    await hub.getExportInfo(opened.docId); // prepares (and caches) the trial exports of the dialog
    const redline = await hub.exportForClient(opened.docId, 'redline', LAWYER);
    assert.equal(redline.leakAudit.passed, true);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('break-it 1.1: the export dialog sends the confirmation for the redline too', () => {
  const flagged = { changeIds: ['chg_1'], docRevision: 3, fingerprints: { chg_1: 'f1' } };
  assert.deepEqual(
    exportOptionsWithConfirmation({ mode: 'redline', includeAssistantComments: true, flagged, confirmation: flagged }),
    { assistantComments: 'include', confirmFlaggedAcceptance: true, confirmedChangeIds: ['chg_1'], confirmedDocRevision: 3, confirmedFingerprints: { chg_1: 'f1' } },
  );
  assert.deepEqual(
    exportOptionsWithConfirmation({ mode: 'redline', includeAssistantComments: false, includeThreadIds: ['c_1'], includeThreadFingerprints: { c_1: 'x' }, flagged, confirmation: flagged }),
    { includeAssistantCommentIds: ['c_1'], includeAssistantCommentFingerprints: { c_1: 'x' }, confirmFlaggedAcceptance: true, confirmedChangeIds: ['chg_1'], confirmedDocRevision: 3, confirmedFingerprints: { chg_1: 'f1' } },
  );
  // nothing flagged: the options stay as they were
  assert.deepEqual(
    exportOptionsWithConfirmation({ mode: 'redline', includeAssistantComments: false, flagged: { changeIds: [], docRevision: 3 }, confirmation: null }),
    { assistantComments: 'exclude' },
  );
});
