/**
 * QA P1-2: a window survives a hub restart on the same port.
 * - `/api/documents/active` carries `hubEpoch` at the top level, also with `active: null` (additive: `active` and
 *   `active.hubEpoch` are unchanged), so the window can tell a restarted hub from the one it knew;
 * - a new hub process has no sessions: the window's docId is not active there, and reopening the same file (path
 *   relative to the workspace, as the window computes it) gives the same docId and the checkpoint .asystent.docx;
 * - the window's decision (src/api/hub-client.ts planSessionRecovery) reopens only when it holds nothing the hub lacks;
 * - the raw "Nie znaleziono otwartego dokumentu o ID …" never reaches the lawyer (hubErrorText).
 * Synthetic data only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import {
  HUB_SESSION_LOST_MESSAGE,
  hubErrorText,
  planSessionRecovery,
  reopenPathFor,
} from '../api/hub-client';

const LAWYER = 'r.pr. Jan Kowalski';
const FIXTURE = 'umowa-lo';
const fixture = () => fs.readFileSync(path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', `${FIXTURE}.docx`));

async function startHub(t: TestContext, workspace: string) {
  const token = 'd'.repeat(64);
  const hub = await createServer({ workspace, token, port: 0, serveUi: false, author: LAWYER });
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  let closed = false;
  const close = async () => {
    if (closed) return;
    closed = true;
    await hub.close();
  };
  t.after(close);
  const api = async (method: string, url: string, body?: unknown) => {
    const response = await fetch(origin + url, {
      method,
      headers: { 'X-LexDocx-Token': token, Origin: origin, 'Content-Type': 'application/json' },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    return { status: response.status, body: await response.json() as Record<string, any> };
  };
  return { api, close };
}

test('QA P1-2: /api/documents/active carries hubEpoch also when no document is open (additive)', async (t) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-p12-'));
  t.after(() => fs.rmSync(workspace, { recursive: true, force: true }));
  // An empty workspace: the hub starts with nothing open.
  const emptyHub = await startHub(t, workspace);
  const empty = await emptyHub.api('GET', '/api/documents/active?docId=f049bd5db6d1');
  assert.equal(empty.status, 200);
  assert.equal(empty.body.active, null, 'nothing open: active stays null');
  assert.equal(typeof empty.body.hubEpoch, 'string');
  assert.ok(empty.body.hubEpoch.length > 0);
  await emptyHub.close();

  fs.writeFileSync(path.join(workspace, `${FIXTURE}.docx`), fixture());
  const { api } = await startHub(t, workspace);
  const opened = await api('POST', '/api/documents/open', { filePath: `${FIXTURE}.docx`, mode: 'review' });
  assert.equal(opened.status, 200);
  const active = await api('GET', `/api/documents/active?docId=${opened.body.docId}`);
  assert.equal(active.body.active.docId, opened.body.docId, 'the active payload is unchanged');
  assert.equal(typeof active.body.active.hubEpoch, 'string', 'active.hubEpoch is still there');
  assert.equal(active.body.hubEpoch, active.body.active.hubEpoch, 'the same epoch at the top level');
  assert.notEqual(active.body.hubEpoch, empty.body.hubEpoch, 'another hub process, another epoch');
});

test('QA P1-2: after a hub restart the shown document is not open; reopening it restores the checkpoint under the same docId', async (t) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-p12-'));
  t.after(() => fs.rmSync(workspace, { recursive: true, force: true }));
  fs.writeFileSync(path.join(workspace, `${FIXTURE}.docx`), fixture());
  // A second document that sorts first: a hub that starts opens a document by itself, here not the lawyer's one.
  fs.writeFileSync(path.join(workspace, 'aneks.docx'), fixture());

  // First hub process: open, let the Assistant propose a paragraph (checkpoint .asystent.docx on disk).
  const first = await startHub(t, workspace);
  const opened = await first.api('POST', '/api/documents/open', { filePath: `${FIXTURE}.docx`, mode: 'review' });
  const docId = opened.body.docId as string;
  const insert = await first.api('POST', '/api/mcp/call', {
    tool: 'propose_insert_paragraph',
    args: { docId, afterAnchorId: 'p_003', text: 'Akapit dodany przed restartem Huba.', reason: 'Test QA P1-2.' },
  });
  assert.equal(insert.body.result.status, 'applied', insert.body.result.reason);
  const before = await first.api('GET', `/api/documents/active?docId=${docId}`);
  const firstEpoch = before.body.hubEpoch as string;
  const model = before.body.active.model as { originalPath: string; mode: 'review' | 'draft'; docRevision: number };
  await first.close();

  // Second hub process on the same workspace (a restart): new epoch, no sessions.
  const second = await startHub(t, workspace);
  const after = await second.api('GET', `/api/documents/active?docId=${docId}`);
  assert.notEqual(after.body.active?.docId, docId, 'the restarted hub has no session of the shown document');
  assert.notEqual(after.body.hubEpoch, firstEpoch, 'a new hub epoch tells the window that the hub restarted');

  // The raw refusal of an edit against the lost session.
  const lostSave = await second.api('POST', `/api/documents/${docId}/mode`, { mode: 'review' });
  assert.equal(lostSave.status, 400);
  assert.match(lostSave.body.error, /^Nie znaleziono (?:otwartego )?dokumentu/);
  assert.equal(hubErrorText(lostSave.body.error), HUB_SESSION_LOST_MESSAGE, 'the window shows a clear message instead');

  // The window has no unsaved edits: it reopens the same file and mode.
  assert.equal(planSessionRecovery({ shownDocId: docId, active: after.body.active, hasWindowEdits: false, canReopen: true }), 'reopen');
  assert.equal(planSessionRecovery({ shownDocId: docId, active: after.body.active, hasWindowEdits: true, canReopen: true }), 'blocked');
  const reopenPath = reopenPathFor(model.originalPath, fs.realpathSync(workspace));
  assert.equal(reopenPath, `${FIXTURE}.docx`, 'the path is relative to the workspace');
  const reopened = await second.api('POST', '/api/documents/open', { filePath: reopenPath, mode: model.mode });
  assert.equal(reopened.status, 200, reopened.body.error);
  assert.equal(reopened.body.docId, docId, 'the same document id');
  assert.equal(reopened.body.restoredFromCheckpoint, true, 'the checkpoint .asystent.docx is restored');
  const texts = (reopened.body.snapshot.anchors as Array<{ visibleText: string }>).map((a) => a.visibleText);
  assert.ok(texts.includes('Akapit dodany przed restartem Huba.'), 'the Assistant paragraph made before the restart is back');
  const active = await second.api('GET', `/api/documents/active?docId=${docId}`);
  assert.equal(active.body.active.docId, docId);
  assert.equal(planSessionRecovery({ shownDocId: docId, active: active.body.active, hasWindowEdits: true, canReopen: true }), 'none');
});

test('QA P1-2: planSessionRecovery never reopens over unsaved window edits', () => {
  assert.equal(planSessionRecovery({ shownDocId: null, active: null, hasWindowEdits: true, canReopen: true }), 'none');
  assert.equal(planSessionRecovery({ shownDocId: 'abc', active: { docId: 'abc' }, hasWindowEdits: true, canReopen: true }), 'none');
  assert.equal(planSessionRecovery({ shownDocId: 'abc', active: null, hasWindowEdits: false, canReopen: true }), 'reopen');
  assert.equal(planSessionRecovery({ shownDocId: 'abc', active: { docId: 'other' }, hasWindowEdits: false, canReopen: true }), 'reopen');
  assert.equal(planSessionRecovery({ shownDocId: 'abc', active: null, hasWindowEdits: true, canReopen: true }), 'blocked');
  assert.equal(planSessionRecovery({ shownDocId: 'abc', active: null, hasWindowEdits: false, canReopen: false }), 'blocked');
});

test('QA P1-2: hubErrorText and reopenPathFor', () => {
  assert.equal(hubErrorText('Nie znaleziono otwartego dokumentu o ID f049bd5db6d1'), HUB_SESSION_LOST_MESSAGE);
  assert.equal(hubErrorText('Nie znaleziono otwartego dokumentu f049bd5db6d1.'), HUB_SESSION_LOST_MESSAGE);
  assert.equal(hubErrorText('Nie znaleziono dokumentu f049bd5db6d1'), HUB_SESSION_LOST_MESSAGE);
  assert.equal(hubErrorText('Nie znaleziono pliku porównania. Uruchom porównanie ponownie.'), 'Nie znaleziono pliku porównania. Uruchom porównanie ponownie.');
  assert.equal(hubErrorText('Inny błąd.'), 'Inny błąd.');
  assert.equal(hubErrorText(undefined), '');
  assert.doesNotMatch(HUB_SESSION_LOST_MESSAGE, /f049bd5db6d1|o ID/);
  assert.equal(reopenPathFor('/ws/sprawy/umowa.docx', '/ws'), 'sprawy/umowa.docx');
  assert.equal(reopenPathFor('/ws/sprawy/umowa.docx', '/ws/'), 'sprawy/umowa.docx');
  assert.equal(reopenPathFor('/inny/umowa.docx', '/ws'), '/inny/umowa.docx');
  assert.equal(reopenPathFor('C:\\ws\\umowa.docx', 'C:\\ws'), 'umowa.docx');
  assert.equal(reopenPathFor('/ws/umowa.docx', ''), '/ws/umowa.docx');
});
