/**
 * P3000: slim snapshots for the Folio window on a large document (FX-7 p3000-lo: 3000 paragraphs, 300 foreign changes).
 * - a subscriber with `slimModel: true, slimSnapshot: true` (the Folio window) gets a `doc:state` whose snapshot has
 *   `anchors: []`, no `storyAnchors`, `anchorsOmitted: true` and every other field equal to the full snapshot; the
 *   frame is well under 200 KB (it was ~1 MB before);
 * - an old Folio window (`slimModel: true` only) and a plain subscriber still get the whole snapshot (additive);
 * - `X-Trop-Snapshot: slim` HTTP answers are slimmed the same way, and an MCP answer (inspect_document) never is;
 * - the slim copies never mutate the hub's snapshot.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { WebSocket } from 'ws';
import { createServer, slimResponseBody, slimSnapshotForFolio } from '../../server';
import type { DocumentSnapshot } from '../core/types';

const LAWYER = 'r.pr. Jan Kowalski';
const FIXTURE = 'p3000-lo';
const SLIM_LIMIT_BYTES = 200_000;
const fixture = (name: string) => fs.readFileSync(path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', `${name}.docx`));

interface HubEventMessage { type: string; docId?: string; stateSeq?: number; hubEpoch?: string; payload: Record<string, unknown> }

async function until<T>(events: T[], match: (event: T) => boolean, timeoutMs = 60_000): Promise<T> {
  const started = Date.now();
  for (;;) {
    const found = events.find(match);
    if (found) return found;
    if (Date.now() - started > timeoutMs) throw new Error('the expected event did not arrive');
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
}

async function startHub(t: TestContext) {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-p3000-'));
  fs.writeFileSync(path.join(workspace, `${FIXTURE}.docx`), fixture(FIXTURE));
  const token = 'c'.repeat(64);
  const hub = await createServer({ workspace, token, port: 0, serveUi: false, author: LAWYER });
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const exchanged = await fetch(origin + '/api/auth/exchange', {
    method: 'POST', headers: { Origin: origin, 'Content-Type': 'application/json' },
    body: JSON.stringify({ token: hub.issueLaunchToken() }),
  });
  const cookie = exchanged.headers.get('Set-Cookie')!.split(';')[0];
  const sockets: WebSocket[] = [];
  t.after(async () => {
    for (const ws of sockets) ws.terminate();
    await hub.close();
    fs.rmSync(workspace, { recursive: true, force: true });
  });
  const api = async (method: string, url: string, body?: unknown, slim: { model?: boolean; snapshot?: boolean } = {}) => {
    const response = await fetch(origin + url, {
      method,
      headers: {
        'X-LexDocx-Token': token, Origin: origin, 'Content-Type': 'application/json',
        ...(slim.model ? { 'X-Trop-Model': 'slim' } : {}),
        ...(slim.snapshot ? { 'X-Trop-Snapshot': 'slim' } : {}),
      },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    const text = await response.text();
    return { status: response.status, bytes: Buffer.byteLength(text), body: JSON.parse(text) };
  };
  const window = async (docId: string, subscription: { slimModel?: boolean; slimSnapshot?: boolean }) => {
    const ws = new WebSocket(origin.replace(/^http/, 'ws') + '/ws', { headers: { Origin: origin, Cookie: cookie } });
    sockets.push(ws);
    const events: Array<HubEventMessage & { bytes: number }> = [];
    ws.on('message', (raw) => {
      const text = String(raw);
      events.push({ ...(JSON.parse(text) as HubEventMessage), bytes: Buffer.byteLength(text) });
    });
    await new Promise((resolve, reject) => { ws.once('open', resolve); ws.once('error', reject); });
    ws.send(JSON.stringify({ type: 'subscribe', docId, ...subscription }));
    await until(events, (event) => event.type === 'subscribed' && event.docId === docId);
    return { ws, events };
  };
  return { api, window };
}

/** The snapshot without the fields a slim copy leaves out. */
const withoutAnchors = (snapshot: Record<string, unknown>) => {
  const { anchors: _anchors, storyAnchors: _story, anchorsOmitted: _omitted, anchorOrder: _order, ...rest } = snapshot;
  return rest;
};

function assertSlimSnapshotOf(slim: Record<string, unknown>, full: Record<string, unknown>) {
  assert.deepEqual(slim.anchors, []);
  assert.equal(slim.anchorsOmitted, true);
  assert.equal('storyAnchors' in slim, false);
  assert.ok(Array.isArray(full.anchors) && full.anchors.length > 0, 'the full snapshot carries anchors');
  assert.equal(full.anchorsOmitted, undefined);
  // QA R4: the ids alone, in document order, so the cards can say "akapit 7".
  assert.deepEqual(slim.anchorOrder, (full.anchors as Array<{ anchorId: string }>).map((anchor) => anchor.anchorId));
  assert.equal(full.anchorOrder, undefined);
  assert.deepEqual(withoutAnchors(slim), withoutAnchors(full), 'every field the window reads is kept as is');
}

test('P3000: slimSnapshotForFolio and slimResponseBody copy, never mutate; the PR5 default leaves the snapshot whole', () => {
  const snapshot = {
    docId: 'd', fileName: 'a.docx', docRevision: 3, mode: 'review', anchors: [{ anchorId: 'p_1' }],
    storyAnchors: [{ anchorId: 's_1' }], trackedChanges: [{ changeId: 'c1' }], comments: [], clientExportBlockers: ['x'],
  } as unknown as DocumentSnapshot;
  const slim = slimSnapshotForFolio(snapshot) as DocumentSnapshot & { storyAnchors?: unknown };
  assert.notEqual(slim, snapshot);
  assert.deepEqual(slim.anchors, []);
  assert.equal(slim.anchorsOmitted, true);
  assert.deepEqual(slim.anchorOrder, ['p_1']);
  assert.equal('storyAnchors' in slim, false);
  assert.equal(slim.trackedChanges, snapshot.trackedChanges);
  assert.deepEqual(slim.clientExportBlockers, ['x']);
  assert.equal(snapshot.anchors.length, 1, 'the hub snapshot keeps its anchors');
  assert.equal((snapshot as { storyAnchors?: unknown[] }).storyAnchors?.length, 1);
  assert.equal(snapshot.anchorsOmitted, undefined);

  const model = { docId: 'd', fileName: 'a.docx', docRevision: 3, blocks: [{ id: 1 }], comments: [] };
  const body = { model, snapshot, stateSeq: 2 };
  assert.equal((slimResponseBody(body) as typeof body).snapshot, snapshot, 'PR5 default (model only): snapshot untouched');
  const both = slimResponseBody(body, { model: true, snapshot: true }) as typeof body;
  assert.deepEqual(both.model.blocks, []);
  assert.deepEqual(both.snapshot.anchors, []);
  assert.equal(both.stateSeq, 2);
  const onlySnapshot = slimResponseBody({ active: { docId: 'd', model, snapshot } }, { model: false, snapshot: true }) as { active: typeof body };
  assert.equal(onlySnapshot.active.model, model);
  assert.deepEqual(onlySnapshot.active.snapshot.anchors, []);
  assert.equal(body.snapshot.anchors.length, 1);
  // Not a snapshot (an MCP answer with anchors under `result`): returned as is.
  const mcpAnswer = { result: { docId: 'd', anchors: [{ anchorId: 'p_1' }], trackedChanges: [] } };
  assert.equal(slimResponseBody(mcpAnswer, { model: true, snapshot: true }), mcpAnswer);
});

test('P3000: on p3000 the Folio doc:state and HTTP answers are slim (< 200 KB) and keep what the window reads', { timeout: 600_000 }, async (t) => {
  const { api, window } = await startHub(t);
  const opened = await api('POST', '/api/documents/open', { filePath: `${FIXTURE}.docx` });
  assert.equal(opened.status, 200);
  const docId = opened.body.docId as string;

  const folio = await window(docId, { slimModel: true, slimSnapshot: true });
  const oldFolio = await window(docId, { slimModel: true });
  const sheet = await window(docId, {});
  assert.equal(folio.events.find((event) => event.type === 'subscribed')?.payload.slimSnapshot, true);
  assert.equal(oldFolio.events.find((event) => event.type === 'subscribed')?.payload.slimSnapshot, undefined);

  // An MCP answer is never slimmed, also when the request carries both slim headers.
  const inspected = await api('POST', '/api/mcp/call', { tool: 'inspect_document', args: { docId } }, { model: true, snapshot: true });
  assert.equal(inspected.status, 200);
  const anchors = inspected.body.result.anchors as Array<{ anchorId: string; visibleText: string; hasTrackedChanges: boolean }>;
  assert.ok(anchors.length >= 3000, `inspect_document keeps every anchor (${anchors.length})`);

  const target = anchors.find((anchor) => !anchor.hasTrackedChanges && /\p{L}{6,}/u.test(anchor.visibleText))!;
  const word = /\p{L}{6,}/u.exec(target.visibleText)![0];
  const proposed = await api('POST', '/api/mcp/call', { tool: 'propose_edit', args: { docId, anchorId: target.anchorId, oldText: word, occurrence: 1, newText: 'zmienione', reason: 'P3000' } });
  assert.equal(proposed.body.result.status, 'applied', proposed.body.result.reason);

  const isState = (event: HubEventMessage) => event.type === 'doc:state' && event.docId === docId;
  const slimEvent = await until(folio.events, isState);
  const oldEvent = await until(oldFolio.events, (event) => isState(event) && event.stateSeq === slimEvent.stateSeq);
  const fullEvent = await until(sheet.events, (event) => isState(event) && event.stateSeq === slimEvent.stateSeq);

  const fullSnapshot = fullEvent.payload.snapshot as Record<string, unknown>;
  assertSlimSnapshotOf(slimEvent.payload.snapshot as Record<string, unknown>, fullSnapshot);
  assert.deepEqual(oldEvent.payload.snapshot, fullSnapshot, 'an old Folio window (slimModel only) still gets the whole snapshot');
  assert.deepEqual(slimEvent.payload.audit, fullEvent.payload.audit);
  assert.equal(slimEvent.hubEpoch, fullEvent.hubEpoch);
  assert.equal((slimEvent.payload.model as { blocksOmitted?: boolean }).blocksOmitted, true);
  assert.equal((slimEvent.payload.model as { docRevision: number }).docRevision, fullSnapshot.docRevision);
  assert.ok((fullSnapshot.trackedChanges as unknown[]).length >= 300, 'the window still gets every tracked change');
  console.log(`P3000 doc:state (${FIXTURE}): full ${fullEvent.bytes} B, slim model ${oldEvent.bytes} B, slim model+snapshot ${slimEvent.bytes} B`);
  assert.ok(slimEvent.bytes < SLIM_LIMIT_BYTES, `the Folio doc:state is ${slimEvent.bytes} B (limit ${SLIM_LIMIT_BYTES})`);

  const activeSlim = await api('GET', `/api/documents/active?docId=${docId}`, undefined, { model: true, snapshot: true });
  const activeFull = await api('GET', `/api/documents/active?docId=${docId}`);
  assertSlimSnapshotOf(activeSlim.body.active.snapshot, activeFull.body.active.snapshot);
  assert.ok(Array.isArray(activeFull.body.active.snapshot.anchors) && activeFull.body.active.snapshot.anchors.length >= 3000);
  assert.equal(activeSlim.body.active.stateSeq, activeFull.body.active.stateSeq);
  console.log(`P3000 /api/documents/active (${FIXTURE}): full ${activeFull.bytes} B, slim ${activeSlim.bytes} B`);
  assert.ok(activeSlim.bytes < SLIM_LIMIT_BYTES, `the slim active answer is ${activeSlim.bytes} B (limit ${SLIM_LIMIT_BYTES})`);
});
