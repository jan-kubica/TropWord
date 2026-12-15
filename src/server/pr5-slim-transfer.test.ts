/**
 * PR5: opt-in slim `doc:state` transfer for Folio windows.
 * - `X-Trop-Model: slim` HTTP answers carry `model` without blocks/comments (`blocksOmitted: true`), with metadata,
 *   snapshot, audit and the PR4 stamp intact, and never mutate the hub's model (a plain request still gets blocks);
 * - a WebSocket subscriber with `slimModel: true` gets a slim `doc:state` while a plain subscriber of the same document
 *   gets the full model;
 * - the slim payload of a real fixture is much smaller than the full one.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { WebSocket } from 'ws';
import { createServer, slimModelForFolio, slimResponseBody } from '../../server';
import type { DocumentModel } from '../core/types';

const LAWYER = 'r.pr. Jan Kowalski';
const FIXTURE = 'umowa-lo';
/** A real mutation that answers with the model and the stamp: the lawyer comments on a paragraph and then resolves the thread. */
async function commentAndResolve(
  api: (method: string, url: string, body?: unknown, slim?: boolean) => Promise<{ status: number; body: any }>,
  docId: string,
  anchor: { anchorId: string; visibleText: string },
  slim: boolean,
) {
  const added = await api('POST', `/api/documents/${docId}/manual-proposal/propose_comment`, {
    anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: 'Komentarz PR5',
  });
  assert.equal(added.status, 200, JSON.stringify(added.body).slice(0, 300));
  assert.equal(added.body.result.status, 'applied', JSON.stringify(added.body.result));
  const active = await api('GET', `/api/documents/active?docId=${docId}`);
  const thread = active.body.active.model.comments.at(-1);
  assert.ok(thread, 'the new thread is in the model');
  return api('POST', `/api/documents/${docId}/comments/${thread.id}/resolve`, { resolved: true }, slim);
}

const fixture = (name: string) => fs.readFileSync(path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', `${name}.docx`));

interface HubEventMessage { type: string; docId?: string; stateSeq?: number; hubEpoch?: string; payload: Record<string, unknown> }

async function until<T>(events: T[], match: (event: T) => boolean, timeoutMs = 10_000): Promise<T> {
  const started = Date.now();
  for (;;) {
    const found = events.find(match);
    if (found) return found;
    if (Date.now() - started > timeoutMs) throw new Error('the expected event did not arrive');
    await new Promise((resolve) => setImmediate(resolve));
  }
}

async function startHub(t: TestContext) {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-pr5-'));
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
  const api = async (method: string, url: string, body?: unknown, slim = false) => {
    const response = await fetch(origin + url, {
      method,
      headers: { 'X-LexDocx-Token': token, Origin: origin, 'Content-Type': 'application/json', ...(slim ? { 'X-Trop-Model': 'slim' } : {}) },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    const text = await response.text();
    return { status: response.status, bytes: Buffer.byteLength(text), body: JSON.parse(text) };
  };
  const window = async (docId: string, slimModel: boolean) => {
    const ws = new WebSocket(origin.replace(/^http/, 'ws') + '/ws', { headers: { Origin: origin, Cookie: cookie } });
    sockets.push(ws);
    const events: Array<HubEventMessage & { bytes: number }> = [];
    ws.on('message', (raw) => {
      const text = String(raw);
      events.push({ ...(JSON.parse(text) as HubEventMessage), bytes: Buffer.byteLength(text) });
    });
    await new Promise((resolve, reject) => { ws.once('open', resolve); ws.once('error', reject); });
    ws.send(JSON.stringify({ type: 'subscribe', docId, ...(slimModel ? { slimModel: true } : {}) }));
    await until(events, (event) => event.type === 'subscribed' && event.docId === docId);
    return { ws, events };
  };
  return { api, window };
}

const METADATA_KEYS = ['docId', 'fileName', 'originalPath', 'workingPath', 'sessionPath', 'originalSha256', 'docRevision', 'mode', 'metadata', 'lastCheckpointAt'] as const;

function assertSlimOf(slim: DocumentModel, full: DocumentModel) {
  assert.deepEqual(slim.blocks, []);
  assert.deepEqual(slim.comments, []);
  assert.equal(slim.blocksOmitted, true);
  for (const key of METADATA_KEYS) assert.deepEqual(slim[key], full[key], `metadata field ${key} is kept`);
  assert.ok(full.blocks.length > 0, 'the full model carries blocks');
  assert.equal(full.blocksOmitted, undefined);
}

test('PR5: slimModelForFolio and slimResponseBody copy, never mutate', () => {
  const model = { docId: 'd', fileName: 'a.docx', docRevision: 3, blocks: [{ id: 1 }], comments: [{ id: 2 }] } as unknown as DocumentModel;
  const slim = slimModelForFolio(model);
  assert.notEqual(slim, model);
  assert.equal(model.blocks.length, 1);
  assert.equal(model.comments.length, 1);
  assert.equal(model.blocksOmitted, undefined);
  assert.equal(slim.docRevision, 3);
  const body = { model, snapshot: { x: 1 }, stateSeq: 4 };
  const slimBody = slimResponseBody(body) as typeof body;
  assert.equal(body.model, model);
  assert.deepEqual(slimBody.model.blocks, []);
  assert.equal(slimBody.snapshot, body.snapshot);
  assert.equal(slimBody.stateSeq, 4);
  const active = { active: { docId: 'd', model } };
  assert.deepEqual((slimResponseBody(active) as typeof active).active.model.blocks, []);
  assert.equal(active.active.model, model);
  assert.deepEqual(slimResponseBody({ active: null }), { active: null });
  assert.deepEqual(slimResponseBody({ ok: true }), { ok: true });
});

test('PR5: X-Trop-Model: slim HTTP answers omit blocks/comments and leave the hub model intact', async (t) => {
  const { api } = await startHub(t);
  const openedSlim = await api('POST', '/api/documents/open', { filePath: `${FIXTURE}.docx` }, true);
  assert.equal(openedSlim.status, 200);
  const openedFull = await api('POST', '/api/documents/open', { filePath: `${FIXTURE}.docx` });
  assert.equal(openedFull.status, 200);
  assertSlimOf(openedSlim.body.model, openedFull.body.model);
  assert.deepEqual(openedSlim.body.snapshot, openedFull.body.snapshot, 'the snapshot is sent whole');
  assert.ok(openedSlim.body.snapshot.anchors.length > 0);
  assert.deepEqual(openedSlim.body.audit, openedFull.body.audit);
  assert.equal(openedSlim.body.hubEpoch, openedFull.body.hubEpoch);

  const docId = openedFull.body.docId as string;
  const activeSlim = await api('GET', `/api/documents/active?docId=${docId}`, undefined, true);
  const activeFull = await api('GET', `/api/documents/active?docId=${docId}`);
  assertSlimOf(activeSlim.body.active.model, activeFull.body.active.model);
  assert.deepEqual(activeSlim.body.active.snapshot, activeFull.body.active.snapshot);
  assert.equal(activeSlim.body.active.stateSeq, activeFull.body.active.stateSeq);
  assert.equal(typeof activeSlim.body.active.hubEpoch, 'string');
  console.log(`PR5 /api/documents/active (${FIXTURE}): full ${activeFull.bytes} B, slim ${activeSlim.bytes} B`);

  // A mutation answered slim keeps its PR4 stamp; the hub's model still has its blocks afterwards.
  const anchor = activeFull.body.active.snapshot.anchors.find((a: { visibleText: string }) => a.visibleText.trim().length > 10);
  assert.ok(anchor);
  const edited = await commentAndResolve(api, docId, anchor, true);
  assert.equal(edited.status, 200, JSON.stringify(edited.body).slice(0, 300));
  assert.deepEqual(edited.body.model.blocks, []);
  assert.equal(edited.body.model.blocksOmitted, true);
  assert.equal(typeof edited.body.stateSeq, 'number');
  assert.equal(typeof edited.body.hubEpoch, 'string');
  const after = await api('GET', `/api/documents/active?docId=${docId}`);
  assert.ok(after.body.active.model.blocks.length > 0, 'a plain request still gets the full model');
  assert.equal(after.body.active.model.blocksOmitted, undefined);
  assert.equal(after.body.active.model.docRevision, edited.body.model.docRevision);
});

test('PR5: a slim WebSocket subscriber gets a slim doc:state, a plain one the full model', async (t) => {
  const { api, window } = await startHub(t);
  const opened = await api('POST', '/api/documents/open', { filePath: `${FIXTURE}.docx` });
  const docId = opened.body.docId as string;
  const folio = await window(docId, true);
  const sheet = await window(docId, false);
  const subscribed = folio.events.find((event) => event.type === 'subscribed');
  assert.equal(subscribed?.payload.slimModel, true);

  const anchor = opened.body.snapshot.anchors.find((a: { visibleText: string }) => a.visibleText.trim().length > 10);
  const edited = await commentAndResolve(api, docId, anchor, false);
  assert.equal(edited.status, 200);
  const isState = (event: HubEventMessage) => event.type === 'doc:state' && event.stateSeq === edited.body.stateSeq;
  const slimEvent = await until(folio.events, isState);
  const fullEvent = await until(sheet.events, isState);

  const slimModel = slimEvent.payload.model as DocumentModel;
  const fullModel = fullEvent.payload.model as DocumentModel;
  assertSlimOf(slimModel, fullModel);
  assert.equal(slimEvent.hubEpoch, fullEvent.hubEpoch);
  assert.deepEqual(slimEvent.payload.snapshot, fullEvent.payload.snapshot);
  assert.deepEqual(slimEvent.payload.audit, fullEvent.payload.audit);
  assert.ok(fullModel.blocks.length > 0);

  // The hub's model was not touched by the slim copy.
  const after = await api('GET', `/api/documents/active?docId=${docId}`);
  assert.deepEqual(after.body.active.model.blocks, fullModel.blocks);

  const ratio = slimEvent.bytes / fullEvent.bytes;
  console.log(`PR5 doc:state (${FIXTURE}): full ${fullEvent.bytes} B, slim ${slimEvent.bytes} B (${Math.round((1 - ratio) * 100)}% smaller)`);
  assert.ok(ratio < 0.75, `the slim doc:state is clearly smaller (ratio ${ratio.toFixed(2)})`);
});
