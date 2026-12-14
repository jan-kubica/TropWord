/**
 * R3: the hub protocol of the editing window over HTTP and WebSocket, for both engines.
 * - GET working-copy returns the bytes and X-LexDocx-Doc-Revision; editor-save with a stale revision is 409;
 * - editor:flush reaches the window before an agent's mutation; the window's save lands first (T-09 end to end);
 * - a window that reports pending edits in the targeted paragraph makes the agent's operation a refusal (decision 6);
 * - a silent window delays the agent at most the flush limit;
 * - events of document B never reach a window of document A (BEZ-09, audit A7).
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { WebSocket } from 'ws';
import { createServer } from '../../server';
import { ENGINE_KINDS, type EngineKind } from '../../tests/helpers/engines';
import { documentParagraphPlaces } from '../core/ooxml-structure';
import { paraIdAt } from '../core/para-ids';
import { decodeXmlBytes } from '../core/xml-text';
import { editingFragmentMessage, staleRevisionMessage } from '../hub/editor-sync';
import { windowEdit } from '../../tests/acceptance/window-sim';

const LAWYER = 'r.pr. Jan Kowalski';
const fixture = (name: string) => fs.readFileSync(path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', `${name}.docx`));
const ENGINES: readonly EngineKind[] = (process.env.LEXDOCX_ACCEPTANCE_ENGINES ?? 'ooxml,folio')
  .split(',').map((name) => name.trim()).filter((name): name is EngineKind => (ENGINE_KINDS as readonly string[]).includes(name));

interface HubEventMessage { type: string; docId?: string; payload: Record<string, unknown> }

async function startHub(t: TestContext, engine: EngineKind, files: string[], editorFlushTimeoutMs = 3000) {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), `lexdocx-r3-${engine}-`));
  for (const name of files) fs.writeFileSync(path.join(workspace, `${name}.docx`), fixture(name));
  const previous = process.env.LEXDOCX_ENGINE;
  process.env.LEXDOCX_ENGINE = engine;
  const token = 'b'.repeat(64);
  const hub = await createServer({ workspace, token, port: 0, serveUi: false, author: LAWYER, editorFlushTimeoutMs });
  process.env.LEXDOCX_ENGINE = previous;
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
  const headers = { 'X-LexDocx-Token': token, Origin: origin };
  const api = async (method: string, url: string, body?: unknown) => {
    const response = await fetch(origin + url, {
      method, headers: { ...headers, 'Content-Type': 'application/json' }, body: body === undefined ? undefined : JSON.stringify(body),
    });
    return { status: response.status, body: await response.json() };
  };
  const open = async (name: string) => (await api('POST', '/api/documents/open', { filePath: `${name}.docx` })).body.docId as string;
  const mcp = async (tool: string, args: Record<string, unknown>) => (await api('POST', '/api/mcp/call', { tool, args })).body.result;
  const workingCopy = async (docId: string) => {
    const response = await fetch(`${origin}/api/documents/${docId}/working-copy`, { headers });
    assert.equal(response.status, 200);
    return { bytes: new Uint8Array(await response.arrayBuffer()), docRevision: Number(response.headers.get('X-LexDocx-Doc-Revision')) };
  };
  const editorSave = async (docId: string, baseRevision: number, bytes: Uint8Array) => {
    const response = await fetch(`${origin}/api/documents/${docId}/editor-save`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/octet-stream', 'X-LexDocx-Base-Revision': String(baseRevision) },
      body: Buffer.from(bytes),
    });
    return { status: response.status, body: await response.json() };
  };
  /** A window: a WebSocket subscribed to one document; `events` collects everything it receives. */
  const window = async (docId: string, flush: boolean, onFlush?: (event: HubEventMessage, ws: WebSocket) => void | Promise<void>) => {
    const ws = new WebSocket(origin.replace(/^http/, 'ws') + '/ws', { headers: { Origin: origin, Cookie: cookie } });
    sockets.push(ws);
    const events: Array<HubEventMessage & { at: number }> = [];
    ws.on('message', (raw) => {
      const event = JSON.parse(String(raw)) as HubEventMessage;
      events.push({ ...event, at: Date.now() });
      if (event.type === 'editor:flush' && onFlush) void onFlush(event, ws);
    });
    await new Promise((resolve, reject) => { ws.once('open', resolve); ws.once('error', reject); });
    ws.send(JSON.stringify({ type: 'subscribe', docId, flush }));
    // R3d: wait for the hub's confirmation of the subscription, not for a fixed delay (flaky under a full run).
    await until(events, (event) => event.type === 'subscribed' && event.docId === docId);
    return { ws, events };
  };
  return { origin, api, open, mcp, workingCopy, editorSave, window };
}

/** Waits (explicitly, bounded) until an event matching `match` has arrived on the window's socket. */
async function until<T>(events: T[], match: (event: T) => boolean, timeoutMs = 10_000): Promise<T> {
  const started = Date.now();
  for (;;) {
    const found = events.find(match);
    if (found) return found;
    if (Date.now() - started > timeoutMs) throw new Error('the expected event did not arrive');
    await new Promise((resolve) => setImmediate(resolve));
  }
}

async function anchorWith(mcp: (tool: string, args: Record<string, unknown>) => Promise<{ anchors: Array<{ anchorId: string; visibleText: string }> }>, docId: string, text: string) {
  const { anchors } = await mcp('inspect_document', { docId });
  const anchor = anchors.find((candidate) => candidate.visibleText.includes(text));
  assert.ok(anchor);
  return anchor.anchorId;
}

async function paraIdOf(bytes: Uint8Array, anchorId: string): Promise<string> {
  const xml = decodeXmlBytes(await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('uint8array'), false);
  const place = documentParagraphPlaces(xml).find((candidate) => candidate.anchorId === anchorId);
  assert.ok(place);
  const id = paraIdAt(xml, place.start);
  assert.ok(id, `paragraph ${anchorId} has a w14:paraId in the working copy`);
  return id;
}

for (const engine of ENGINES) {
  test(`[${engine}] R3 GET working-copy carries the revision; editor-save with a stale revision is 409 and keeps nothing`, async (t) => {
    const hub = await startHub(t, engine, ['umowa-lo']);
    const docId = await hub.open('umowa-lo');
    const anchorId = await anchorWith(hub.mcp, docId, '30 dni');
    const first = await hub.workingCopy(docId);
    assert.equal(first.docRevision, 1);
    const edited = await windowEdit(first.bytes, anchorId, '30 dni', '45 dni', LAWYER);
    const agent = await hub.mcp('propose_comment', { docId, anchorId, quote: '30 dni', body: 'Uwaga.', category: 'question' }) as { status: string };
    assert.equal(agent.status, 'applied');
    const current = await hub.workingCopy(docId);
    const stale = await hub.editorSave(docId, first.docRevision, edited);
    assert.equal(stale.status, 409);
    assert.deepEqual(stale.body, { error: staleRevisionMessage(first.docRevision, current.docRevision), docRevision: current.docRevision });
    assert.deepEqual(await hub.workingCopy(docId), current, 'nothing kept from the stale bytes');
    // The window keeps its buffer and retries on the current revision: nothing lost.
    const retried = await hub.editorSave(docId, current.docRevision, await windowEdit(current.bytes, anchorId, '30 dni', '45 dni', LAWYER));
    assert.equal(retried.status, 200, JSON.stringify(retried.body));
    assert.equal(retried.body.docRevision, current.docRevision + 1);
  });

  test(`[${engine}] R3 editor:flush reaches the window before the agent's mutation; T-09 end to end`, async (t) => {
    // R3e: this test checks the order (flush, the window's save, then the refused proposal), not the 3 s limit (that
    // has its own test). Under a full run the window's simulated edit took 4.7 s once and the 3 s limit let the
    // agent go first; a 30 s limit keeps the test about order.
    const hub = await startHub(t, engine, ['umowa-lo'], 30_000);
    const docId = await hub.open('umowa-lo');
    const anchorId = await anchorWith(hub.mcp, docId, '30 dni');
    let savedAt = 0;
    const { events } = await hub.window(docId, true, async (event, ws) => {
      // The lawyer typed "45 dni" and has not saved yet: the flush makes the window save, then acknowledge.
      const { bytes, docRevision } = await hub.workingCopy(docId);
      const saved = await hub.editorSave(docId, docRevision, await windowEdit(bytes, anchorId, '30 dni', '45 dni', LAWYER));
      assert.equal(saved.status, 200, JSON.stringify(saved.body));
      savedAt = Date.now();
      ws.send(JSON.stringify({ type: 'editor:flush-ack', docId, flushId: event.payload.flushId, pendingParaIds: [] }));
    });
    const started = Date.now();
    const result = await hub.mcp('propose_edit', { docId, anchorId, oldText: '30 dni', newText: '60 dni', reason: 'Dłuższy termin' }) as { status: string; reason: string };
    const waited = Date.now() - started;
    assert.equal(result.status, 'rejected');
    assert.equal(result.reason, `nie zastosowano: cytowany fragment oldText nie występuje w kotwicy ${anchorId} (tekst mógł zostać ręcznie zmieniony przez prawnika)`);
    const flush = events.find((event) => event.type === 'editor:flush');
    assert.ok(flush, 'the window got editor:flush');
    assert.ok(savedAt > 0 && flush.at <= savedAt);
    await until(events, (event) => event.type === 'doc:revision');
    const revisions = events.filter((event) => event.type === 'doc:revision');
    assert.equal(revisions.length, 1, 'one revision: the lawyer\'s save; the refused proposal wrote nothing');
    assert.equal(revisions[0].payload.docRevision, 2);
    const { bytes } = await hub.workingCopy(docId);
    const xml = decodeXmlBytes(await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('uint8array'), false);
    assert.ok(xml.includes('45'));
    assert.ok(!xml.includes('60 dni'));
    assert.ok(waited < 30_000, `flush wait ${waited} ms`);
    console.log(`[${engine}] R3 flush+save+refusal: ${waited} ms`);
  });

  test(`[${engine}] R3 decision 6: pending edits in the targeted paragraph refuse the agent; elsewhere it applies`, async (t) => {
    const hub = await startHub(t, engine, ['umowa-lo']);
    const docId = await hub.open('umowa-lo');
    const target = await anchorWith(hub.mcp, docId, '30 dni');
    const other = await anchorWith(hub.mcp, docId, 'Termin płatności');
    await hub.api('POST', '/api/mcp/call', { tool: 'save_working_copy', args: { docId } });
    const { bytes } = await hub.workingCopy(docId);
    const editing = await paraIdOf(bytes, target);
    await hub.window(docId, true, (event, ws) => {
      ws.send(JSON.stringify({ type: 'editor:flush-ack', docId, flushId: event.payload.flushId, pendingParaIds: [editing] }));
    });
    const refused = await hub.mcp('propose_comment', { docId, anchorId: target, quote: '30 dni', body: 'Uwaga.', category: 'question' }) as { status: string; reason: string };
    assert.deepEqual(refused, { status: 'rejected', reason: editingFragmentMessage([target]) });
    const applied = await hub.mcp('propose_comment', { docId, anchorId: other, quote: 'Termin płatności', body: 'Uwaga.', category: 'question' }) as { status: string };
    assert.equal(applied.status, 'applied');
  });

  test(`[${engine}] R3 a silent window delays the agent at most the flush limit, then the operation goes on`, async (t) => {
    const hub = await startHub(t, engine, ['umowa-lo'], 300);
    const docId = await hub.open('umowa-lo');
    const anchorId = await anchorWith(hub.mcp, docId, '30 dni');
    const { events } = await hub.window(docId, true);
    const started = Date.now();
    const result = await hub.mcp('propose_comment', { docId, anchorId, quote: '30 dni', body: 'Uwaga.', category: 'question' }) as { status: string };
    const waited = Date.now() - started;
    assert.equal(result.status, 'applied');
    assert.ok(waited >= 280 && waited < 3000, `waited ${waited} ms`);
    assert.ok(events.some((event) => event.type === 'editor:flush'));
    await until(events, (event) => event.type === 'doc:revision');
  });

  test(`[${engine}] R3 BEZ-09 events of document B never reach the window of document A`, async (t) => {
    const hub = await startHub(t, engine, ['umowa-lo', 'a1-lo']);
    const docA = await hub.open('umowa-lo');
    const docB = await hub.open('a1-lo');
    assert.notEqual(docA, docB);
    const a = await hub.window(docA, true, (event, ws) => {
      ws.send(JSON.stringify({ type: 'editor:flush-ack', docId: event.docId, flushId: event.payload.flushId, pendingParaIds: [] }));
    });
    const b = await hub.window(docB, false);
    const { anchors } = await hub.mcp('inspect_document', { docId: docB }) as { anchors: Array<{ anchorId: string; visibleText: string }> };
    const anchor = anchors.find((candidate) => candidate.visibleText.length > 5)!;
    const result = await hub.mcp('propose_comment', { docId: docB, anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 5), body: 'Uwaga.', category: 'question' }) as { status: string; reason?: string };
    assert.equal(result.status, 'applied', result.reason);
    // B's events are broadcast before A's would be: once B has them, nothing for A is still on the way.
    await until(b.events, (event) => event.type === 'doc:revision' && event.docId === docB);
    await until(b.events, (event) => event.type === 'doc:state' && event.docId === docB);
    assert.deepEqual(a.events.filter((event) => event.docId !== undefined && event.docId !== docA), []);
    assert.ok(!a.events.some((event) => event.type === 'editor:flush'), 'no flush for a window of another document');
  });
}
