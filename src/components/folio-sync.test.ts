/**
 * R3b items 1, 2, 5, 6 (Sol's review of R3): races of the folio window, with fake editor, hub and timers.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, RELOAD_CONFIRM_MESSAGE, type EditorPort, type HubPort, type PendingParagraphs, type SyncView } from './folio-sync';
import type { EditorSaveOutcome } from '../api/hub-client';

interface Deferred<T> { promise: Promise<T>; resolve(value: T): void }
function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((r) => { resolve = r; });
  return { promise, resolve };
}
const tick = () => new Promise((resolve) => setImmediate(resolve));
const buf = (text: string) => new TextEncoder().encode(text).buffer as ArrayBuffer;
const str = (bytes: ArrayBuffer) => new TextDecoder().decode(bytes);

function harness(startRevision = 1) {
  const fetches: Array<Deferred<{ bytes: ArrayBuffer; docRevision: number }>> = [];
  const saves: Array<{ base: number; bytes: string; answer: Deferred<EditorSaveOutcome> }> = [];
  const acks: Array<{ flushId: string; pendingParaIds: PendingParagraphs }> = [];
  const loaded: string[] = [];
  const confirmations: string[] = [];
  let confirmAnswer = false;
  const editor: EditorPort & { content: string; pending: boolean; cursor: string | null } = {
    content: 'v1',
    pending: false,
    cursor: 'AAAA0001',
    async save() { return buf(editor.content); },
    async load(bytes: ArrayBuffer) { editor.content = str(bytes); loaded.push(editor.content); return editor.content; },
    snapshot() { return editor.content; },
    same(a: unknown, b: unknown) { return a === b; },
  };
  const hub: HubPort = {
    getWorkingCopy() {
      const d = deferred<{ bytes: ArrayBuffer; docRevision: number }>();
      fetches.push(d);
      return d.promise;
    },
    editorSave(base, bytes) {
      const answer = deferred<EditorSaveOutcome>();
      saves.push({ base, bytes: str(bytes), answer });
      return answer.promise;
    },
    ack(flushId, pendingParaIds) { acks.push({ flushId, pendingParaIds }); },
  };
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  const sync = new FolioSync(hub, { set: () => 0, clear: () => undefined }, (v) => { view = v; }, (message) => {
    confirmations.push(message);
    return confirmAnswer;
  }, async (current, saved) => (str(current) === str(saved) ? [] : [editor.cursor ?? '']), async () => []); // R3f: the fake bytes are not a package
  return {
    sync, editor, fetches, saves, acks, loaded, confirmations,
    view: () => view,
    setConfirm: (value: boolean) => { confirmAnswer = value; },
    async start() {
      const first = sync.initialLoad();
      fetches.shift()!.resolve({ bytes: buf('v1'), docRevision: startRevision });
      await first;
      sync.attach(editor);
    },
    type(text: string) {
      editor.content += text;
      sync.onEdit();
    },
  };
}

test('R3b item 1: an assistant reload never overwrites what the lawyer typed while the bytes were on the way', async () => {
  const h = harness();
  await h.start();
  const reload = h.sync.onRevision(2);
  await tick();
  h.type(' prawnik');
  h.fetches.shift()!.resolve({ bytes: buf('v2'), docRevision: 2 });
  await reload;
  assert.deepEqual(h.loaded, [], 'nothing loaded over unsaved typing');
  assert.equal(h.editor.content, 'v1 prawnik');
  assert.notEqual(h.view().status, 'saved');
  assert.ok(h.view().conflict, 'a visible message instead');
});

test('R3b item 1: an older reload answer arriving last never rolls the window back', async () => {
  const h = harness();
  await h.start();
  const first = h.sync.onRevision(2);
  await tick();
  const second = h.sync.onRevision(3);
  await tick();
  const [older, newer] = [h.fetches.shift()!, h.fetches.shift()];
  if (newer) newer.resolve({ bytes: buf('v3'), docRevision: 3 });
  await tick();
  older.resolve({ bytes: buf('v2'), docRevision: 2 });
  // R3c: loads run one at a time, so the second fetch starts only after the first install.
  for (let i = 0; i < 5; i++) {
    await tick();
    for (const pending of h.fetches.splice(0)) pending.resolve({ bytes: buf('v3'), docRevision: 3 });
  }
  await Promise.all([first, second]);
  assert.equal(h.editor.content, 'v3');
  assert.equal(h.view().revision, 3);
});

test('R3b item 2: after a 409 the download is the editor state at click time, and reload asks before dropping edits', async () => {
  const h = harness();
  await h.start();
  h.type(' A');
  const saving = h.sync.save();
  await tick();
  h.type(' B');
  h.saves.shift()!.answer.resolve({ status: 'stale', docRevision: 2, reason: 'nieaktualna wersja' });
  await saving;
  assert.ok(h.view().conflict);
  assert.equal(str((await h.sync.downloadBytes())!), 'v1 A B');
  h.setConfirm(false);
  const reloaded = await h.sync.reloadFromHub();
  assert.equal(reloaded, false);
  assert.equal(h.confirmations.length, 1);
  assert.equal(h.confirmations[0], RELOAD_CONFIRM_MESSAGE(1));
  assert.deepEqual(h.loaded, []);
  assert.equal(h.editor.content, 'v1 A B');
});

test('R3b item 5: a flush before folio reports the change still saves and names the paragraph (R3c: from the document diff)', async () => {
  const h = harness();
  await h.start();
  h.editor.content += 'x';
  h.editor.pending = true; // folio knows; its debounced onChange has not fired yet
  h.editor.cursor = 'AAAA0007';
  const flushing = h.sync.onFlush('f1');
  await tick();
  assert.equal(h.saves.length, 1, 'the flush saved the pending edit');
  h.editor.pending = false;
  h.saves.shift()!.answer.resolve({ status: 'rejected', docRevision: 1, reason: 'odmowa' });
  await flushing;
  assert.deepEqual(h.acks, [{ flushId: 'f1', pendingParaIds: ['AAAA0007'] }]);
});

test('R3b item 6: the window\'s own doc:revision arriving before its save answer is not a conflict', async () => {
  const h = harness();
  await h.start();
  h.type(' A');
  const saving = h.sync.save();
  await tick();
  const event = h.sync.onRevision(2);
  h.saves.shift()!.answer.resolve({ status: 'applied', docRevision: 2 });
  await Promise.all([saving, event]);
  for (const pending of h.fetches.splice(0)) pending.resolve({ bytes: buf('v1 A'), docRevision: 2 });
  await tick();
  assert.equal(h.view().conflict, null);
  assert.equal(h.view().status, 'saved');
  h.type(' B');
  const next = h.sync.save();
  await tick();
  assert.equal(h.saves.length, 1, 'later autosaves are not blocked');
  h.saves.shift()!.answer.resolve({ status: 'applied', docRevision: 3 });
  await next;
});

test('QA P1-1: after a WebSocket reconnect a newer hub revision is loaded into the page (the doc:revision was lost)', async () => {
  const h = harness();
  await h.start();
  // While the WebSocket was down the hub moved to revision 3; the window still edits revision 1.
  const caught = h.sync.catchUp(3);
  await tick();
  h.fetches.shift()!.resolve({ bytes: buf('v3'), docRevision: 3 });
  assert.equal(await caught, true, 'a load started');
  assert.equal(h.editor.content, 'v3', 'the page shows the hub version');
  assert.equal(h.view().revision, 3);
  assert.equal(h.view().status, 'saved');
  assert.equal(h.sync.currentRevision(), 3, 'the next save is based on the hub revision (no 409)');
});

test('QA P1-1: a reconnect with the same (or an older) hub revision reloads nothing', async () => {
  const h = harness(4);
  await h.start();
  assert.equal(await h.sync.catchUp(4), false);
  assert.equal(await h.sync.catchUp(2), false);
  assert.equal(await h.sync.catchUp(Number.NaN), false);
  assert.equal(h.fetches.length, 0, 'no working copy was fetched');
  assert.deepEqual(h.loaded, []);
});

test('QA P1-1: a reconnect never overwrites unsaved typing: the newer hub revision becomes a visible conflict', async () => {
  const h = harness();
  await h.start();
  h.type(' prawnik');
  assert.equal(await h.sync.catchUp(2), true);
  assert.deepEqual(h.loaded, [], 'nothing installed over the lawyer\'s text');
  assert.equal(h.editor.content, 'v1 prawnik');
  assert.ok(h.view().conflict, 'the conflict is visible');
  assert.equal(h.sync.hasUnsaved(), true);
});

test('P3000: typing hands the view to the window once, not once per key (an unchanged view is not published again)', async () => {
  const views: SyncView[] = [];
  const hub: HubPort = {
    async getWorkingCopy() { return { bytes: buf('v1'), docRevision: 1 }; },
    async editorSave() { return { status: 'applied', docRevision: 2 } as EditorSaveOutcome; },
    ack() {},
  };
  let content = 'v1';
  const editor: EditorPort = {
    async save() { return buf(content); },
    async load(bytes: ArrayBuffer) { content = str(bytes); return content; },
    snapshot() { return content; },
    same(a: unknown, b: unknown) { return a === b; },
  };
  const sync = new FolioSync(hub, { set: () => 0, clear: () => undefined }, (v) => views.push(v), () => false, async () => [], async () => []);
  await sync.initialLoad();
  sync.attach(editor);
  const before = views.length;
  for (const ch of 'abcdefghij') {
    content += ch;
    sync.onEdit();
  }
  const typed = views.slice(before);
  assert.equal(typed.length, 1, 'one view for ten keys');
  assert.equal(typed[0]!.status, 'dirty');
  await sync.save();
  const after = views.slice(before + 1).map((view) => view.status);
  assert.deepEqual(after, ['saving', 'saved'], 'every change of the view is still published');
  assert.equal(views.at(-1)!.revision, 2);
});
