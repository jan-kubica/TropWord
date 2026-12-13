/**
 * R3c items 1, 2, 4 (Sol's review of R3b): the window's state machine with a fake editor whose load is slow
 * (as folio's async loadDocumentBuffer), a fake hub and fake timers. The fake document is "id=text|id=text".
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { FolioSync, type EditorPort, type HubPort, type SyncView } from './folio-sync';
import { docxDirtyParagraphs } from './dirty-paragraphs';
import { withParaIds } from '../core/para-ids';
import JSZip from 'jszip';
import fs from 'node:fs';
import type { EditorSaveOutcome } from '../api/hub-client';

interface Deferred<T> { promise: Promise<T>; resolve(value: T): void }
function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((r) => { resolve = r; });
  return { promise, resolve };
}
const tick = async (n = 3) => { for (let i = 0; i < n; i++) await new Promise((resolve) => setImmediate(resolve)); };
const buf = (text: string) => new TextEncoder().encode(text).buffer as ArrayBuffer;
const str = (bytes: ArrayBuffer) => new TextDecoder().decode(bytes);

/** Paragraphs that differ between two fake documents. */
async function fakeDirtyParagraphs(current: ArrayBuffer, saved: ArrayBuffer): Promise<string[] | null> {
  const parse = (bytes: ArrayBuffer) => new Map(str(bytes).split('|').map((p) => p.split('=') as [string, string]));
  const [a, b] = [parse(current), parse(saved)];
  return [...new Set([...a.keys(), ...b.keys()])].filter((id) => a.get(id) !== b.get(id));
}

type Ctor = new (...args: unknown[]) => FolioSync;

function harness(options: { loadMode?: 'parse-then-install' | 'install-then-settle'; dirty?: typeof fakeDirtyParagraphs; ignoresBlock?: boolean } = {}) {
  const fetches: Array<Deferred<{ bytes: ArrayBuffer; docRevision: number }>> = [];
  const saves: Array<{ base: number; bytes: string; answer: Deferred<EditorSaveOutcome> }> = [];
  const acks: Array<{ flushId: string; pending: unknown }> = [];
  const gates: Array<Deferred<void>> = [];
  let blocked = false;
  let confirmAnswer = false;
  const editor = {
    content: 'P1=v1|P2=w1',
    pending: false,
    cursor: 'P1' as string | null,
    async save() { return buf(editor.content); },
    /** Like the component: editing is off from the call until the new content is shown; returns its snapshot. */
    async load(bytes: ArrayBuffer) {
      const gate = deferred<void>();
      gates.push(gate);
      blocked = true;
      let installed: string;
      if (options.loadMode === 'install-then-settle') {
        editor.content = str(bytes);
        installed = editor.content;
        await gate.promise;
      } else {
        await gate.promise;
        editor.content = str(bytes);
        installed = editor.content;
      }
      blocked = false;
      return installed;
    },
    /** R3d: the content snapshot is the document itself. */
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
    ack(flushId: string, pending: unknown) { acks.push({ flushId, pending }); },
  } as HubPort;
  let view: SyncView = { status: 'saved', conflict: null, revision: 0 };
  const sync = new (FolioSync as unknown as Ctor)(hub, { set: () => 0, clear: () => undefined }, (v: SyncView) => { view = v; },
    () => confirmAnswer, options.dirty ?? fakeDirtyParagraphs, async () => []); // R3f: the fake bytes are not a package
  return {
    sync, editor, fetches, saves, acks, gates,
    view: () => view,
    setConfirm: (value: boolean) => { confirmAnswer = value; },
    async start() {
      const first = sync.initialLoad();
      fetches.shift()!.resolve({ bytes: buf('P1=v1|P2=w1'), docRevision: 1 });
      await first;
      sync.attach(editor as unknown as EditorPort);
    },
    /** A keystroke in paragraph `id`; false when the editor refused it (input blocked while bytes are installed). */
    type(text: string, id = 'P1'): boolean {
      if (blocked && !options.ignoresBlock) return false;
      editor.content = editor.content.split('|').map((p) => (p.startsWith(`${id}=`) ? p + text : p)).join('|');
      editor.cursor = id;
      sync.onEdit();
      return true;
    },
  };
}

test('R3c item 1 (repro A): typing while the editor installs a revision (installed, still settling) is kept, never reported as saved', async () => {
  const h = harness({ loadMode: 'install-then-settle' });
  await h.start();
  const reload = h.sync.onRevision(2);
  await tick();
  h.fetches.shift()!.resolve({ bytes: buf('P1=v2|P2=w1'), docRevision: 2 });
  await tick();
  assert.equal(h.gates.length, 1, 'the editor is installing');
  const typed = h.type(' prawnik');
  h.gates.shift()!.resolve();
  await tick();
  if (typed) {
    assert.match(h.editor.content, / prawnik/, 'the typed text is in the window');
    assert.notEqual(h.view().status, 'saved');
    // The window keeps its state and saves it on the old base: the hub answers 409 and the window shows the conflict.
    const save = h.saves.shift();
    assert.ok(save, 'the window saves its state');
    assert.equal(save.base, 1);
    save.answer.resolve({ status: 'stale', docRevision: 2, reason: 'nieaktualna wersja' });
    await reload;
    await tick();
    assert.ok(h.view().conflict);
  }
  await reload;
});

test('R3c item 1 (repro A): typing while folio parses the new bytes is refused by the editor or kept, never silently dropped', async () => {
  const h = harness({ loadMode: 'parse-then-install' });
  await h.start();
  const reload = h.sync.onRevision(2);
  await tick();
  h.fetches.shift()!.resolve({ bytes: buf('P1=v2|P2=w1'), docRevision: 2 });
  await tick();
  const typed = h.type(' prawnik');
  await tick();
  for (const gate of h.gates.splice(0)) gate.resolve();
  await tick();
  for (const pending of h.fetches.splice(0)) pending.resolve({ bytes: buf('P1=v2|P2=w1'), docRevision: 2 });
  for (const gate of h.gates.splice(0)) gate.resolve();
  await reload;
  await tick();
  if (typed) {
    assert.match(h.editor.content, / prawnik/, 'accepted typing is not dropped');
    assert.notEqual(h.view().status, 'saved');
  } else {
    assert.equal(h.editor.content, 'P1=v2|P2=w1');
    assert.equal(h.view().status, 'saved');
  }
  assert.equal(typed, false, 'the editor refuses input while it installs bytes');
});

test('R3c item 1 (repro B): typing after confirming "Wczytaj wersję z Hubu" aborts the reload and keeps the text', async () => {
  const h = harness();
  await h.start();
  h.type(' A');
  const saving = h.sync.save();
  await tick();
  h.saves.shift()!.answer.resolve({ status: 'stale', docRevision: 2, reason: 'nieaktualna wersja' });
  await saving;
  h.setConfirm(true);
  const reload = h.sync.reloadFromHub();
  await tick();
  h.type(' B');
  h.fetches.shift()?.resolve({ bytes: buf('P1=v2|P2=w1'), docRevision: 2 });
  await tick();
  for (const gate of h.gates) gate.resolve();
  const loaded = await reload;
  await tick();
  assert.equal(loaded, false);
  assert.equal(h.editor.content, 'P1=v1 A B|P2=w1');
  assert.match(h.view().conflict?.reason ?? '', /po potwierdzeniu/);
});

test('R3c item 2: a superseded load never sets the base revision; the editor and the next save agree', async () => {
  const h = harness();
  await h.start();
  const first = h.sync.onRevision(2);
  await tick();
  h.fetches.shift()!.resolve({ bytes: buf('P1=v2|P2=w1'), docRevision: 2 });
  await tick();
  const second = h.sync.onRevision(3);
  await tick();
  // The hub is at 3 now: every fetch from here on answers revision 3.
  for (const pending of h.fetches.splice(0)) pending.resolve({ bytes: buf('P1=v3|P2=w1'), docRevision: 3 });
  await tick();
  for (const gate of h.gates.splice(0).reverse()) { gate.resolve(); await tick(); }
  for (let i = 0; i < 5; i++) {
    for (const pending of h.fetches.splice(0)) pending.resolve({ bytes: buf('P1=v3|P2=w1'), docRevision: 3 });
    for (const gate of h.gates.splice(0)) gate.resolve();
    await tick();
  }
  await Promise.all([first, second]);
  assert.equal(h.editor.content, 'P1=v3|P2=w1');
  assert.equal(h.view().revision, 3);
  h.type(' x');
  const save = h.sync.save();
  await tick();
  assert.equal(h.saves[0]?.base, 3, 'the next save uses the revision the editor shows');
  h.saves.shift()!.answer.resolve({ status: 'applied', docRevision: 4 });
  await save;
});

test('R3c item 4: after a refused save in P1 and new typing in P2 before the debounce, the flush names both', async () => {
  const h = harness();
  await h.start();
  h.type(' A', 'P1');
  const saving = h.sync.save();
  await tick();
  h.saves.shift()!.answer.resolve({ status: 'rejected', docRevision: 1, reason: 'odmowa' });
  await saving;
  // The lawyer types in P2; folio knows (hasPendingChanges) but its debounced onChange has not fired.
  h.editor.content = h.editor.content.replace('P2=w1', 'P2=w1 B');
  h.editor.pending = true;
  h.editor.cursor = 'P1';
  const flushing = h.sync.onFlush('f1');
  await tick();
  // QA R4: a refusal no longer blocks the window for good; the new content (P2) is sent again, and refused again here.
  assert.equal(h.saves.length, 1, 'the new content is saved again after the refusal');
  h.saves.shift()!.answer.resolve({ status: 'rejected', docRevision: 1, reason: 'odmowa' });
  await flushing;
  assert.deepEqual(h.acks, [{ flushId: 'f1', pending: ['P1', 'P2'] }]);
});

test('R3c item 4: a refused save with no cursor paragraph still names the dirty paragraph', async () => {
  const h = harness();
  await h.start();
  h.editor.cursor = null;
  h.editor.content = h.editor.content.replace('P1=v1', 'P1=v1 A');
  h.sync.onEdit();
  const flushing = h.sync.onFlush('f1');
  await tick();
  h.saves.shift()!.answer.resolve({ status: 'rejected', docRevision: 1, reason: 'odmowa' });
  await flushing;
  assert.deepEqual(h.acks, [{ flushId: 'f1', pending: ['P1'] }]);
});

test('R3c item 1: input that slips into the editor after the bytes are installed is kept; the window saves on the old base and shows the 409', async () => {
  const h = harness({ loadMode: 'install-then-settle', ignoresBlock: true });
  await h.start();
  const reload = h.sync.onRevision(2);
  await tick();
  h.fetches.shift()!.resolve({ bytes: buf('P1=v2|P2=w1'), docRevision: 2 });
  await tick();
  assert.equal(h.type(' prawnik'), true);
  h.gates.shift()!.resolve();
  await reload;
  await tick();
  assert.equal(h.editor.content, 'P1=v2 prawnik|P2=w1', 'the window keeps what it shows');
  assert.notEqual(h.view().status, 'saved');
  assert.equal(h.view().revision, 1, 'the base revision is not the installed one');
  const save = h.saves.shift();
  assert.ok(save, 'the window saves what it shows');
  assert.equal(save.base, 1);
  save.answer.resolve({ status: 'stale', docRevision: 2, reason: 'nieaktualna wersja (409)' });
  await tick();
  assert.equal(h.view().conflict?.reason, 'nieaktualna wersja (409)');
});

test('R3c item 1: a confirmed reload discards the edits that existed at the confirmation and installs the hub version', async () => {
  const h = harness();
  await h.start();
  h.type(' A');
  h.setConfirm(true);
  const reload = h.sync.reloadFromHub();
  await tick();
  h.fetches.shift()!.resolve({ bytes: buf('P1=v2|P2=w1'), docRevision: 2 });
  await tick();
  for (const gate of h.gates.splice(0)) gate.resolve();
  assert.equal(await reload, true);
  assert.equal(h.editor.content, 'P1=v2|P2=w1');
  assert.equal(h.view().status, 'saved');
  assert.equal(h.view().revision, 2);
});

test('R3c item 4: when the dirty paragraphs cannot be computed the acknowledgement says unknown, never an empty list', async () => {
  const h = harness({ dirty: async () => null });
  await h.start();
  h.type(' A');
  const flushing = h.sync.onFlush('f1');
  await tick();
  h.saves.shift()!.answer.resolve({ status: 'rejected', docRevision: 1, reason: 'odmowa' });
  await flushing;
  assert.deepEqual(h.acks, [{ flushId: 'f1', pending: 'unknown' }]);
});

test('R3c item 4: the real .docx diff names exactly the edited paragraphs and nothing for the same bytes', async () => {
  const bytes = await withParaIds(fs.readFileSync('tests/fixtures/edytor/umowa-lo.docx'));
  const original = bytes.slice().buffer as ArrayBuffer;
  assert.deepEqual(await docxDirtyParagraphs(original, original), []);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const at = xml.indexOf('Termin płatności');
  const open = xml.slice(xml.lastIndexOf('<w:p ', at), at);
  const paraId = /w14:paraId="([0-9A-F]+)"/.exec(open)![1];
  zip.file('word/document.xml', xml.replace('Termin płatności', 'Termin zapłaty').replace(/ w:rsidR="[^"]*"/g, ''));
  const edited = await zip.generateAsync({ type: 'arraybuffer' });
  assert.deepEqual(await docxDirtyParagraphs(edited, original), [paraId]);
  assert.equal(await docxDirtyParagraphs(new TextEncoder().encode('nie docx').buffer as ArrayBuffer, original), null);
});

test('R3c item 1: folio\'s late onChange for typing made before the confirmation does not abort the confirmed reload', async () => {
  const h = harness();
  await h.start();
  h.type(' A');
  h.setConfirm(true);
  const reload = h.sync.reloadFromHub();
  await tick();
  h.sync.onEditorChange(); // the debounced report of " A", typed before the confirmation
  h.fetches.shift()!.resolve({ bytes: buf('P1=v2|P2=w1'), docRevision: 2 });
  await tick();
  for (const gate of h.gates.splice(0)) gate.resolve();
  assert.equal(await reload, true);
  assert.equal(h.editor.content, 'P1=v2|P2=w1');
  assert.equal(h.view().conflict, null);
});


test('R3d flush: typing in another paragraph while the flush diff is computed is not left out of the acknowledgement', async () => {
  const paused = deferred<void>();
  let calls = 0;
  const h = harness({
    dirty: async (current, saved) => {
      calls += 1;
      if (calls === 1) await paused.promise;
      return fakeDirtyParagraphs(current, saved);
    },
  });
  await h.start();
  h.type(' A', 'P1');
  const saving = h.sync.save();
  await tick();
  h.saves.shift()!.answer.resolve({ status: 'rejected', docRevision: 1, reason: 'odmowa' });
  await saving;
  const flushing = h.sync.onFlush('f1');
  await tick();
  // The diff is running; the lawyer types in P2 (no signal reaches the window yet).
  h.editor.content = h.editor.content.replace('P2=w1', 'P2=w1 B');
  paused.resolve();
  await flushing;
  const pending = h.acks[0]?.pending;
  assert.ok(pending === 'unknown' || (Array.isArray(pending) && pending.includes('P1') && pending.includes('P2')), JSON.stringify(pending));
});

test('R3d flush: text after an inline text box in the same paragraph is seen by the diff', async () => {
  const doc = (after: string) => `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>`
    + '<w:p w14:paraId="1000000A"><w:r><w:t>Przed ramką </w:t></w:r><w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p w14:paraId="1000000B"><w:r><w:t>W ramce</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>'
    + `<w:r><w:t>${after}</w:t></w:r></w:p><w:p w14:paraId="1000000C"><w:r><w:t>Następny</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`;
  const pack = async (xml: string) => {
    const zip = new JSZip();
    zip.file('word/document.xml', xml);
    return zip.generateAsync({ type: 'arraybuffer' });
  };
  const dirty = await docxDirtyParagraphs(await pack(doc('po ramce zmienione')), await pack(doc('po ramce')));
  assert.deepEqual(dirty, ['1000000A']);
});

test('QA R4: after a refused save, returning to the hub content clears the refusal, and other content saves again', async () => {
  const h = harness();
  await h.start();
  const original = h.editor.content;
  h.type(' A', 'P1');
  const saving = h.sync.save();
  await tick();
  h.saves.shift()!.answer.resolve({ status: 'rejected', docRevision: 1, reason: 'odmowa' });
  await saving;
  // The very content the hub refused is not resent.
  await h.sync.save();
  assert.equal(h.saves.length, 0, 'the refused content is not sent again');
  // Undo back to the hub content: the refusal is gone and the status is saved.
  h.editor.content = original;
  await h.sync.save();
  assert.equal(h.saves.length, 0);
  assert.equal(h.view().conflict ?? null, null, 'no refusal left once the content equals the hub');
  assert.equal(h.view().status, 'saved');
  // New typing elsewhere is saved.
  h.type(' B', 'P2');
  const next = h.sync.save();
  await tick();
  assert.equal(h.saves.length, 1, 'new content goes to the hub');
  h.saves.shift()!.answer.resolve({ status: 'applied', docRevision: 2 });
  await next;
  assert.equal(h.view().status, 'saved');
});
