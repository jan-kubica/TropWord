/**
 * Break-it round 1, item 4: the MCP tool `save_working_copy` asked no window to save first (only the propose_* tools did), so
 * typing that was still only in an open window was not in the file. The gate is the one the server installs (live-sync.ts): it
 * sends `editor:flush` to every window of the document and waits for the answers; here a stub plays a window that saves its
 * "typed" text when asked.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { HubEvent } from './hub-types';
import { buildDeterministicDocx } from '../../tests/helpers/r-tc-fixtures';

const LAWYER = 'r.pr. Testowa Prawniczka';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function simpleDocx(): Promise<Buffer> {
  return buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>Kwota wynagrodzenia wynosi pięćset złotych.</w:t></w:r></w:p><w:p><w:r><w:t>Drugi akapit umowy.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
    },
  });
}

async function documentXml(file: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return zip.file('word/document.xml')!.async('string');
}

/** A window that holds unsaved typing: when asked to flush it saves it through editorSave, like the real one. */
async function installTypingWindow(hub: LexDocxHubService, docId: string, typed: string) {
  const calls: Array<{ docId: string; docRevision: number }> = [];
  let typedPending = true;
  hub.setEditorFlushGate(async (id, docRevision) => {
    calls.push({ docId: id, docRevision });
    if (typedPending) {
      const working = await hub.getWorkingCopy(docId);
      const zip = await JSZip.loadAsync(working.bytes);
      const xml = await zip.file('word/document.xml')!.async('string');
      zip.file('word/document.xml', xml.replace('Drugi akapit umowy.', typed));
      const bytes = await zip.generateAsync({ type: 'uint8array' });
      const saved = await hub.editorSave(docId, working.docRevision, bytes);
      assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
      typedPending = false;
    }
    return { flushId: `f${calls.length}`, pendingParaIds: [] };
  });
  return calls;
}

async function openDraft(dir: string) {
  fs.writeFileSync(path.join(dir, 'umowa.docx'), await simpleDocx());
  const hub = new LexDocxHubService(dir, LAWYER);
  const opened = await hub.openDocument('umowa.docx', 'draft');
  const events: HubEvent[] = [];
  hub.subscribe((event) => events.push(event));
  return { hub, opened, events };
}

test('break-it 1.4: save_working_copy asks the windows of the document to save first, then releases them', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi4-'));
  try {
    const { hub, opened, events } = await openDraft(dir);
    const calls = await installTypingWindow(hub, opened.docId, 'Wpisane w oknie B.');
    const saved = await hub.executeMcpTool('save_working_copy', { docId: opened.docId }) as { workingPath: string };
    assert.equal(calls.length, 1, 'the windows were asked to flush');
    assert.equal(calls[0]!.docId, opened.docId);
    assert.match(await documentXml(saved.workingPath), /Wpisane w oknie B\./, 'the typing is in the saved working copy');
    const release = events.find((event) => event.type === 'editor:release');
    assert.ok(release, 'the windows are told the operation ended');
    assert.deepEqual((release as { payload?: { flushId?: string } }).payload, { flushId: 'f1' });
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('break-it 1.4: save_working_copy still works when no window is open', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi4b-'));
  try {
    const { hub, opened } = await openDraft(dir);
    hub.setEditorFlushGate(async () => null);
    const saved = await hub.executeMcpTool('save_working_copy', { docId: opened.docId }) as { workingPath: string };
    assert.ok(fs.existsSync(saved.workingPath));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

