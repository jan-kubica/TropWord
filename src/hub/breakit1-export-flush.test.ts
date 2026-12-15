/**
 * Break-it round 1, item 5: the export from one window did not ask the OTHER windows of the same document to save first, so
 * their unsaved typing was missing from `X.klient.docx`, `X.final.docx` and the PDF. The gate is the one the server installs
 * (live-sync.ts); here a stub plays a window that saves its "typed" text when asked.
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

test('break-it 1.5: exporting asks every window of the document to save first (redline, clean and PDF entry)', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi5-'));
  try {
    const { hub, opened, events } = await openDraft(dir);
    const calls = await installTypingWindow(hub, opened.docId, 'Wpisane w oknie B.');
    const redline = await hub.exportForClient(opened.docId, 'redline', LAWYER);
    assert.ok(calls.length >= 1, 'the windows were asked to flush before the export');
    assert.match(await documentXml(path.join(dir, redline.outputFileName)), /Wpisane w oknie B\./, 'the typing of the other window is in the export');
    assert.ok(events.some((event) => event.type === 'editor:release'), 'the windows are released after the export');

    const before = calls.length;
    const clean = await hub.exportForClient(opened.docId, 'clean', LAWYER);
    assert.equal(calls.length, before + 1);
    assert.match(await documentXml(path.join(dir, clean.outputFileName)), /Wpisane w oknie B\./);

    const pdfCallsBefore = calls.length;
    await hub.exportPdf(opened.docId, LAWYER, {});
    assert.equal(calls.length, pdfCallsBefore + 1, 'the PDF export asks the windows too, whatever its result');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('break-it 1.5: an export for a document nobody has open does not wait for a window', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi5b-'));
  try {
    const { hub, opened } = await openDraft(dir);
    hub.setEditorFlushGate(async () => null);
    const started = Date.now();
    await hub.exportForClient(opened.docId, 'redline', LAWYER);
    assert.ok(Date.now() - started < 3000);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
