/**
 * R3p B3 (reviewer of R3o B3): the caret check for assistant operations.
 * 1. Race: the check runs at enqueue time. A propose_edit waiting in the document queue behind a
 *    propose_insert_paragraph can land in the caret paragraph after the anchors shift (folio: p_N is positional).
 *    The check must run inside the serialized execution, against the paragraphs of the current bytes.
 * 2. Overbreadth: (a) a caret in the 2nd paragraph of a table cell does not block an operation on the 1st paragraph
 *    named by its explicit `.p_0` anchor (the cell alias still covers the whole cell); (b) in the ooxml engine an
 *    insert after a table is not refused when the next paragraph (holding the caret) keeps its text and paraId.
 * Synthetic documents only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import type { EditorFlushAck } from '../../src/hub/editor-sync';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';


const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const run = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const para = (id: string, s: string) => `<w:p w14:paraId="${id}">${s}</w:p>`;
const doc = (content: string) => `<w:document xmlns:w="${ns}" xmlns:w14="${w14}"><w:body>${content}<w:sectPr/></w:body></w:document>`;
const first = 'A1000001';
const second = 'A1000002';
const cellTable = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${para('A1000003', run('First cell paragraph.'))}${para('A1000004', run('Second cell paragraph.'))}</w:tc></w:tr></w:tbl>`;

async function minimalBytes(xml: string): Promise<Buffer> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', xml.replace(/ w14:paraId="[^"]+"/g, ''));
  return zip.generateAsync({ type: 'nodebuffer' });
}

for (const engine of ENGINES) {
  test(`[${engine}] R3p B3 overbreadth: the explicit first cell paragraph is open when the caret is in the second one, the alias is not`, async (t) => {
      const c = await openCase(engine, 'probe', LAWYER, await minimalBytes(doc(para(first, run('First body.')) + cellTable + para(second, run('After table.')))));
      t.after(c.cleanup);
      const anchors = (await inspect(c)).anchors;
      const target = anchors.find((a) => a.visibleText.startsWith('First cell'));
      const other = anchors.find((a) => a.visibleText.startsWith('Second cell'));
      assert.ok(target && other);
      const { paraIds } = await c.hub.paraIdMap(c.docId);
      c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [], caretParaIds: [paraIds[other.anchorId]] }) as EditorFlushAck);
      const request = { quote: 'First cell', body: 'Comment on first cell paragraph.' };
      const aliased = await call(c, 'propose_comment', { anchorId: target.anchorId.replace(/\.p_0$/, ''), ...request });
      assert.equal(aliased.status, 'rejected', aliased.reason);
      assert.match(aliased.reason ?? '', /kursor/);
      const explicit = await call(c, 'propose_comment', { anchorId: target.anchorId, ...request });
      assert.equal(explicit.status, 'applied', explicit.reason);
  });
}

for (const engine of ENGINES) {
  test(`[${engine}] R3p B3 race: an edit queued behind an insert before the caret paragraph does not land in it`, async (t) => {
    const c = await openCase(engine, 'probe', LAWYER, await minimalBytes(doc(para(first, run('Opening clause.')) + para(second, run('Caret duplicate word.')) + para('A1000005', run('Other duplicate word.')))));
    t.after(c.cleanup);
    const a = (await inspect(c)).anchors;
    assert.equal(a.length, 3);
    const ids = (await c.hub.paraIdMap(c.docId)).paraIds;
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [], caretParaIds: [ids[a[1].anchorId]] }) as EditorFlushAck);
    // Hold the document queue so both operations are waiting in it when it is released.
    // The document queue is private to the hub: the test reads and wraps it to count the queued operations.
    type Queue = <T>(docId: string, task: () => Promise<T>) => Promise<T>;
    const hub = c.hub as unknown as { enqueueForDoc: Queue };
    const queue = hub.enqueueForDoc.bind(c.hub);
    let unblock: () => void = () => undefined;
    let ready: () => void = () => undefined;
    const wait = new Promise<void>((resolve) => { unblock = resolve; });
    const queued = new Promise<void>((resolve) => { ready = resolve; });
    const barrier = queue(c.docId, () => wait);
    let count = 0;
    hub.enqueueForDoc = <T>(id: string, fn: () => Promise<T>) => {
      const out = queue(id, fn);
      if (++count === 2) ready();
      return out;
    };
    const insertion = call(c, 'propose_insert_paragraph', { afterAnchorId: a[0].anchorId, text: 'New paragraph.', reason: 'Test' });
    const edit = call(c, 'propose_edit', { anchorId: a[2].anchorId, oldText: 'duplicate', newText: 'changed', reason: 'Test' });
    let waitHandle: NodeJS.Timeout | undefined;
    try {
      await Promise.race([queued, new Promise((_, reject) => { waitHandle = setTimeout(() => reject(new Error('operations did not queue')), 1500); })]);
    } finally {
      clearTimeout(waitHandle);
      unblock();
    }
    await barrier;
    const [inserted, edited] = await Promise.all([insertion, edit]);
    assert.equal(inserted.status, 'applied', inserted.reason);
    const rows = (await inspect(c)).anchors.map((row) => row.visibleText);
    assert.ok(rows.includes('Caret duplicate word.'), JSON.stringify(rows));
    assert.ok(!rows.some((text) => text.includes('Caret changed word.')), JSON.stringify(rows));
    if (edited.status === 'applied') {
      assert.ok(rows.includes('Other changed word.'), JSON.stringify(rows));
    } else {
      assert.equal(edited.status, 'rejected', edited.reason);
      assert.match(edited.reason ?? '', /kursor/);
    }
  });
}

