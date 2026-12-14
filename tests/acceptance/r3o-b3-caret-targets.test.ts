/**
 * R3o B3 (Sol review of R3n D3b): the caret refusal must hold for the paragraph the operation really modifies or
 * anchors to, not only for the anchor named in the arguments. Three bypasses: a table-cell alias (`tbl_N.r_R.c_C`
 * without `.p_0`) reaches the first paragraph of the cell; a comment reply (`replyToCommentId`) lands in the parent
 * thread's paragraph whatever `anchorId` it names; an insert after a table (`afterAnchorId: tbl_N`) uses the paragraph
 * right after the table as its reference (folio inserts before it). Same rule for the window's unsaved paragraphs.
 * Synthetic document only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import type { EditorFlushAck } from '../../src/hub/editor-sync';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';

const REPRO: { todo?: string } = {};

async function tableDocx(): Promise<Buffer> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>First clause.</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Inside cell.</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>After table.</w:t></w:r></w:p><w:p><w:r><w:t>Closing clause.</w:t></w:r></w:p><w:sectPr/></w:body></w:document>');
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function setup(engine: (typeof ENGINES)[number]) {
  const c = await openCase(engine, 'r3o-table', LAWYER, await tableDocx());
  const anchors = (await inspect(c)).anchors;
  const byText = (text: string) => {
    const found = anchors.find((a) => a.visibleText.startsWith(text));
    assert.ok(found, text);
    return found;
  };
  const { paraIds } = await c.hub.paraIdMap(c.docId);
  const caretAt = (anchorId: string) => {
    const paraId = paraIds[anchorId];
    assert.ok(paraId, `paraId of ${anchorId}`);
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [], caretParaIds: [paraId] }) as EditorFlushAck);
  };
  const pendingAt = (anchorId: string) => {
    const paraId = paraIds[anchorId];
    assert.ok(paraId, `paraId of ${anchorId}`);
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [paraId] }) as EditorFlushAck);
  };
  const revision = async () => (await c.hub.getWorkingCopy(c.docId)).docRevision;
  return { c, byText, caretAt, pendingAt, revision };
}

for (const engine of ENGINES) {
  test(`[${engine}] R3o B3: a table-cell alias reaches the caret paragraph of the cell and is refused`, REPRO, async (t) => {
    const { c, byText, caretAt, revision } = await setup(engine);
    t.after(c.cleanup);
    const cell = byText('Inside cell');
    assert.match(cell.anchorId, /\.p_0$/);
    const alias = cell.anchorId.replace(/\.p_0$/, '');
    caretAt(cell.anchorId);
    const before = await revision();
    const comment = await call(c, 'propose_comment', { anchorId: alias, quote: 'Inside', body: 'Alias test.' });
    assert.equal(comment.status, 'rejected', comment.reason);
    assert.match(comment.reason ?? '', /kursor/);
    const edit = await call(c, 'propose_edit', { anchorId: alias, oldText: 'Inside', newText: 'Within', reason: 'Test' });
    assert.equal(edit.status, 'rejected', edit.reason);
    assert.match(edit.reason ?? '', /kursor/);
    assert.equal(await revision(), before, 'the document did not change');
    // Another paragraph holds the caret: the alias is open.
    caretAt(byText('First clause').anchorId);
    const open = await call(c, 'propose_comment', { anchorId: alias, quote: 'Inside', body: 'Alias test.' });
    assert.equal(open.status, 'applied', open.reason);
  });

  test(`[${engine}] R3o B3: a comment reply lands in the parent thread's paragraph and is refused there whatever anchorId it names`, REPRO, async (t) => {
    const { c, byText, caretAt, pendingAt, revision } = await setup(engine);
    t.after(c.cleanup);
    const first = byText('First clause');
    const other = byText('Closing clause');
    c.hub.setEditorFlushGate(async () => ({ pendingParaIds: [] }));
    const thread = await call(c, 'propose_comment', { anchorId: first.anchorId, quote: 'First', body: 'Existing thread.' });
    assert.equal(thread.status, 'applied', thread.reason);
    assert.ok(thread.commentId);
    caretAt(first.anchorId);
    const before = await revision();
    const reply = await call(c, 'propose_comment', { anchorId: other.anchorId, replyToCommentId: thread.commentId, body: 'A new reply.' });
    assert.equal(reply.status, 'rejected', reply.reason);
    assert.match(reply.reason ?? '', /kursor/);
    pendingAt(first.anchorId);
    const pending = await call(c, 'propose_comment', { anchorId: other.anchorId, replyToCommentId: thread.commentId, body: 'A new reply.' });
    assert.equal(pending.status, 'rejected', pending.reason);
    assert.match(pending.reason ?? '', /niezapisane poprawki/);
    assert.equal(await revision(), before, 'the document did not change');
    // The caret in the paragraph the reply names (not the thread's): the reply is open.
    caretAt(other.anchorId);
    const open = await call(c, 'propose_comment', { anchorId: other.anchorId, replyToCommentId: thread.commentId, body: 'A new reply.' });
    assert.equal(open.status, 'applied', open.reason);
  });

  test(`[${engine}] R3o B3: an insert after a table is refused when the caret is in the paragraph right after the table (R3p B3b)`, REPRO, async (t) => {
    const { c, byText, caretAt, revision } = await setup(engine);
    t.after(c.cleanup);
    caretAt(byText('After table').anchorId);
    const before = await revision();
    const inserted = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'tbl_0', text: 'New paragraph.', reason: 'Probe.' });
    // R3p B3b (item 2b): folio refuses it: its insert is anchored to the paragraph after the table.
    assert.equal(inserted.status, 'rejected', inserted.reason);
    assert.match(inserted.reason ?? '', /kursor/);
    assert.equal(await revision(), before, 'the document did not change');
    // The caret two paragraphs further: the insert after the table goes through (or fails for its own reason).
    caretAt(byText('Closing clause').anchorId);
    const open = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'tbl_0', text: 'New paragraph.', reason: 'Probe.' });
    assert.doesNotMatch(open.reason ?? '', /kursor/);
  });
}
