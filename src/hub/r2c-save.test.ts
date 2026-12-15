/**
 * R2c (findings 6 and 7): the file that is renamed into place holds exactly the bytes the guards checked, and a
 * comment resolution that throws leaves no trace in the engine.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { assertWellFormedDocxXml } from './docx-validation';
import { call, ENGINES, inspect, openCase } from '../../tests/acceptance/helpers';

const edit = { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' };

for (const engine of ENGINES) {
  test(`R2c ${engine} (finding 6): bytes read back that differ from the checked bytes are refused, nothing is renamed`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await c.hub.saveWorkingCopy(c.docId);
    const before = fs.readFileSync(c.workingPath);
    // A valid DOCX with another title, written into the temp file between fsync and read-back.
    const zip = await JSZip.loadAsync(c.original);
    const xml = await zip.file('word/document.xml')!.async('string');
    zip.file('word/document.xml', xml.replace('UMOWA O ŚWIADCZENIE', 'UMOWA PODMIENIONA'));
    const other = await zip.generateAsync({ type: 'nodebuffer' });
    const fsync = fs.fsyncSync;
    let swapped = false;
    t.mock.method(fs, 'fsyncSync', (fd: number) => {
      fsync(fd);
      if (swapped) return;
      swapped = true;
      fs.ftruncateSync(fd, 0);
      fs.writeSync(fd, other, 0, other.byteLength, 0);
    });
    const answer = await call(c, 'propose_edit', edit);
    assert.ok(swapped, 'the temp file was swapped');
    assert.equal(answer.status, 'rejected');
    assert.equal(answer.reason, 'Anulowano zapis kopii roboczej. Bajty odczytane z pliku tymczasowego różnią się od bajtów sprawdzonych przez strażników (porównano bajt po bajcie).');
    assert.equal(fs.readFileSync(c.workingPath).equals(before), true, 'the working copy did not change');
    t.mock.restoreAll();
    const anchors = (await inspect(c)).anchors.map((a) => a.visibleText);
    assert.ok(anchors.includes('UMOWA O ŚWIADCZENIE USŁUG'));
    assert.ok(anchors.some((text) => text.startsWith('Wykonawca zobowiązuje')), 'memory is back on the last good bytes');
    assert.equal((await call(c, 'propose_edit', edit)).status, 'applied');
  });
}

test('R2c folio (finding 7): a comment resolution that throws leaves the engine on the last good bytes', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  await c.hub.saveWorkingCopy(c.docId);
  type Reviewer = { resolveComment(id: string, o: { resolved: boolean }): boolean; getComments(): Array<{ id: number; done?: boolean; resolved?: boolean }> };
  const session = (c.hub as unknown as { sessions: Map<string, { reviewer: Reviewer }> }).sessions.get(c.docId)!;
  const reviewer = session.reviewer;
  const resolve = reviewer.resolveComment.bind(reviewer);
  reviewer.resolveComment = (id, options) => {
    resolve(id, options);
    throw new Error('awaria rozwiązywania (test)');
  };
  const thread = (await inspect(c)).comments[0];
  await assert.rejects(() => c.hub.resolveCommentThread(c.docId, thread.id, true), /awaria rozwiązywania/);
  const live = (c.hub as unknown as { sessions: Map<string, { reviewer: Reviewer; projection: { comments: Array<{ id: string; resolved?: boolean }> } }> }).sessions.get(c.docId)!;
  assert.notEqual(live.reviewer, reviewer, 'the engine was reopened from the last good bytes');
  assert.equal(live.projection.comments.find((comment) => comment.id === thread.id)?.resolved, undefined);
  const next = await call(c, 'propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Test.' });
  assert.equal(next.status, 'applied', next.reason);
});

test('perf-1 writeVerifiedCopy guard: still refuses when serialized bytes alter a foreign change or break XML', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  await c.hub.saveWorkingCopy(c.docId);

  // Tamper serialized bytes so a foreign tracked change is removed -> writeVerifiedCopy must NOT short-cut and MUST refuse.
  const session = (c.hub as unknown as { sessions: Map<string, { serialize(): Promise<Uint8Array>; lastGoodBytes: Uint8Array }> }).sessions.get(c.docId)!;
  const origSerialize = session.serialize.bind(session);
  const zip = await JSZip.loadAsync(session.lastGoodBytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const stripped = xml.replace(/<w:ins\b[^>]*>[\s\S]*?<\/w:ins>/, '');
  assert.notEqual(stripped, xml, 'recenzja-lo has a foreign insertion to tamper with');
  zip.file('word/document.xml', stripped);
  const tampered = await zip.generateAsync({ type: 'uint8array' });
  session.serialize = async () => tampered;
  await assert.rejects(
    () => c.hub.saveWorkingCopy(c.docId),
    /nie zastosowano|zmian/i,
    'writeVerifiedCopy must still run foreignViolation and refuse when serialized bytes differ from lastGoodBytes',
  );
  session.serialize = origSerialize;

  // assertWellFormedDocxXml must still refuse malformed XML even when buffer === baseline,
  // and must still catch newly introduced paragraph-container violations against a different baseline.
  const badZip = await JSZip.loadAsync(c.original);
  badZip.file('word/document.xml', '<w:document><w:body><w:p><w:r><w:t>unclosed');
  const badBytes = await badZip.generateAsync({ type: 'uint8array' });
  await assert.rejects(() => assertWellFormedDocxXml(badBytes, badBytes), /niepoprawny składniowo XML/);

  const emptyCellZip = await JSZip.loadAsync(c.original);
  const origDoc = await emptyCellZip.file('word/document.xml')!.async('string');
  emptyCellZip.file('word/document.xml', origDoc.replace('<w:body>', '<w:body><w:tbl><w:tr><w:tc></w:tc></w:tr></w:tbl>'));
  const emptyCellBytes = await emptyCellZip.generateAsync({ type: 'uint8array' });
  // Self-baseline succeeds (caches package as syntactically well-formed)
  await assertWellFormedDocxXml(emptyCellBytes, emptyCellBytes);
  // Different baseline still catches the newly introduced empty table cell
  await assert.rejects(() => assertWellFormedDocxXml(emptyCellBytes, c.original), /word\/document\.xml/);
});
