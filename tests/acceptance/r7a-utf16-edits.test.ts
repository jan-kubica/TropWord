/**
 * R7a-B2: a part of the package stored in UTF-16 that the ENGINE edits (word/document.xml, word/comments.xml, ...) must
 * keep every edit of the session. The folio view (UTF-8 text for parts stored in UTF-16) was applied again at every
 * reopening of the engine from the working bytes, with the view taken when the session was opened: the second save then
 * held the state of the part before the first edit, and the answer of the first call ("applied") was a lie.
 * Synthetic data: a LibreOffice fixture and a Word fixture (komentarz-poi) with their word/*.xml parts rewritten in UTF-16.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, loadParts, occurrenceOf, openCase, partText, reopenCase } from './helpers';

const word = (name: string): Buffer => fs.readFileSync(path.join(import.meta.dirname, '..', 'fixtures', 'word', `${name}.docx`));

/** The package with every part that matches `only` (default: word/*.xml, not the relationships) rewritten in UTF-16 LE with a BOM and a matching declaration. */
async function inUtf16(bytes: Uint8Array, only: RegExp = /^word\/[^/]+\.xml$/): Promise<{ bytes: Buffer; names: string[] }> {
  const zip = await JSZip.loadAsync(bytes);
  const names: string[] = [];
  for (const name of Object.keys(zip.files)) {
    if (!only.test(name)) continue;
    const xml = (await zip.file(name)!.async('string')).replace(/^﻿/, '').replace(/(<\?xml[^>]*encoding=["'])UTF-8(["'])/i, '$1UTF-16$2');
    zip.file(name, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(xml, 'utf16le')]));
    names.push(name);
  }
  return { bytes: Buffer.from(await zip.generateAsync({ type: 'uint8array' })), names };
}

for (const engine of ENGINES) {
  test(`[${engine}] R7a-B2 three comments of the lawyer added one after another in a file whose comments part is UTF-16 are all in the working copy, also after a restart`, async (t) => {
    const { bytes, names } = await inUtf16(word('komentarz-poi'), /^word\/comments[^/]*\.xml$/);
    assert.ok(names.includes('word/comments.xml'));
    const c = await openCase(engine, 'komentarz-poi', LAWYER, bytes);
    t.after(c.cleanup);
    const bodies = ['Pierwsza uwaga.', 'Druga uwaga.', 'Trzecia uwaga.'];
    for (const [index, quote] of ['this', ' is ', 'paragraph'].entries()) {
      const answer = await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: 'p_001', quote, body: bodies[index], category: 'risk' }) as { status: string; reason?: string };
      assert.equal(answer.status, 'applied', `comment ${index + 1}: ${answer.reason}`);
      await c.hub.saveWorkingCopy(c.docId);
      const text = partText(await loadParts(fs.readFileSync(c.workingPath)), 'word/comments.xml').replace(/<[^>]+>/g, '');
      assert.ok(text.includes('comment content'), `after comment ${index + 1}: the foreign comment is there`);
      for (const body of bodies.slice(0, index + 1)) assert.ok(text.includes(body), `after comment ${index + 1}: "${body}" is in the working copy`);
    }
    const restarted = await reopenCase(c);
    const shown = (await inspect(restarted)).comments;
    assert.equal(shown.length, 4, 'after a restart all comments are listed');
    const fourth = await restarted.hub.applyLawyerProposal('propose_comment', { docId: restarted.docId, anchorId: 'p_001', quote: 'comment', body: 'Czwarta uwaga.', category: 'risk' }) as { status: string; reason?: string };
    assert.equal(fourth.status, 'applied', fourth.reason);
    await restarted.hub.saveWorkingCopy(restarted.docId);
    const text = partText(await loadParts(fs.readFileSync(restarted.workingPath)), 'word/comments.xml').replace(/<[^>]+>/g, '');
    for (const body of [...bodies, 'Czwarta uwaga.']) assert.ok(text.includes(body), `after the restart: "${body}" is in the working copy`);
  });

  test(`[${engine}] R7a-B2 three edits one after another in a file whose document part is UTF-16 are all in the working copy, also after a restart`, async (t) => {
    const { bytes } = await inUtf16(fixtureBytes('umowa-lo'));
    const c = await openCase(engine, 'umowa-lo', LAWYER, bytes);
    t.after(c.cleanup);
    const marks = ['(pierwsza zmiana)', '(druga zmiana)', '(trzecia zmiana)'];
    const targets: string[] = [];
    for (const [index, mark] of marks.entries()) {
      const { anchors } = await inspect(c);
      const anchor = anchors.filter((candidate) => /\p{L}{6,}/u.test(candidate.visibleText) && !candidate.hasTrackedChanges)[index * 2];
      const word6 = anchor.visibleText.match(/\p{L}{6,}/u)![0];
      const answer = await call(c, 'propose_edit', { anchorId: anchor.anchorId, ...occurrenceOf(anchor.visibleText, anchor.visibleText.indexOf(word6), word6.length), newText: `${word6} ${mark}`, reason: 'Zmiana testowa.' });
      assert.equal(answer.status, 'applied', `edit ${index + 1}: ${answer.reason}`);
      targets.push(`${word6} ${mark}`);
      await c.hub.saveWorkingCopy(c.docId);
      const text = partText(await loadParts(fs.readFileSync(c.workingPath)), 'word/document.xml').replace(/<[^>]+>/g, '');
      for (const earlier of marks.slice(0, index + 1)) assert.ok(text.includes(earlier.slice(1, -1)), `after edit ${index + 1}: "${earlier}" is in the working copy`);
    }
    const restarted = await reopenCase(c);
    const shown = (await inspect(restarted)).trackedChanges;
    assert.equal(shown.length, 3, 'after a restart all three proposals are listed');
    await restarted.hub.saveWorkingCopy(restarted.docId);
    const text = partText(await loadParts(fs.readFileSync(restarted.workingPath)), 'word/document.xml').replace(/<[^>]+>/g, '');
    for (const mark of marks) assert.ok(text.includes(mark.slice(1, -1)), `after the restart: "${mark}" is in the working copy`);
  });
}
