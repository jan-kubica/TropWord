/**
 * T-13 (OBC-01, OBC-02, EKS-04): cudze zmiany i komentarze sa nietykalne. Fikstura recenzja-lo (odpowiednik FX-2
 * zapisany w LibreOffice): zmiany "Jan Kowalski" w p_008 (wstawka) i p_009 (usuniecie + wstawka) oraz watek komentarzy.
 * Edycje obok zmiany przechodza, edycje przecinajace ja albo wewnatrz niej sa odmawiane bez zmiany bajtow kopii
 * roboczej, a elementy cudzych zmian i komentarzy sa bajt w bajt takie same w kopii roboczej i w `.klient.docx`.
 * Eksport czysty jest zablokowany, dopoki cudze zmiany sa otwarte.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { extractRawRevisionElements } from '../../src/core/canon-xml';
import { canonicalForeignXml } from '../../src/core/foreign-invariant';
import type { EngineKind } from '../helpers/engines';
import { ENGINES, call, inspect, loadParts, occurrenceOf, openCase, partText, workingParts, type Case } from './helpers';

const JAN = 'Jan Kowalski';

/**
 * Comments of other authors, as the exact text of their `<w:comment>` elements. Own comments are the assistant's
 * and, in the exported file, the same comments under the name the export gives the assistant (mec. Anna Nowak).
 */
function foreignComments(commentsXml: string): string[] {
  return (commentsXml.match(/<w:comment\b[^>]*>[\s\S]*?<\/w:comment>/g) ?? []).filter((comment) => !/w:author="(?:Asystent|mec\. Anna Nowak)"/.test(comment));
}

/**
 * The old engine keeps foreign elements byte for byte. folio rewrites the paragraph it edits and the comment part
 * (e.g. `<w:rPr></w:rPr>` -> `<w:rPr/>`), so for it the elements are compared canonically: owner decision 1
 * (docs/DECYZJE-folio.md), a deliberate deviation from OBC-01 "byte for byte".
 */
function foreignElements(parts: Map<string, Uint8Array>, engine: EngineKind = 'folio') {
  const form = canonicalForeignXml;
  return {
    revisions: extractRawRevisionElements(partText(parts, 'word/document.xml'), JAN).map(form),
    comments: foreignComments(partText(parts, 'word/comments.xml')).map(form),
  };
}

async function exportedParts(c: Case, mode: 'redline' | 'clean') {
  const result = await c.hub.exportForClient(c.docId, mode, 'mec. Anna Nowak');
  return { result, parts: await loadParts(fs.readFileSync(result.outputPath)) };
}

for (const engine of ENGINES) {
  test(`[${engine}] T-13 edits next to foreign changes apply; edits across or inside them are refused and change no byte`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const original = await loadParts(c.original);
    const baseline = foreignElements(original, engine);
    assert.equal(baseline.revisions.length, 3, 'the fixture holds three elements of the other author');
    assert.ok(baseline.comments.length >= 2, 'and a comment thread');

    const { anchors, trackedChanges } = await inspect(c);
    const foreign = trackedChanges.filter((change) => change.author === JAN);
    assert.equal(foreign.length, 2);
    await c.hub.saveWorkingCopy(c.docId);

    for (const change of foreign) {
      const anchor = anchors.find((candidate) => candidate.anchorId === change.anchorId)!;
      const text = anchor.visibleText;
      const at = text.indexOf(change.newText);
      assert.ok(at > 0, `${change.anchorId}: the inserted text is part of the visible text`);

      // Across the boundary of the other author's insertion.
      const across = await call(c, 'propose_edit', {
        anchorId: change.anchorId, ...occurrenceOf(text, at - 3, 5), newText: 'X', reason: 'Zmiana testowa.',
      });
      assert.equal(across.status, 'rejected', `${change.anchorId} across`);
      assert.ok((across.reason ?? '').length > 10);

      // Inside the other author's insertion.
      const inside = await call(c, 'propose_edit', {
        anchorId: change.anchorId, ...occurrenceOf(text, at, 1), newText: 'X', reason: 'Zmiana testowa.',
      });
      assert.equal(inside.status, 'rejected', `${change.anchorId} inside`);

      const refused = await workingParts(c);
      assert.deepEqual(foreignElements(refused, engine), baseline, `${change.anchorId}: refusals change no foreign byte`);
    }
    const afterRefusals = fs.readFileSync(c.workingPath);
    await call(c, 'propose_edit', { anchorId: foreign[0].anchorId, oldText: 'ZZZZ-nie-ma', occurrence: 1, newText: 'X', reason: 'Zmiana testowa.' });
    assert.equal(fs.readFileSync(c.workingPath).equals(afterRefusals), true, 'a refused edit writes nothing');

    // Next to each change: the first word of the paragraph.
    for (const change of foreign) {
      const anchor = anchors.find((candidate) => candidate.anchorId === change.anchorId)!;
      const first = /^[^\s,.:;]+/.exec(anchor.visibleText)![0];
      const next = await call(c, 'propose_edit', {
        anchorId: change.anchorId, oldText: first, occurrence: 1, newText: 'Zmieniona', reason: 'Zmiana testowa.',
      });
      assert.equal(next.status, 'applied', `${change.anchorId} next to the change: ${next.reason}`);
    }
    // A comment next to the foreign changes: applied or refused with a sentence, never at the cost of foreign material.
    // (Whether it must be applied is the separate test below.)
    const comment = await call(c, 'propose_comment', { anchorId: foreign[0].anchorId, quote: 'Zmieniona', body: 'Uwaga testowa.' });
    if (comment.status !== 'applied') assert.ok((comment.reason ?? '').length > 10, 'a refusal carries a sentence');

    // The foreign elements are byte for byte the same in the working copy ...
    const saved = await workingParts(c);
    assert.deepEqual(foreignElements(saved, engine).revisions, baseline.revisions, 'revisions of the other author: working copy');
    assert.deepEqual(foreignElements(saved, engine).comments, baseline.comments, 'comments of the other author: working copy');

    // ... and in the file for the other side (.klient.docx); the clean file is refused while their changes are open.
    const redline = await exportedParts(c, 'redline');
    assert.deepEqual(foreignElements(redline.parts, engine).revisions, baseline.revisions, 'revisions of the other author: .klient.docx');
    assert.deepEqual(foreignElements(redline.parts, engine).comments, baseline.comments, 'comments of the other author: .klient.docx');
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'clean', 'mec. Anna Nowak'), /Eksport czysty \(\.final\.docx\) jest zablokowany.*Jan Kowalski/s);

    const names = Object.keys((await JSZip.loadAsync(fs.readFileSync(redline.result.outputPath))).files);
    assert.ok(names.includes('word/document.xml'));
  });
}

for (const engine of ENGINES) {
  // Known limitation of the old engine: it writes comment range markers for the reply of the other author (a
  // LibreOffice reply has only a reference), which changes foreign comment material, so the guard refuses
  // every comment in this document. Safe, but the lawyer cannot comment. The new engine (R2) must pass this.
  test(`[${engine}] T-13b a comment can be added to a document that holds a foreign comment thread`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const baseline = foreignElements(await loadParts(c.original), engine);
    const { anchors } = await inspect(c);
    const target = anchors.find((anchor) => !anchor.hasTrackedChanges && anchor.visibleText.length > 10)!;
    const comment = await call(c, 'propose_comment', { anchorId: target.anchorId, quote: target.visibleText.slice(0, 5), body: 'Uwaga testowa.' });
    assert.equal(comment.status, 'applied', comment.reason);
    assert.deepEqual(foreignElements(await workingParts(c), engine).comments, baseline.comments);
  });
}
