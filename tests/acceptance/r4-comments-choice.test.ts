/**
 * T-15 (KOM-05, A24): komentarze Asystenta sa domyslnie wewnetrzne. Eksport ze zmianami zostawia je w pliku tylko wtedy,
 * gdy prawnik tak wybierze (`assistantComments: 'include'`); hub honoruje wybor, raport podaje liczbe komentarzy, a snapshot
 * (inspect_document) liczbe komentarzy Asystenta, ktora ekran eksportu pokazuje przed klikniem. Komentarze innych
 * autorow zostaja zawsze, bajt w bajt (kanonicznie na folio).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { canonicalForeignXml } from '../../src/core/foreign-invariant';
import { ENGINES, LAWYER, call, inspect, loadParts, openCase, partText, type Case } from './helpers';

const NAME = 'mec. Anna Nowak';

async function withTwoComments(c: Case): Promise<void> {
  const { anchors } = await inspect(c);
  for (const [index, anchor] of anchors.slice(0, 2).entries()) {
    const answer = await call(c, 'propose_comment', {
      anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: `Strategia: ustąpić przy 15% (${index + 1}).`, category: 'risk',
    });
    assert.equal(answer.status, 'applied', answer.reason);
  }
}

const commentCount = (xml: string): number => (xml.match(/<w:comment\b/g) ?? []).length;

for (const engine of ENGINES) {
  test(`[${engine}] T-15 the assistant comments stay internal by default and go out only on the lawyer's choice`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await withTwoComments(c);
    const lists = await inspect(c) as unknown as { assistantComments?: number };
    assert.equal(lists.assistantComments, 2, 'the snapshot counts the comments the export would send');

    const internal = await c.hub.exportForClient(c.docId, 'redline', NAME);
    const internalParts = await loadParts(fs.readFileSync(internal.outputPath));
    assert.equal(commentCount(partText(internalParts, 'word/comments.xml')), 0, 'no assistant comment in comments.xml');
    assert.doesNotMatch(partText(internalParts, 'word/document.xml'), /commentRangeStart|commentRangeEnd|commentReference/);
    assert.doesNotMatch(partText(internalParts, 'word/document.xml'), /Strategia/);
    assert.equal(internal.assistantCommentsExcluded, 2);
    assert.equal(internal.assistantCommentsIncluded, 0);

    const shared = await c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' });
    const sharedParts = await loadParts(fs.readFileSync(shared.outputPath));
    assert.equal(commentCount(partText(sharedParts, 'word/comments.xml')), 2);
    assert.match(partText(sharedParts, 'word/comments.xml'), new RegExp(`w:author="${NAME}"`));
    assert.doesNotMatch(partText(sharedParts, 'word/comments.xml'), /w:author="Asystent"/);
    assert.equal((partText(sharedParts, 'word/document.xml').match(/<w:commentReference\b/g) ?? []).length, 2);
    assert.equal(shared.assistantCommentsIncluded, 2);
    assert.equal(shared.assistantCommentsExcluded, 0);

    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'tak' as never }), /include lub exclude/);
    const working = await loadParts(fs.readFileSync(c.workingPath));
    assert.equal(commentCount(partText(working, 'word/comments.xml')), 2, 'the working copy keeps the comments whatever the export did');
  });

  test(`[${engine}] T-15 an export without the assistant comments keeps the comments of the other author and the thread`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const before = await loadParts(c.original);
    const foreign = (xml: string) => (xml.match(/<w:comment\b[^>]*>[\s\S]*?<\/w:comment>/g) ?? []).map(canonicalForeignXml);
    const baseline = foreign(partText(before, 'word/comments.xml'));
    assert.ok(baseline.length >= 2);
    await withTwoComments(c);
    const excluded = await c.hub.exportForClient(c.docId, 'redline', NAME);
    const parts = await loadParts(fs.readFileSync(excluded.outputPath));
    assert.deepEqual(foreign(partText(parts, 'word/comments.xml')), baseline, 'the foreign comments are as in the original');
    assert.match(partText(parts, 'word/commentsExtended.xml'), /paraIdParent/, 'the thread of the other author is intact');
    assert.equal(excluded.assistantCommentsExcluded, 2);
  });

  test(`[${engine}] T-15 a file without assistant comments reports none and writes the same file for both choices`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const lists = await inspect(c) as unknown as { assistantComments?: number };
    assert.equal(lists.assistantComments, 0);
    const result = await c.hub.exportForClient(c.docId, 'redline', LAWYER);
    assert.equal(result.assistantCommentsExcluded, 0);
    assert.equal(result.assistantCommentsIncluded, 0);
  });
}
