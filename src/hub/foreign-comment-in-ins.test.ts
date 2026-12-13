/**
 * A foreign comment whose range starts INSIDE the same author's insertion (Word writes this when the other side types
 * new text and comments on part of it): `<w:ins A><w:r>…</w:r><w:commentRangeStart/><w:r>…</w:r></w:ins>
 * <w:commentRangeEnd/>`. Deciding that insertion (accept: the markup is unwrapped; reject: its text goes away) may
 * move or unwrap the comment markers that lived inside it, but the comment (text, author, date) and what it covers
 * among the remaining text must stay; everything else of foreign comments stays protected.
 * Also: a comment that covers a paragraph the same author deleted (text and mark): accepting the deletion joins the
 * paragraph with the next one, which carries the markers on. Synthetic data only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { DocumentSnapshot } from '../core/types';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const lawyer = 'Mecenas Testowy';
const anna = 'Anna Kawka';
const bob = 'Bartosz Nowak';
const when = '2017-02-20T12:24:00Z';
const commentDate = '2017-02-20T12:26:00Z';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (id: number, content: string, author = anna) => `<w:ins w:id="${id}" w:author="${author}" w:date="${when}">${content}</w:ins>`;
const del = (id: number, text: string, author = anna) => `<w:del w:id="${id}" w:author="${author}" w:date="${when}"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const reference = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const comment = (id: number, text: string, author = anna) =>
  `<w:comment w:id="${id}" w:author="${author}" w:date="${commentDate}" w:initials="AK"><w:p><w:r><w:annotationRef/></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
const plain = (text: string, id: string) => `<w:p w14:paraId="${id}">${run(text)}</w:p>`;

/** The insertion holds the start of comment 16; the end and the reference mark follow it, as in Word's own files. */
const variants: Array<{ label: string; paragraph: string; rangeText: string; first: string }> = [
  {
    label: 'start inside the insertion, end after it, reference in its own insertion (Word)',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}`)}<w:commentRangeEnd w:id="16"/>${ins(17, reference(16))}${ins(18, run(' jakość'))}${run(' i inne.')}</w:p>`,
    rangeText: 'w sposób zabezpieczający',
    first: 'w sposób',
  },
  {
    label: 'start inside the insertion, end after it, reference as a plain run',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}`)}<w:commentRangeEnd w:id="16"/>${reference(16)}${run(' i inne.')}</w:p>`,
    rangeText: 'w sposób zabezpieczający',
    first: 'w sposób',
  },
  {
    label: 'whole range inside one insertion',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}<w:commentRangeEnd w:id="16"/>${reference(16)}`)}${run(' i inne.')}</w:p>`,
    rangeText: 'w sposób zabezpieczający',
    first: 'w sposób',
  },
  {
    label: 'start inside the insertion after a deletion by the same author',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${del(14, 'stare ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}`)}<w:commentRangeEnd w:id="16"/>${ins(17, reference(16))}${run(' i inne.')}</w:p>`,
    rangeText: 'w sposób zabezpieczający',
    first: 'w sposób',
  },
  {
    label: 'start inside the insertion, range goes on over original text',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run('nowy ')}<w:commentRangeStart w:id="16"/>${run('dopisek')}`)}${run(' stary tekst')}<w:commentRangeEnd w:id="16"/>${reference(16)}${run(' i inne.')}</w:p>`,
    rangeText: 'dopisek stary tekst',
    first: 'nowy',
  },
];

/** Bartosz's own insertion and comment in another paragraph: they must stay byte for byte through every decision on Anna's changes. */
const bobParagraph = `<w:p w14:paraId="00000040">${run('Zdanie ')}<w:commentRangeStart w:id="30"/>${ins(31, run('cudzy dopisek'), bob)}<w:commentRangeEnd w:id="30"/>${reference(30)}${run(' końca.')}</w:p>`;

async function open(t: TestContext, engine: 'folio' | 'ooxml', paragraph: string, extraParagraph = '') {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-comment-in-ins-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${plain('Tytuł umowy', '00000010')}${paragraph}${plain('Ostatni akapit.', '00000030')}${extraParagraph}</w:body></w:document>`);
  zip.file('word/comments.xml', `<w:comments ${NS}>${comment(16, 'Czy to wystarczy?')}${extraParagraph ? comment(30, 'Uwaga Bartosza', bob) : ''}</w:comments>`);
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, lawyer, engine);
  const opened = await hub.openDocument('Umowa.docx');
  return { dir, hub, docId: opened.docId, snapshot: opened.snapshot };
}

const inspect = async (hub: LexDocxHubService, docId: string) => await hub.executeMcpTool('inspect_document', { docId }) as DocumentSnapshot;

async function workingParts(hub: LexDocxHubService, docId: string) {
  const zip = await JSZip.loadAsync((await hub.getWorkingCopy(docId)).bytes);
  return { document: await zip.file('word/document.xml')!.async('string'), comments: await zip.file('word/comments.xml')!.async('string') };
}

/** The characters between the range markers of a comment (deleted text included: it is what the range covers in the file). */
function commentRangeText(documentXml: string, id: string): string {
  const start = documentXml.search(new RegExp(`<w:commentRangeStart\\b[^>]*w:id="${id}"`));
  const end = documentXml.search(new RegExp(`<w:commentRangeEnd\\b[^>]*w:id="${id}"`));
  assert.ok(start >= 0 && end > start, `comment ${id} keeps its range markers in order`);
  return [...documentXml.slice(start, end).matchAll(/<w:(?:t|delText)(?:\s[^>]*)?>([^<]*)<\/w:(?:t|delText)>/g)].map((m) => m[1]).join('');
}

function assertCommentIntact(parts: { document: string; comments: string }, label: string) {
  const element = parts.comments.match(/<w:comment\b[^>]*w:id="16"[^>]*>/)?.[0] ?? '';
  assert.ok(element.includes(`w:author="${anna}"`) && element.includes(`w:date="${commentDate}"`), `${label}: comment author and date`);
  assert.ok(parts.comments.includes('Czy to wystarczy?'), `${label}: comment text`);
  assert.equal([...parts.document.matchAll(/<w:commentRangeStart\b[^>]*w:id="16"/g)].length, 1, `${label}: one start`);
  assert.equal([...parts.document.matchAll(/<w:commentRangeEnd\b[^>]*w:id="16"/g)].length, 1, `${label}: one end`);
  assert.equal([...parts.document.matchAll(/<w:commentReference\b[^>]*w:id="16"/g)].length, 1, `${label}: one reference`);
}

/** Bartosz's insertion and the markers of his comment, as written: the exact bytes; his comment itself unchanged. */
function assertBartoszUntouched(parts: { document: string; comments: string }, label: string) {
  assert.ok(parts.document.includes(ins(31, run('cudzy dopisek'), bob)), `${label}: his insertion is byte for byte`);
  for (const marker of ['<w:commentRangeStart w:id="30"/>', '<w:commentRangeEnd w:id="30"/>', reference(30)]) {
    assert.ok(parts.document.includes(marker), `${label}: ${marker}`);
  }
  // folio writes comments.xml again (its own serialization); the comment itself is the same one
  const element = parts.comments.match(/<w:comment\b[^>]*w:id="30"[^>]*>/)?.[0] ?? '';
  assert.ok(element.includes(`w:author="${bob}"`) && element.includes(`w:date="${commentDate}"`) && parts.comments.includes('Uwaga Bartosza'), `${label}: his comment`);
}

for (const engine of ['folio', 'ooxml'] as const) {
  for (const variant of variants) {
    const label = `[${engine}] ${variant.label}`;

    test(`${label}: the comment is anchored to the paragraph where its range starts, with that paragraph's text`, async (t) => {
      const { snapshot } = await open(t, engine, variant.paragraph);
      const found = snapshot.comments.find((c) => c.author === anna);
      assert.ok(found, 'the comment is listed');
      assert.equal(found.anchorId, 'p_002', 'not the first paragraph of the document');
      assert.notEqual(found.noRangeInFile, true, 'the range is found in the file');
      assert.match(found.quote, /^Wytworzone Prace/);
      assert.doesNotMatch(found.quote, /Tytuł umowy/);
    });

    test(`${label}: accepting the insertion keeps the comment, its range and its author; other authors stay byte for byte`, async (t) => {
      const { hub, docId, snapshot } = await open(t, engine, variant.paragraph, bobParagraph);
      const change = snapshot.trackedChanges.find((c) => c.author === anna && c.newText?.includes(variant.first));
      assert.ok(change, 'the insertion is listed');
      const out = await hub.resolveChange(docId, change.changeId, 'accept');
      assert.equal(out.result.status, 'applied', out.result.reason ?? out.decisionMessage);
      const parts = await workingParts(hub, docId);
      assertCommentIntact(parts, label);
      assert.equal(commentRangeText(parts.document, '16'), variant.rangeText);
      assertBartoszUntouched(parts, label);
      const found = (await inspect(hub, docId)).comments.find((c) => c.author === anna);
      assert.equal(found?.anchorId, 'p_002');
      assert.equal(found?.body, 'Czy to wystarczy?');
    });

    test(`${label}: bulk accept by author accepts every change of Anna and keeps her comment; other authors stay byte for byte`, async (t) => {
      const { hub, docId } = await open(t, engine, variant.paragraph, bobParagraph);
      const result = await hub.acceptAllChanges(docId, anna);
      assert.equal(result.unresolved.length, 0, result.decisionMessage);
      assert.equal(result.acceptedCount, result.listedCount, result.decisionMessage);
      assert.ok(result.acceptedCount >= 1, result.decisionMessage);
      const after = await inspect(hub, docId);
      assert.equal(after.trackedChanges.filter((c) => c.author === anna).length, 0);
      assert.equal(after.trackedChanges.filter((c) => c.author === bob).length, 1, 'the change of the other author is still open');
      const parts = await workingParts(hub, docId);
      assertCommentIntact(parts, label);
      assert.equal(commentRangeText(parts.document, '16'), variant.rangeText);
      assertBartoszUntouched(parts, label);
    });

    test(`${label}: rejecting the insertion keeps the comment or refuses; it is never dropped`, async (t) => {
      const { hub, docId, snapshot } = await open(t, engine, variant.paragraph, bobParagraph);
      const change = snapshot.trackedChanges.find((c) => c.author === anna && c.newText?.includes(variant.first));
      assert.ok(change, 'the insertion is listed');
      const before = await workingParts(hub, docId);
      const out = await hub.resolveChange(docId, change.changeId, 'reject');
      const parts = await workingParts(hub, docId);
      if (out.result.status === 'applied') {
        assertCommentIntact(parts, label);
      } else {
        assert.match(out.result.reason ?? '', /^nie zastosowano: /, 'a Polish refusal');
        assert.equal(parts.document, before.document, 'a refusal leaves the document as it was');
        assert.equal(parts.comments, before.comments);
      }
      assertCommentIntact(parts, label);
      assertBartoszUntouched(parts, label);
    });

    test(`${label}: bulk reject by author keeps the comment or refuses; it is never dropped`, async (t) => {
      const { hub, docId } = await open(t, engine, variant.paragraph, bobParagraph);
      const before = await workingParts(hub, docId);
      const result = await hub.rejectAllChanges(docId, anna);
      const parts = await workingParts(hub, docId);
      if (result.rejectedCount === 0) {
        assert.equal(parts.document, before.document);
        assert.equal(parts.comments, before.comments);
        assert.match(result.decisionMessage, /nie zastosowano|Liczba odrzuconych zmian: 0/);
      }
      assertCommentIntact(parts, label);
      assertBartoszUntouched(parts, label);
    });
  }

  test(`[${engine}] after the bulk accept the clean export succeeds and holds the accepted text`, async (t) => {
    const { hub, docId, dir } = await open(t, engine, variants[0]!.paragraph, bobParagraph);
    // Bartosz's change is still open: the clean export refuses until it is decided as well.
    await assert.rejects(() => hub.exportForClient(docId, 'clean', lawyer, {}), /./);
    const accepted = await hub.acceptAllChanges(docId, anna);
    assert.equal(accepted.unresolved.length, 0, accepted.decisionMessage);
    const bobChange = (await inspect(hub, docId)).trackedChanges.find((c) => c.author === bob);
    assert.ok(bobChange);
    assert.equal((await hub.resolveChange(docId, bobChange.changeId, 'accept')).result.status, 'applied');
    const out = await hub.exportForClient(docId, 'clean', lawyer, {});
    assert.equal(out.leakAudit.passed, true);
    const zip = await JSZip.loadAsync(fs.readFileSync(path.join(dir, 'Umowa.final.docx')));
    const document = await zip.file('word/document.xml')!.async('string');
    assert.doesNotMatch(document, /<w:ins\b|<w:del\b/, 'no tracked change is left in the clean version');
    const text = [...document.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
    assert.ok(text.includes('Wytworzone Prace  w sposób zabezpieczający jakość i inne.'), 'the accepted insertions are in the text');
    // the clean version carries no comments at all (by design); the comment is still in the working copy before it
    assert.doesNotMatch(document, /commentRange|commentReference/);
    assert.ok((await workingParts(hub, docId)).comments.includes('Czy to wystarczy?'));
  });

  test(`[${engine}] an own edit of the paragraph after the comment does not write the comment range a second time`, async (t) => {
    for (const variant of variants.slice(0, 3)) {
      const { hub, docId } = await open(t, engine, variant.paragraph, bobParagraph);
      const edit = await hub.executeMcpTool('propose_edit', { docId, anchorId: 'p_002', oldText: 'i inne', newText: 'oraz inne', reason: 'Próba' }) as { status: string; reason?: string };
      // a new comment of the assistant in the same paragraph writes the paragraph again with the ranges of its comments
      const added = await hub.executeMcpTool('propose_comment', { docId, anchorId: 'p_002', quote: 'Wytworzone', body: 'Uwaga Asystenta', category: 'question' }) as { status: string; reason?: string };
      // folio refuses a new comment in a paragraph with a foreign comment started in an insertion (as it did before this change);
      // the ooxml engine writes it, and must not write the foreign comment's range once more
      if (engine === 'ooxml') assert.equal(added.status, 'applied', added.reason);
      else if (added.status !== 'applied') assert.match(added.reason ?? '', /^nie zastosowano: /);
      const parts = await workingParts(hub, docId);
      if (edit.status === 'applied') assert.ok(parts.document.includes('oraz'), `${variant.label}: the edit is in`);
      assertCommentIntact(parts, `${engine} ${variant.label}`);
      assertBartoszUntouched(parts, `${engine} ${variant.label}`);
    }
  });

  // ---- a comment over a paragraph the same author deleted (text and paragraph mark) ----

  const deletedParagraph =
    `<w:p w14:paraId="00000020"><w:pPr><w:rPr><w:del w:id="20" w:author="${anna}" w:date="${when}"/></w:rPr></w:pPr><w:commentRangeStart w:id="16"/>` +
    `${del(22, 'Artykuł 5. Produkty i surowce')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p>` +
    '<w:p w14:paraId="00000021"><w:r><w:t>Strony zgodnie ustalają.</w:t></w:r></w:p>';

  test(`[${engine}] bulk accept of a deleted paragraph that carries a comment is not refused for the join with the next paragraph`, async (t) => {
    const { hub, docId } = await open(t, engine, deletedParagraph, bobParagraph);
    const result = await hub.acceptAllChanges(docId, anna);
    // folio cannot accept the deletion of text a comment covers entirely without dropping the comment: that one stays open, refused
    // by the scope guard; the paragraph mark is decided. The ooxml engine decides both and keeps the comment on the joined paragraph.
    assert.ok(result.acceptedCount >= 1, result.decisionMessage);
    if (engine === 'ooxml') assert.equal(result.unresolved.length, 0, result.decisionMessage);
    const parts = await workingParts(hub, docId);
    assertCommentIntact(parts, `[${engine}] deleted paragraph`);
    assertBartoszUntouched(parts, `[${engine}] deleted paragraph`);
    assert.ok(parts.document.includes('Strony zgodnie ustalają.'), 'the text of the next paragraph is kept');
  });
}

test('[folio] accepting a deletion that is the whole range of a comment is refused with a clear reason; the comment stays', async (t) => {
  const paragraph = `<w:p w14:paraId="00000020">${run('W przypadku ')}<w:commentRangeStart w:id="16"/>${del(12, 'usunięte')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p>`;
  const { hub, docId, snapshot } = await open(t, 'folio', paragraph);
  const change = snapshot.trackedChanges.find((c) => c.author === anna);
  assert.ok(change);
  const before = await workingParts(hub, docId);
  const out = await hub.resolveChange(docId, change.changeId, 'accept');
  assert.equal(out.result.status, 'rejected');
  assert.match(out.result.reason ?? '', /^nie zastosowano: przyjęcie tej zmiany usunęłoby razem z tekstem komentarz/);
  assert.doesNotMatch(out.result.reason ?? '', /word\/comments\.xml/);
  assert.deepEqual(await workingParts(hub, docId), before);
});

test('[ooxml] accepting a deletion that is the whole range of a comment keeps the comment (the range stays, empty)', async (t) => {
  const paragraph = `<w:p w14:paraId="00000020">${run('W przypadku ')}<w:commentRangeStart w:id="16"/>${del(12, 'usunięte')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p>`;
  const { hub, docId, snapshot } = await open(t, 'ooxml', paragraph);
  const change = snapshot.trackedChanges.find((c) => c.author === anna);
  assert.ok(change);
  const out = await hub.resolveChange(docId, change.changeId, 'accept');
  assert.equal(out.result.status, 'applied', out.result.reason);
  const parts = await workingParts(hub, docId);
  assertCommentIntact(parts, 'ooxml');
  assert.equal(commentRangeText(parts.document, '16'), '');
});
