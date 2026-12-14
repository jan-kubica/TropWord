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

  test(`[${engine}] bulk reject by author rejects every change a single "Odrzuć" would, when one of them is refused (her comment inside her insertion)`, async (t) => {
    const annaElsewhere = `<w:p w14:paraId="00000050">${run('Inny ')}${ins(41, run('dopisek Anny'))}${run(' koniec.')}</w:p>`;
    for (const variant of variants) {
      const { hub, docId, snapshot } = await open(t, engine, variant.paragraph, bobParagraph + annaElsewhere);
      const own = snapshot.trackedChanges.filter((c) => c.author === anna);
      const singly: string[] = [];
      for (const change of own) {
        const probe = await open(t, engine, variant.paragraph, bobParagraph + annaElsewhere);
        if ((await probe.hub.resolveChange(probe.docId, change.changeId, 'reject')).result.status === 'applied') singly.push(change.changeId);
      }
      assert.ok(singly.includes('chg_41'), `${variant.label}: the change in the other paragraph is rejected on its own`);
      const result = await hub.rejectAllChanges(docId, anna);
      assert.equal(result.rejectedCount, singly.length, `${variant.label}: ${result.decisionMessage}`);
      const left = (await inspect(hub, docId)).trackedChanges.filter((c) => c.author === anna).map((c) => c.changeId);
      assert.ok(!left.includes('chg_41'), `${variant.label}: the change in the other paragraph is gone`);
      assert.equal(result.unresolved.length, own.length - singly.length, `${variant.label}: the refused ones are listed as unresolved`);
      const parts = await workingParts(hub, docId);
      assertCommentIntact(parts, variant.label);
      assertBartoszUntouched(parts, variant.label);
      assert.equal(result.decision?.action, 'reject_all_by_author', 'one bulk decision is recorded');
    }
  });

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
      assert.equal(edit.status, 'applied', `${variant.label}: ${edit.reason}`);
      // a new comment of the assistant in the same paragraph writes the paragraph again with the ranges of its comments
      const added = await hub.executeMcpTool('propose_comment', { docId, anchorId: 'p_002', quote: 'Wytworzone', body: 'Uwaga Asystenta', category: 'question' }) as { status: string; reason?: string };
      assert.equal(added.status, 'applied', `${variant.label}: ${added.reason}`);
      const parts = await workingParts(hub, docId);
      assert.ok(parts.document.includes('oraz'), `${variant.label}: the edit is in`);
      assertCommentIntact(parts, `${engine} ${variant.label}`);
      assertBartoszUntouched(parts, `${engine} ${variant.label}`);
    }
  });

  // ---- Word-formatted commentReference run inside a foreign tracked revision ----

  const wordStyledRef = (id: number) =>
    `<w:r w:rsidR="001C5534"><w:rPr><w:rStyle w:val="Odwoaniedokomentarza"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:lang w:eastAsia="en-US"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;

  test(`[${engine}] propose_comment and propose_edit succeed in a paragraph where Word wrapped a styled commentReference in a foreign w:ins, keeping every foreign revision byte-identical`, async (t) => {
    const ins15 = ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający ')}`);
    const ins17 = ins(17, wordStyledRef(16));
    const ins18 = ins(18, run(' jakość'));
    const del19 = del(19, 'stare zasady ');
    const paragraph =
      `<w:p w14:paraId="00000020">${run('Produkty w opakowania zbiorcze na czas transportu')}` +
      `${ins15}<w:commentRangeEnd w:id="16"/>${ins17}${ins18}${run(' ')}${del19}${run('oraz pozostałe warunki dostawy.')}</w:p>`;
    const { hub, docId } = await open(t, engine, paragraph, bobParagraph);

    const beforeComment = await hub.executeMcpTool('propose_comment', {
      docId,
      anchorId: 'p_002',
      quote: 'opakowania zbiorcze',
      body: 'Uwaga Asystenta przed cudzą zmianą',
      category: 'question',
    }) as { status: string; commentId?: string; reason?: string };
    assert.equal(beforeComment.status, 'applied', beforeComment.reason);

    const afterComment = await hub.executeMcpTool('propose_comment', {
      docId,
      anchorId: 'p_002',
      quote: 'warunki dostawy',
      body: 'Uwaga Asystenta po cudzej zmianie',
      category: 'question',
    }) as { status: string; commentId?: string; reason?: string };
    assert.equal(afterComment.status, 'applied', afterComment.reason);

    const edit = await hub.executeMcpTool('propose_edit', {
      docId,
      anchorId: 'p_002',
      oldText: 'opakowania zbiorcze',
      newText: 'opakowania zbiorcze (paletowe)',
      reason: 'Doprecyzowanie',
    }) as { status: string; reason?: string };
    assert.equal(edit.status, 'applied', edit.reason);

    const parts = await workingParts(hub, docId);
    assert.ok(parts.document.includes(ins15), `${engine}: w:ins#15 stays byte-identical`);
    assert.ok(parts.document.includes(ins17), `${engine}: w:ins#17 with Word rPr stays byte-identical`);
    assert.ok(parts.document.includes(ins18), `${engine}: w:ins#18 stays byte-identical`);
    assert.ok(parts.document.includes(del19), `${engine}: w:del#19 stays byte-identical`);
    assertCommentIntact(parts, `${engine} Word-styled ref in ins`);
    assert.equal(commentRangeText(parts.document, '16'), 'w sposób zabezpieczający ');
    assertBartoszUntouched(parts, `${engine} Word-styled ref in ins`);

    const snap = await inspect(hub, docId);
    const p2Comments = snap.comments.filter((c) => c.anchorId === 'p_002');
    assert.equal(p2Comments.length, 3, 'Anna comment plus both Assistant comments are anchored to p_002');
  });

  test(`[${engine}] propose_comment succeeds when a Word-styled commentReference sits in a foreign w:del or carries a foreign rPrChange`, async (t) => {
    const delRef = `<w:del w:id="17" w:author="${anna}" w:date="${when}">${wordStyledRef(16)}</w:del>`;
    const paraDelRef =
      `<w:p w14:paraId="00000020">${run('Zapis o opakowaniach zbiorczych. ')}<w:commentRangeStart w:id="16"/>${del(15, 'stary tekst')}<w:commentRangeEnd w:id="16"/>${delRef}${run(' Koniec.')}</w:p>`;
    {
      const { hub, docId } = await open(t, engine, paraDelRef, bobParagraph);
      const added = await hub.executeMcpTool('propose_comment', {
        docId,
        anchorId: 'p_002',
        quote: 'opakowaniach zbiorczych',
        body: 'Uwaga Asystenta',
        category: 'question',
      }) as { status: string; reason?: string };
      assert.equal(added.status, 'applied', added.reason);
      const parts = await workingParts(hub, docId);
      assert.ok(parts.document.includes(delRef), `${engine}: w:del wrapping styled commentReference stays byte-identical`);
      assertCommentIntact(parts, `${engine} ref in del`);
      assertBartoszUntouched(parts, `${engine} ref in del`);
    }

    const rPrChangeRef =
      `<w:r w:rsidR="001C5534"><w:rPr><w:rStyle w:val="Odwoaniedokomentarza"/><w:rPrChange w:id="25" w:author="${anna}" w:date="${when}"><w:rPr/></w:rPrChange></w:rPr><w:commentReference w:id="16"/></w:r>`;
    const paraRPrChange =
      `<w:p w14:paraId="00000020">${run('Zapis o opakowaniach zbiorczych. ')}<w:commentRangeStart w:id="16"/>${run('fragment')}<w:commentRangeEnd w:id="16"/>${rPrChangeRef}${run(' Koniec.')}</w:p>`;
    {
      const { hub, docId } = await open(t, engine, paraRPrChange, bobParagraph);
      const added = await hub.executeMcpTool('propose_comment', {
        docId,
        anchorId: 'p_002',
        quote: 'opakowaniach zbiorczych',
        body: 'Uwaga Asystenta',
        category: 'question',
      }) as { status: string; reason?: string };
      assert.equal(added.status, 'applied', added.reason);
      const parts = await workingParts(hub, docId);
      assert.ok(parts.document.includes(rPrChangeRef), `${engine}: commentReference run with foreign rPrChange stays byte-identical`);
      assertCommentIntact(parts, `${engine} ref with rPrChange`);
      assertBartoszUntouched(parts, `${engine} ref with rPrChange`);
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

test('[folio] propose_comment whose quote splits a foreign w:ins is still refused and leaves the foreign revision untouched', async (t) => {
  const ins15 = ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający ich')}`);
  const ins17 = ins(17, `<w:r w:rsidR="001C5534"><w:rPr><w:rStyle w:val="Odwoaniedokomentarza"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:commentReference w:id="16"/></w:r>`);
  const paragraph = `<w:p w14:paraId="00000020">${run('Produkty w opakowania zbiorcze')}${ins15}<w:commentRangeEnd w:id="16"/>${ins17}${run(' dalej.')}</w:p>`;
  const { hub, docId } = await open(t, 'folio', paragraph, bobParagraph);
  const before = await workingParts(hub, docId);

  const partial = await hub.executeMcpTool('propose_comment', {
    docId,
    anchorId: 'p_002',
    quote: 'w sposób zabezpieczający',
    body: 'Komentarz dzielący cudzą wstawkę',
    category: 'question',
  }) as { status: string; reason?: string };
  assert.equal(partial.status, 'rejected');
  assert.equal(
    partial.reason,
    'nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Anna Kawka) w miejscu p_002.',
  );
  assert.deepEqual(await workingParts(hub, docId), before);
});

test('[folio] replying to a foreign comment anchored inside a foreign w:ins is still refused (folio would inject reply markers into the foreign w:ins)', async (t) => {
  const ins15 = ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}`);
  const ins17 = ins(17, `<w:r w:rsidR="001C5534"><w:rPr><w:rStyle w:val="Odwoaniedokomentarza"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:commentReference w:id="16"/></w:r>`);
  const paragraph = `<w:p w14:paraId="00000020">${run('Produkty w opakowania zbiorcze')}${ins15}<w:commentRangeEnd w:id="16"/>${ins17}${run(' dalej.')}</w:p>`;
  const { hub, docId, snapshot } = await open(t, 'folio', paragraph, bobParagraph);
  const c16 = snapshot.comments.find((c) => c.author === anna);
  assert.ok(c16);
  const before = await workingParts(hub, docId);

  const reply = await hub.executeMcpTool('propose_comment', {
    docId,
    anchorId: 'p_002',
    replyToCommentId: c16.id,
    body: 'Odpowiedź Asystenta',
    category: 'question',
  }) as { status: string; reason?: string };
  assert.equal(reply.status, 'rejected');
  assert.equal(
    reply.reason,
    'nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Anna Kawka) w miejscu p_002.',
  );
  assert.deepEqual(await workingParts(hub, docId), before);
});
