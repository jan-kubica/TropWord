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
import { collectForeignElements, describeForeignInvariantViolation } from '../core/foreign-invariant';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { ENGINES, type EngineKind } from '../../tests/helpers/engines';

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
const variants: Array<{ label: string; paragraph: string; rangeText: string; rejectedRangeText: string; first: string }> = [
  {
    label: 'start inside the insertion, end after it, reference in its own insertion (Word)',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}`)}<w:commentRangeEnd w:id="16"/>${ins(17, reference(16))}${ins(18, run(' jakość'))}${run(' i inne.')}</w:p>`,
    rangeText: 'w sposób zabezpieczający',
    rejectedRangeText: '',
    first: 'w sposób',
  },
  {
    label: 'start inside the insertion, end after it, reference as a plain run',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}`)}<w:commentRangeEnd w:id="16"/>${reference(16)}${run(' i inne.')}</w:p>`,
    rangeText: 'w sposób zabezpieczający',
    rejectedRangeText: '',
    first: 'w sposób',
  },
  {
    label: 'whole range inside one insertion',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}<w:commentRangeEnd w:id="16"/>${reference(16)}`)}${run(' i inne.')}</w:p>`,
    rangeText: 'w sposób zabezpieczający',
    rejectedRangeText: '',
    first: 'w sposób',
  },
  {
    label: 'start inside the insertion after a deletion by the same author',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${del(14, 'stare ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}`)}<w:commentRangeEnd w:id="16"/>${ins(17, reference(16))}${run(' i inne.')}</w:p>`,
    rangeText: 'w sposób zabezpieczający',
    rejectedRangeText: '',
    first: 'w sposób',
  },
  {
    label: 'start inside the insertion, range goes on over original text',
    paragraph: `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run('nowy ')}<w:commentRangeStart w:id="16"/>${run('dopisek')}`)}${run(' stary tekst')}<w:commentRangeEnd w:id="16"/>${reference(16)}${run(' i inne.')}</w:p>`,
    rangeText: 'dopisek stary tekst',
    rejectedRangeText: ' stary tekst',
    first: 'nowy',
  },
];

/** Bartosz's own insertion and comment in another paragraph: they must stay byte for byte through every decision on Anna's changes. */
const bobParagraph = `<w:p w14:paraId="00000040">${run('Zdanie ')}<w:commentRangeStart w:id="30"/>${ins(31, run('cudzy dopisek'), bob)}<w:commentRangeEnd w:id="30"/>${reference(30)}${run(' końca.')}</w:p>`;

async function open(t: TestContext, engine: EngineKind, paragraph: string, extraParagraph = '') {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-comment-in-ins-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${plain('Tytuł umowy', '00000010')}${paragraph}${plain('Ostatni akapit.', '00000030')}${extraParagraph}</w:body></w:document>`);
  zip.file('word/comments.xml', `<w:comments ${NS}>${comment(16, 'Czy to wystarczy?')}${extraParagraph ? comment(30, 'Uwaga Bartosza', bob) : ''}</w:comments>`);
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, lawyer);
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

for (const engine of ENGINES) {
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

    test(`${label}: D15 rejecting the insertion applies, keeps the comment at the point (or surviving text), and tells the lawyer`, async (t) => {
      const { hub, docId, snapshot } = await open(t, engine, variant.paragraph, bobParagraph);
      const change = snapshot.trackedChanges.find((c) => c.author === anna && c.newText?.includes(variant.first));
      assert.ok(change, 'the insertion is listed');
      const out = await hub.resolveChange(docId, change.changeId, 'reject');
      assert.equal(out.result.status, 'applied', out.result.reason ?? out.decisionMessage);
      if (variant.rejectedRangeText === '') {
        assert.equal(
          out.decisionMessage,
          `Odrzucono zmianę i zapisano decyzję w .session.json. Komentarz ${anna} zostawiono w akapicie 2.`,
        );
        assert.equal(out.retainedCommentsNote, `Komentarz ${anna} zostawiono w akapicie 2.`);
      } else {
        assert.equal(out.decisionMessage, 'Odrzucono zmianę i zapisano decyzję w .session.json.');
        assert.equal(out.retainedCommentsNote, undefined);
        assert.ok(!('retainedCommentsNote' in out), 'the field is absent when no comment was kept');
      }
      const parts = await workingParts(hub, docId);
      assertCommentIntact(parts, label);
      assert.equal(commentRangeText(parts.document, '16'), variant.rejectedRangeText);
      if (variant.rejectedRangeText === '') {
        assert.match(parts.document, /<w:commentRangeStart\b[^>]*w:id="16"\/>\s*<w:commentRangeEnd\b[^>]*w:id="16"\/>/, `${label}: collapsed to a point`);
      }
      assertBartoszUntouched(parts, label);
      const found = (await inspect(hub, docId)).comments.find((c) => c.author === anna);
      assert.equal(found?.anchorId, 'p_002');
      assert.equal(found?.body, 'Czy to wystarczy?');
    });

    test(`${label}: D15 bulk reject by author rejects all of Anna's changes, keeps her comment, and exports clean and client`, async (t) => {
      const { hub, docId, dir } = await open(t, engine, variant.paragraph, bobParagraph);
      const result = await hub.rejectAllChanges(docId, anna);
      assert.equal(result.unresolved.length, 0, result.decisionMessage);
      assert.equal(result.rejectedCount, result.listedCount, result.decisionMessage);
      assert.ok(result.rejectedCount >= 1, result.decisionMessage);
      if (variant.rejectedRangeText === '') {
        assert.match(result.decisionMessage, /Komentarze zostawione w miejscu usuniętego tekstu: 1 \(akapit 2\)\./);
        assert.equal(result.retainedCommentsNote, 'Komentarze zostawione w miejscu usuniętego tekstu: 1 (akapit 2).');
        assert.ok(result.decisionMessage.endsWith(result.retainedCommentsNote), 'the field is the tail of decisionMessage');
      } else {
        assert.doesNotMatch(result.decisionMessage, /Komentarze zostawione/);
        assert.equal(result.retainedCommentsNote, undefined);
      }
      const after = await inspect(hub, docId);
      assert.equal(after.trackedChanges.filter((c) => c.author === anna).length, 0);
      assert.equal(after.trackedChanges.filter((c) => c.author === bob).length, 1, 'Bartosz change stays open');
      const parts = await workingParts(hub, docId);
      assertCommentIntact(parts, label);
      assert.equal(commentRangeText(parts.document, '16'), variant.rejectedRangeText);
      if (variant.rejectedRangeText === '') {
        assert.match(parts.document, /<w:commentRangeStart\b[^>]*w:id="16"\/>\s*<w:commentRangeEnd\b[^>]*w:id="16"\/>/, `${label}: collapsed to a point`);
      }
      // Reference run is no longer wrapped in any rejected insertion
      assert.doesNotMatch(parts.document, /<w:ins\b[^>]*w:author="Anna Kawka"[^>]*>[\s\S]*?<w:commentReference\b[^>]*w:id="16"/);
      assertBartoszUntouched(parts, label);

      // Client redline export keeps the comment; clean export succeeds once Bartosz's change is decided.
      const clientExport = await hub.exportForClient(docId, 'redline', lawyer, {});
      assert.equal(clientExport.leakAudit.passed, true);
      const clientZip = await JSZip.loadAsync(fs.readFileSync(path.join(dir, 'Umowa.klient.docx')));
      const clientComments = await clientZip.file('word/comments.xml')!.async('string');
      assert.ok(clientComments.includes('Czy to wystarczy?'), `${label}: X.klient.docx keeps Anna's comment`);

      const bobChange = after.trackedChanges.find((c) => c.author === bob)!;
      assert.equal((await hub.resolveChange(docId, bobChange.changeId, 'accept')).result.status, 'applied');
      const cleanExport = await hub.exportForClient(docId, 'clean', lawyer, {});
      assert.equal(cleanExport.leakAudit.passed, true);
      const cleanZip = await JSZip.loadAsync(fs.readFileSync(path.join(dir, 'Umowa.final.docx')));
      const cleanDoc = await cleanZip.file('word/document.xml')!.async('string');
      assert.doesNotMatch(cleanDoc, /<w:ins\b|<w:del\b/, `${label}: X.final.docx has no tracked changes`);
    });
  }

  test(`[${engine}] D15 bulk reject by author rejects every change of Anna (including comments inside insertions) in one decision`, async (t) => {
    const annaElsewhere = `<w:p w14:paraId="00000050">${run('Inny ')}${ins(41, run('dopisek Anny'))}${run(' koniec.')}</w:p>`;
    for (const variant of variants) {
      const { hub, docId, snapshot } = await open(t, engine, variant.paragraph, bobParagraph + annaElsewhere);
      const own = snapshot.trackedChanges.filter((c) => c.author === anna);
      const result = await hub.rejectAllChanges(docId, anna);
      assert.equal(result.rejectedCount, own.length, `${variant.label}: ${result.decisionMessage}`);
      assert.equal(result.unresolved.length, 0, `${variant.label}: ${result.decisionMessage}`);
      const left = (await inspect(hub, docId)).trackedChanges.filter((c) => c.author === anna);
      assert.equal(left.length, 0, `${variant.label}: no Anna change left open`);
      const parts = await workingParts(hub, docId);
      assertCommentIntact(parts, variant.label);
      assert.equal(commentRangeText(parts.document, '16'), variant.rejectedRangeText);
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

  test(`[${engine}] D15 bulk accept of a deleted paragraph that carries a comment resolves both changes and keeps the comment as a point on the joined paragraph`, async (t) => {
    const { hub, docId } = await open(t, engine, deletedParagraph, bobParagraph);
    const result = await hub.acceptAllChanges(docId, anna);
    assert.equal(result.acceptedCount, result.listedCount, result.decisionMessage);
    assert.equal(result.unresolved.length, 0, result.decisionMessage);
    assert.match(result.decisionMessage, /Komentarze zostawione w miejscu usuniętego tekstu: 1 \(akapit 2\)\./);
    assert.equal(result.retainedCommentsNote, 'Komentarze zostawione w miejscu usuniętego tekstu: 1 (akapit 2).');
    const parts = await workingParts(hub, docId);
    assertCommentIntact(parts, `[${engine}] deleted paragraph`);
    assert.equal(commentRangeText(parts.document, '16'), '');
    assert.match(parts.document, /<w:commentRangeStart\b[^>]*w:id="16"\/>\s*<w:commentRangeEnd\b[^>]*w:id="16"\/>/);
    assertBartoszUntouched(parts, `[${engine}] deleted paragraph`);
    assert.ok(parts.document.includes('Strony zgodnie ustalają.'), 'the text of the next paragraph is kept');
  });

  test(`[${engine}] D15 accepting a deletion that is the whole range of a comment applies, collapses the range to a point, and tells the lawyer`, async (t) => {
    const paragraph = `<w:p w14:paraId="00000020">${run('W przypadku ')}<w:commentRangeStart w:id="16"/>${del(12, 'usunięte')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p>`;
    const { hub, docId, snapshot } = await open(t, engine, paragraph, bobParagraph);
    const change = snapshot.trackedChanges.find((c) => c.author === anna);
    assert.ok(change);
    const out = await hub.resolveChange(docId, change.changeId, 'accept');
    assert.equal(out.result.status, 'applied', out.result.reason);
    assert.equal(
      out.decisionMessage,
      `Przyjęto zmianę i zapisano decyzję w .session.json. Komentarz ${anna} zostawiono w akapicie 2.`,
    );
    assert.equal(out.retainedCommentsNote, `Komentarz ${anna} zostawiono w akapicie 2.`);
    const parts = await workingParts(hub, docId);
    assertCommentIntact(parts, `[${engine}] del whole range`);
    assert.equal(commentRangeText(parts.document, '16'), '');
    assert.match(parts.document, /<w:commentRangeStart\b[^>]*w:id="16"\/>\s*<w:commentRangeEnd\b[^>]*w:id="16"\/>/);
    assertBartoszUntouched(parts, `[${engine}] del whole range`);
  });

  test(`[${engine}] D15 a single "Odrzuć" on an insertion whose comment reference sits in a later-dated insertion of the same author (real contract) rejects both and keeps the comment`, async (t) => {
    // Word dated the reference insertion two minutes later, so folio lists it as its own change but takes it along.
    const later = `<w:ins w:id="17" w:author="${anna}" w:date="2017-02-20T12:26:00Z">${reference(16)}</w:ins>`;
    const paragraph = `<w:p w14:paraId="00000020">${run('Wytworzone Prace ')}${ins(15, `${run(' ')}<w:commentRangeStart w:id="16"/>${run('w sposób zabezpieczający')}`)}<w:commentRangeEnd w:id="16"/>${later}${ins(18, run(' jakość'))}${run(' i inne.')}</w:p>`;
    const { hub, docId, snapshot } = await open(t, engine, paragraph, bobParagraph);
    const change = snapshot.trackedChanges.find((c) => c.author === anna && c.newText.includes('w sposób'));
    assert.ok(change, JSON.stringify(snapshot.trackedChanges.map((c) => [c.changeId, c.newText])));
    const out = await hub.resolveChange(docId, change.changeId, 'reject');
    assert.equal(out.result.status, 'applied', out.result.reason);
    assert.equal(out.decisionMessage, `Odrzucono zmianę i zapisano decyzję w .session.json. Komentarz ${anna} zostawiono w akapicie 2.`);
    assert.equal(out.retainedCommentsNote, `Komentarz ${anna} zostawiono w akapicie 2.`);
    const parts = await workingParts(hub, docId);
    assertCommentIntact(parts, `[${engine}] later-dated reference`);
    assert.equal(commentRangeText(parts.document, '16'), '');
    assertBartoszUntouched(parts, `[${engine}] later-dated reference`);
  });

  test(`[${engine}] D15 rejecting a deleted paragraph mark on a commented paragraph (keeping paragraphs separate) applies cleanly`, async (t) => {
    const { hub, docId } = await open(t, engine, deletedParagraph, bobParagraph);
    const result = await hub.rejectAllChanges(docId, anna);
    assert.equal(result.rejectedCount, result.listedCount, result.decisionMessage);
    assert.equal(result.unresolved.length, 0, result.decisionMessage);
    // Rejecting a deletion keeps the text: no text was removed, so no D15 retained-comment warning.
    assert.doesNotMatch(result.decisionMessage, /Komentarze zostawione/);
    assert.equal(result.retainedCommentsNote, undefined);
    const parts = await workingParts(hub, docId);
    assertCommentIntact(parts, `[${engine}] reject deleted paragraph`);
    assert.equal(commentRangeText(parts.document, '16'), 'Artykuł 5. Produkty i surowce');
    assertBartoszUntouched(parts, `[${engine}] reject deleted paragraph`);
  });
}

test('[folio] D15 Candy case: rejecting an inserted paragraph mark inside Google Docs block w:sdt merging P1 into P2 holding a foreign comment applies and preserves P2 comment range', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-candy-sdt-comment-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const candyBody =
    plain('Tytuł umowy', '00000010') +
    `<w:sdt><w:sdtPr><w:tag w:val="goog_rdk_1"/></w:sdtPr><w:sdtContent>` +
    `<w:p w14:paraId="00000020"><w:pPr><w:rPr><w:ins w:id="15" w:author="${anna}" w:date="${when}"/></w:rPr></w:pPr>${run('Pierwsza część zdania ')}</w:p>` +
    `</w:sdtContent></w:sdt>` +
    `<w:p w14:paraId="00000021"><w:sdt><w:sdtPr><w:tag w:val="goog_rdk_2"/></w:sdtPr><w:sdtContent><w:commentRangeStart w:id="16"/></w:sdtContent></w:sdt>${run('druga część z komentarzem')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p>` +
    bobParagraph;
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${candyBody}</w:body></w:document>`);
  zip.file('word/comments.xml', `<w:comments ${NS}>${comment(16, 'Czy to wystarczy?')}${comment(30, 'Uwaga Bartosza', bob)}</w:comments>`);
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, lawyer);
  const { docId } = await hub.openDocument('Umowa.docx');
  const res = await hub.rejectAllChanges(docId, anna);
  assert.equal(res.rejectedCount, 1, res.decisionMessage);
  assert.equal(res.unresolved.length, 0, res.decisionMessage);
  const parts = await workingParts(hub, docId);
  assertCommentIntact(parts, 'Candy sdt merge');
  assert.equal(commentRangeText(parts.document, '16'), 'druga część z komentarzem');
  assert.ok(parts.document.includes('Pierwsza część zdania '), 'P1 text merged before P2');
  assertBartoszUntouched(parts, 'Candy sdt merge');
});

for (const engine of ENGINES) {
  test(`[${engine}] D15 two overlapping foreign comments on one rejected insertion both collapse cleanly to non-interleaved points and stay reloadable`, async (t) => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-d15-overlap-'));
    t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
    const p =
      `<w:p w14:paraId="00000020">${run('Tekst przed ')}` +
      `<w:commentRangeStart w:id="5"/>` +
      ins(162, `<w:commentRangeStart w:id="6"/>${run('wstawka z dwoma uwagami')}<w:commentRangeEnd w:id="5"/>${reference(5)}<w:commentRangeEnd w:id="6"/>${reference(6)}`) +
      `${run(' tekst po.')}</w:p>`;
    const zip = new JSZip();
    zip.file('word/document.xml', `<w:document ${NS}><w:body>${plain('Tytuł', '00000010')}${p}${bobParagraph}</w:body></w:document>`);
    zip.file('word/comments.xml', `<w:comments ${NS}>${comment(5, 'Uwaga piąta')}${comment(6, 'Uwaga szósta')}${comment(30, 'Uwaga Bartosza', bob)}</w:comments>`);
    fs.writeFileSync(path.join(dir, 'Umowa.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
    const hub = new LexDocxHubService(dir, lawyer);
    const { docId, snapshot } = await hub.openDocument('Umowa.docx');
    const change = snapshot.trackedChanges.find((c) => c.author === anna)!;
    const out = await hub.resolveChange(docId, change.changeId, 'reject');
    assert.equal(out.result.status, 'applied', out.result.reason);
    assert.equal(
      out.decisionMessage,
      'Odrzucono zmianę i zapisano decyzję w .session.json. Komentarze zostawione w miejscu usuniętego tekstu: 2 (akapit 2).',
    );
    assert.equal(out.retainedCommentsNote, 'Komentarze zostawione w miejscu usuniętego tekstu: 2 (akapit 2).');
    const parts = await workingParts(hub, docId);
    for (const id of ['5', '6']) {
      assert.equal(commentRangeText(parts.document, id), '');
      assert.equal([...parts.document.matchAll(new RegExp(`<w:commentRangeStart\\b[^>]*w:id="${id}"`, 'g'))].length, 1);
      assert.equal([...parts.document.matchAll(new RegExp(`<w:commentRangeEnd\\b[^>]*w:id="${id}"`, 'g'))].length, 1);
      assert.equal([...parts.document.matchAll(new RegExp(`<w:commentReference\\b[^>]*w:id="${id}"`, 'g'))].length, 1);
    }
    assertBartoszUntouched(parts, `[${engine}] overlap`);
    // Reopen in a fresh hub to verify the repaired DOCX reloads cleanly.
    const reopened = await new LexDocxHubService(dir, lawyer).openDocument('Umowa.docx');
    assert.equal(reopened.snapshot.comments.length, 3);
  });
}

// ---- D15 negative guard tests ----

test('D15 guard negative: assistant edit shrinking a foreign comment range is still refused (resolved = [])', () => {
  const own = new Set(['Asystent', lawyer]);
  const comments = `<w:comments ${NS}>${comment(16, 'Czy to wystarczy?')}</w:comments>`;
  const beforeDoc = `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}<w:commentRangeStart w:id="16"/>${run('cały tekst')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p></w:body></w:document>`;
  const shrunkDoc = `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}<w:commentRangeStart w:id="16"/>${run('tekst')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p></w:body></w:document>`;
  const left = collectForeignElements(new Map([['word/document.xml', beforeDoc], ['word/comments.xml', comments]]), own);
  const right = collectForeignElements(new Map([['word/document.xml', shrunkDoc], ['word/comments.xml', comments]]), own);
  for (const canonical of [true, false]) {
    const violation = describeForeignInvariantViolation(left, right, [], { canonical });
    assert.ok(violation, `canonical=${canonical}: shrinking a foreign comment range without resolved keys must be refused`);
    assert.match(violation, /^nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora/);
  }
});

test('D15 guard negative: even with resolved keys, altering comment text/author, duplicating/dropping/reversing markers, or dropping plain text is refused', () => {
  const own = new Set(['Asystent', lawyer]);
  const resolved = [{ part: 'word/document.xml', name: 'w:ins', revisionId: '15', author: anna }];
  const commentsBefore = `<w:comments ${NS}>${comment(16, 'Czy to wystarczy?')}</w:comments>`;
  const beforeDoc =
    `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}` +
    `${ins(15, `<w:commentRangeStart w:id="16"/>${run('nowy ')}`)}${run('stary')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p></w:body></w:document>`;
  const validAfterDoc =
    `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}` +
    `<w:commentRangeStart w:id="16"/>${run('stary')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p></w:body></w:document>`;

  const left = collectForeignElements(new Map([['word/document.xml', beforeDoc], ['word/comments.xml', commentsBefore]]), own);

  // Sanity: the valid D15 result passes.
  const validRight = collectForeignElements(new Map([['word/document.xml', validAfterDoc], ['word/comments.xml', commentsBefore]]), own);
  assert.equal(describeForeignInvariantViolation(left, validRight, resolved, { canonical: true }), null);

  const badCases: Array<{ name: string; doc: string; comments: string }> = [
    {
      name: 'changed comment text',
      doc: validAfterDoc,
      comments: `<w:comments ${NS}>${comment(16, 'Zmieniona treść')}</w:comments>`,
    },
    {
      name: 'changed comment author',
      doc: validAfterDoc,
      comments: `<w:comments ${NS}>${comment(16, 'Czy to wystarczy?', bob)}</w:comments>`,
    },
    {
      name: 'duplicated commentRangeStart',
      doc: `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}<w:commentRangeStart w:id="16"/><w:commentRangeStart w:id="16"/>${run('stary')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p></w:body></w:document>`,
      comments: commentsBefore,
    },
    {
      name: 'dropped commentRangeEnd',
      doc: `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}<w:commentRangeStart w:id="16"/>${run('stary')}${reference(16)}</w:p></w:body></w:document>`,
      comments: commentsBefore,
    },
    {
      name: 'dropped commentReference',
      doc: `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}<w:commentRangeStart w:id="16"/>${run('stary')}<w:commentRangeEnd w:id="16"/></w:p></w:body></w:document>`,
      comments: commentsBefore,
    },
    {
      name: 'reversed markers (End before Start)',
      doc: `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}<w:commentRangeEnd w:id="16"/>${run('stary')}<w:commentRangeStart w:id="16"/>${reference(16)}</w:p></w:body></w:document>`,
      comments: commentsBefore,
    },
    {
      name: 'dropped surviving plain text inside range',
      doc: `<w:document ${NS}><w:body><w:p w14:paraId="00000020">${run('Przed ')}<w:commentRangeStart w:id="16"/>${run('star')}<w:commentRangeEnd w:id="16"/>${reference(16)}</w:p></w:body></w:document>`,
      comments: commentsBefore,
    },
  ];

  for (const tc of badCases) {
    const right = collectForeignElements(new Map([['word/document.xml', tc.doc], ['word/comments.xml', tc.comments]]), own);
    for (const canonical of [true, false]) {
      const violation = describeForeignInvariantViolation(left, right, resolved, { canonical });
      assert.ok(violation, `${tc.name} (canonical=${canonical}) must be refused`);
    }
  }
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

test('[folio] Google Docs: rejecting the insertion that holds the end and reference of a foreign comment keeps the comment over the remaining text (folio:keptCut is bookkeeping, not a foreign change)', async (t) => {
  const sdt = (tag: number, content: string) => `<w:sdt><w:sdtPr><w:tag w:val="goog_rdk_${tag}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const paragraph = `<w:p w14:paraId="00000020">${sdt(0, '<w:commentRangeStart w:id="16"/>')}${run('Umowa została wykonana i rozliczona')}`
    + `${sdt(4, del(2, '.'))}${sdt(5, ins(2, `<w:commentRangeEnd w:id="16"/>${reference(16)}${run(' a Strony nie mają zobowiązań,')}`))}<w:r></w:r></w:p>`;
  const { hub, docId, snapshot } = await open(t, 'folio', paragraph, bobParagraph);
  const change = snapshot.trackedChanges.find((c) => c.author === anna && c.newText?.includes('nie mają zobowiązań'));
  assert.ok(change, 'the insertion is listed');
  const out = await hub.resolveChange(docId, change.changeId, 'reject');
  assert.equal(out.result.status, 'applied', out.result.reason ?? out.decisionMessage);
  const parts = await workingParts(hub, docId);
  assertCommentIntact(parts, 'Google Docs');
  assert.equal(commentRangeText(parts.document, '16'), 'Umowa została wykonana i rozliczona.');
  assert.ok(!parts.document.includes('nie mają zobowiązań'), 'the inserted text is gone');
  assertBartoszUntouched(parts, 'Google Docs');
  const after = await inspect(hub, docId);
  assert.equal(after.comments.find((c) => c.author === anna)?.body, 'Czy to wystarczy?');
  assert.ok(after.trackedChanges.some((c) => c.author === anna && c.oldText === '.'), 'the deletion of the full stop is still open');
});
