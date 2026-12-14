/**
 * A bulk author decision the foreign guard refuses as a whole falls back to groups of changes that are halved until the
 * refused ones are found (not to one guarded save per change). The result must equal what the single "Odrzuć" does for
 * each change, with far fewer guard checks. Synthetic data only.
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
const when = '2017-02-20T12:24:00Z';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (id: number, content: string) => `<w:ins w:id="${id}" w:author="${anna}" w:date="${when}">${content}</w:ins>`;
const reference = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const comment = (id: number, text: string) =>
  `<w:comment w:id="${id}" w:author="${anna}" w:date="${when}" w:initials="AK"><w:p><w:r><w:annotationRef/></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;

const TOTAL = 40;
/** Paragraph numbers (1-based) that are special in a fixture: a comment of Anna inside her insertion, or a refused one. */
const SPECIAL = new Set([7, 23, 31]);
const revisionOf = (n: number) => 1000 + n * 10;

async function open(t: TestContext, engine: 'folio' | 'ooxml', withComments: boolean) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-bulk-bisect-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const paragraphs: string[] = [];
  const comments: string[] = [];
  for (let n = 1; n <= TOTAL; n += 1) {
    const paraId = `0000${String(n).padStart(4, '0')}`;
    if (withComments && SPECIAL.has(n)) {
      // Her comment starts INSIDE her own insertion: the guard cannot exempt rejecting it (Word writes this).
      const commentId = 500 + n;
      comments.push(comment(commentId, `Uwaga ${n}`));
      paragraphs.push(`<w:p w14:paraId="${paraId}">${run(`Akapit ${n} `)}${ins(revisionOf(n), `${run(' ')}<w:commentRangeStart w:id="${commentId}"/>${run(`dopisek ${n} z uwagą`)}`)}<w:commentRangeEnd w:id="${commentId}"/>${reference(commentId)}${run(' koniec.')}</w:p>`);
    } else {
      paragraphs.push(`<w:p w14:paraId="${paraId}">${run(`Akapit ${n} `)}${ins(revisionOf(n), run(`dopisek ${n}`))}${run(' koniec.')}</w:p>`);
    }
  }
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${paragraphs.join('')}</w:body></w:document>`);
  zip.file('word/comments.xml', `<w:comments ${NS}>${comments.join('')}</w:comments>`);
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, lawyer, engine);
  const opened = await hub.openDocument('Umowa.docx');
  return { hub, docId: opened.docId, snapshot: opened.snapshot };
}

const inspect = async (hub: LexDocxHubService, docId: string) => await hub.executeMcpTool('inspect_document', { docId }) as DocumentSnapshot;
const annaIds = (snapshot: DocumentSnapshot) => snapshot.trackedChanges.filter((c) => c.author === anna).map((c) => c.changeId).sort();

/**
 * Counts every guarded save (commitSession) the hub makes from now on. With `poisoned`, a save that would resolve one of
 * those revisions is refused as the guard does (the session goes back to its last good bytes), whatever else it holds.
 */
function watchSaves(hub: LexDocxHubService, poisoned: ReadonlySet<string> = new Set()) {
  const target = hub as unknown as {
    commitSession: (session: { rollback(): Promise<void> }, keys: Array<{ revisionId: string }>, ...rest: unknown[]) => Promise<string | null>;
  };
  const original = target.commitSession.bind(hub);
  const counter = { saves: 0, refused: 0 };
  target.commitSession = async (session, keys, ...rest) => {
    counter.saves += 1;
    let blocked: string | null;
    if (keys.some((key) => poisoned.has(key.revisionId))) {
      await session.rollback();
      blocked = 'nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (próba).';
    } else {
      blocked = await original(session, keys, ...rest);
    }
    if (blocked) counter.refused += 1;
    return blocked;
  };
  return counter;
}

for (const engine of ['folio', 'ooxml'] as const) {
  test(`[${engine}] bulk reject by author: ${SPECIAL.size} of ${TOTAL} changes the guard refuses do not stop the rest, with far fewer guarded saves than changes`, async (t) => {
    const poisoned = new Set([...SPECIAL].map((n) => String(revisionOf(n))));
    const { hub, docId, snapshot } = await open(t, engine, false);
    const own = annaIds(snapshot);
    assert.equal(own.length, TOTAL);
    const counter = watchSaves(hub, poisoned);
    const result = await hub.rejectAllChanges(docId, anna);

    assert.equal(result.rejectedCount, TOTAL - SPECIAL.size, result.decisionMessage);
    assert.equal(result.unresolved.length, SPECIAL.size);
    const left = annaIds(await inspect(hub, docId));
    assert.equal(left.length, SPECIAL.size, 'only the refused ones are left open');
    const leftText = (await inspect(hub, docId)).trackedChanges.filter((c) => c.author === anna).map((c) => c.newText ?? '').join('|');
    for (const n of SPECIAL) assert.ok(leftText.includes(`dopisek ${n}`), `change ${n} is still open`);
    assert.equal(result.decision?.action, 'reject_all_by_author', 'one bulk decision is recorded');
    assert.equal(result.decision?.count, TOTAL - SPECIAL.size);
    assert.equal(new Set(result.decision?.changeIds).size, TOTAL - SPECIAL.size, 'each decided change once');
    t.diagnostic(`${counter.saves} guarded saves (${counter.refused} refused) for ${TOTAL} changes`);
    assert.ok(counter.refused >= SPECIAL.size, 'the refusals were really hit');
    // One by one needs a save per change (40, plus the refused whole batch); halving needs well under 70 % of that.
    assert.ok(counter.saves <= Math.ceil(TOTAL * 0.7), `${counter.saves} guarded saves (${counter.refused} refused) for ${TOTAL} changes`);
  });

  test(`[${engine}] bulk reject by author with her comments inside her insertions equals what the single "Odrzuć" does change by change`, async (t) => {
    // Reference: the single button, change by change, on its own copy of the document.
    const reference = await open(t, engine, true);
    const own = annaIds(reference.snapshot);
    assert.equal(own.length, TOTAL);
    for (const id of own) await reference.hub.resolveChange(reference.docId, id, 'reject');
    const leftBySingles = annaIds(await inspect(reference.hub, reference.docId));
    assert.ok(leftBySingles.length >= 1, 'the guard refuses at least one rejection');
    assert.ok(leftBySingles.length <= SPECIAL.size, 'most changes can be rejected singly');

    const { hub, docId } = await open(t, engine, true);
    const counter = watchSaves(hub);
    const result = await hub.rejectAllChanges(docId, anna);
    assert.equal(result.rejectedCount, TOTAL - leftBySingles.length, result.decisionMessage);
    assert.deepEqual(annaIds(await inspect(hub, docId)), leftBySingles, 'the same changes are left open as after the single decisions');
    assert.equal(result.unresolved.length, leftBySingles.length);
    t.diagnostic(`${counter.saves} guarded saves (${counter.refused} refused) for ${TOTAL} changes`);
    assert.ok(counter.saves <= Math.ceil(TOTAL * 0.7), `${counter.saves} guarded saves (${counter.refused} refused) for ${TOTAL} changes`);
  });
}
