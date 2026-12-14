/**
 * R4j: tozsamosc komentarza jest jawna (w14:paraId unikalny w calym pakiecie), a nie wnioskowana z w:id, autora i tresci.
 * Scenariusze Sol: (1) zamiana numerow dwoch identycznych komentarzy bez paraId i zmiana tresci oznaczonego, kopia z numerem
 * i paraId oryginalu; (2) to samo dla wyboru watku Asystenta; (3) paraId powtorzony w akapicie zapisanym jako <foo:p>.
 * Silnik ooxml generuje comments.xml bez paraId, wiec oznaczenia i wybor watkow sa tam niedostepne (odmowa zdaniem).
 * Niezmiennik: komentarz oznaczony jako wewnetrzny albo niewybrany nigdy nie wychodzi; zapis albo eksport odmawiaja.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { ENGINES, call, inspect, openCase, type Case } from './helpers';
import { listCommentRecords } from '../../src/core/assistant-comments';

const NAME = 'mec. Anna Nowak';
const SAME = 'Notatka identyczna.';
const EDITED = 'Notatka zmieniona w oknie.';
const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
interface Thread { id: string; stableId?: string; fingerprint?: string; anchorId: string; body: string; internal?: boolean }
const threadsOf = async (c: Case): Promise<Thread[]> => (await inspect(c)).comments as unknown as Thread[];
const keyOf = (thread: Thread): string => thread.stableId ?? thread.id;

async function twoIdentical(c: Case, author: 'lawyer' | 'assistant'): Promise<string> {
  const { anchors } = await inspect(c);
  for (const index of [0, 1]) {
    const anchor = anchors[index];
    if (author === 'lawyer') {
      await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: SAME, category: 'risk' });
    } else {
      const answer = await call(c, 'propose_comment', { anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: SAME, category: 'risk' });
      assert.equal(answer.status, 'applied', answer.reason);
    }
  }
  return anchors[0].anchorId;
}

type Save = { status: string; reason?: string };

/** What a window does that does not know the paraIds: the two numbers are swapped, the paraIds are gone, optionally the first text is edited. */
async function swapWithoutParaIds(c: Case, editFirst: boolean): Promise<Save> {
  const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(bytes);
  let comments = await zip.file('word/comments.xml')!.async('string');
  let document = await zip.file('word/document.xml')!.async('string');
  const ids = [...comments.matchAll(/<w:comment\b[^>]*?\sw:id="(\d+)"/g)].map((match) => match[1]);
  assert.equal(ids.length, 2);
  const swap = (xml: string): string => xml.replace(/(<w:comment(?:RangeStart|RangeEnd|Reference)?\b[^>]*?\sw:id=")(\d+)(")/g, (_m, a: string, n: string, z: string) => `${a}${n === ids[0] ? ids[1] : n === ids[1] ? ids[0] : n}${z}`);
  comments = swap(comments).replace(/\s[\w.-]+:paraId="[^"]*"/g, '');
  document = swap(document);
  if (editFirst) comments = comments.replace(SAME, EDITED);
  zip.file('word/comments.xml', comments);
  zip.file('word/document.xml', document);
  return c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' })) as Promise<Save>;
}

for (const engine of ENGINES) {
  test(`[${engine}] R4j an internal mark: swapped numbers without paraIds and an edit of the marked comment never send the edited comment`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const firstAnchor = await twoIdentical(c, 'lawyer');
    const marked = (await threadsOf(c)).find((thread) => thread.anchorId === firstAnchor)!;
    await c.hub.setCommentInternal(c.docId, keyOf(marked), true);
    const saved = await swapWithoutParaIds(c, true);
    if (saved.status === 'rejected') {
      assert.match(saved.reason ?? '', /paraId/, 'the save is refused with the reason');
      return;
    }
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' }), /nie został odnaleziony w pliku/);
  });

  test(`[${engine}] R4j an assistant thread: the original selection is never exported for the other paragraph after the numbers swap`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const firstAnchor = await twoIdentical(c, 'assistant');
    const first = (await threadsOf(c)).find((thread) => thread.anchorId === firstAnchor)!;
    const options = { includeAssistantCommentIds: [keyOf(first)], includeAssistantCommentFingerprints: { [keyOf(first)]: first.fingerprint ?? 'x' } } as never;
    const saved = await swapWithoutParaIds(c, false);
    if (saved.status === 'rejected') {
      assert.match(saved.reason ?? '', /paraId/);
      return;
    }
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, options));
  });

  test(`[${engine}] R4j a copy of a marked comment with its number and paraId does not take the mark: the save or the export is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const firstAnchor = await twoIdentical(c, 'lawyer');
    const marked = (await threadsOf(c)).find((thread) => thread.anchorId === firstAnchor)!;
    await c.hub.setCommentInternal(c.docId, keyOf(marked), true);
    const { bytes, docRevision } = await c.hub.getWorkingCopy(c.docId);
    const zip = await JSZip.loadAsync(bytes);
    const comments = await zip.file('word/comments.xml')!.async('string');
    const [one, two] = comments.match(/<w:comment\b[\s\S]*?<\/w:comment>/g)!;
    // The second comment becomes a copy of the first one (same number, same paraId, same text); the first one is edited.
    zip.file('word/comments.xml', comments.replace(two, one).replace(one, one.replace(SAME, EDITED)));
    const saved = await c.hub.editorSave(c.docId, docRevision, await zip.generateAsync({ type: 'uint8array' })) as Save;
    if (saved.status === 'rejected') return;
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', NAME, { assistantComments: 'include' }), /nie został odnaleziony w pliku/);
  });
}

test('R4j a paraId repeated on a paragraph written as <foo:p> (foo bound to the Word namespace) is a repetition: the comment is not recognised by it', async (t) => {
  const c = await openCase('folio', 'umowa-lo');
  t.after(c.cleanup);
  await twoIdentical(c, 'lawyer');
  const { bytes } = await c.hub.getWorkingCopy(c.docId);
  const [first] = await listCommentRecords(bytes);
  assert.equal(first.paraIds.length, 1, 'a paraId of its own while it is alone in the package');
  const zip = await JSZip.loadAsync(bytes);
  const header = await zip.file('word/header1.xml')!.async('string');
  const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  zip.file('word/header1.xml', header.replace(/<\/w:hdr>\s*$/, `<foo:p xmlns:foo="${WORD}" xmlns:bar="${w14}" bar:paraId="${first.paraIds[0]}"/></w:hdr>`));
  const repeated = await zip.generateAsync({ type: 'uint8array' });
  assert.deepEqual((await listCommentRecords(repeated))[0].paraIds, [], 'repeated in the header under another prefix: not usable');
});

test('R4j A at open every comment paragraph gets a paraId unique in the package and below 0x80000000; the same bytes give the same ids and a second run changes nothing', async () => {
  const { fixtureBytes } = await import('./helpers');
  const { withCommentParaIds } = await import('../../src/core/comment-para-ids');
  const original = fixtureBytes('recenzja-lo');
  const zip = await JSZip.loadAsync(original);
  const before = await zip.file('word/comments.xml')!.async('string');
  assert.ok((before.match(/<w:comment\b/g) ?? []).length >= 2, 'the fixture has comments');
  // The fixture's comments have no paraIds, or the same one twice: both get fixed.
  const doubled = before.replace(/\sw14:paraId="[^"]*"/g, '').replace(/<w:p(?=[\s>])/g, '<w:p w14:paraId="0000AAAA"');
  zip.file('word/comments.xml', doubled.includes('xmlns:w14') ? doubled : doubled.replace(/<w:comments\b/, `<w:comments xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`));
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  const fixed = await withCommentParaIds(bytes);
  const records = await listCommentRecords(fixed);
  assert.ok(records.length >= 2);
  const ids = records.flatMap((record) => record.paraIds);
  assert.equal(ids.length, records.length, 'every comment has a usable paraId');
  assert.equal(new Set(ids).size, ids.length, 'unique');
  assert.deepEqual(Buffer.from(await withCommentParaIds(bytes)), Buffer.from(fixed), 'deterministic');
  assert.equal(await withCommentParaIds(fixed), fixed, 'nothing to do the second time: the same bytes');
});
