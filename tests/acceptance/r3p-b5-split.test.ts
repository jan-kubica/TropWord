/**
 * R3p B5 (Sol's review of R3o, reviewer probe): the comment guards refused an ordinary lawyer save. A tracked Enter
 * (splitBlock) at the start of an assistant comment's range moves the range's start into a new paragraph with a new
 * w14:paraId, and both guards (the window's story-guard.ts and the hub's editor save) read that as tampering.
 * The lawyer must be able to press Enter or type anywhere in or around a protected comment's range. The split at the
 * start, the middle and the end of the range is accepted by both guards on both engines; moving the comment's range to
 * other text is still refused.
 * Real FolioDocxReviewer (folio-core splitBlock and replaceInBlock) and the real hub over synthetic fixtures.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { FolioDocxReviewer } from '@stll/folio-core/server';
import { docxForeignPartChanges } from '../../src/components/story-guard';
import { ENGINES, LAWYER, call, inspect, openCase, type Case } from './helpers';
import type { EngineKind } from '../helpers/engines';


const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const run = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const para = (id: string, s: string) => `<w:p w14:paraId="${id}">${s}</w:p>`;
const doc = (content: string) => `<w:document xmlns:w="${ns}" xmlns:w14="${w14}"><w:body>${content}<w:sectPr/></w:body></w:document>`;
const first = 'A1000001';
const second = 'A1000002';
const SENTENCE = 'Prefix commented suffix.';

async function minimalBytes(xml = doc(para(first, run(SENTENCE)) + para(second, run('Last clause.')))): Promise<Buffer> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', xml.replace(/ w14:paraId="[^"]+"/g, ''));
  return zip.generateAsync({ type: 'nodebuffer' });
}

const exact = (bytes: Uint8Array): ArrayBuffer => {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
};

/** The window guard and the hub's editor save on the same saved bytes; both must say what the save did. */
async function guarded(c: Case, before: { bytes: Uint8Array; docRevision: unknown }, after: Uint8Array) {
  const window = await docxForeignPartChanges(exact(after), exact(before.bytes), LAWYER);
  const hub = await c.hub.editorSave(c.docId, before.docRevision as never, new Uint8Array(after));
  return { window, hub };
}

/** An assistant comment on 'commented' in the sentence, as the hub holds it before the lawyer's save. */
async function withAssistantComment(engine: EngineKind, t: { after: (fn: () => unknown) => void }) {
  const c = await openCase(engine, 'probe', LAWYER, await minimalBytes());
  t.after(c.cleanup);
  const { anchorId } = (await inspect(c)).anchors[0];
  const made = await call(c, 'propose_comment', { anchorId, quote: 'commented', body: 'Protected comment.' });
  assert.equal(made.status, 'applied', made.reason);
  const before = await c.hub.getWorkingCopy(c.docId);
  return { c, before };
}

/** The lawyer's tracked Enter at `offset` of the sentence (folio-core splitBlock), saved as the window would send it. */
async function lawyerSplits(c: Case, before: { bytes: Uint8Array }, offset: number): Promise<Uint8Array> {
  const reviewer = await FolioDocxReviewer.fromBuffer(exact(before.bytes), { author: LAWYER });
  const block = reviewer.snapshot().blocks.find((b) => b.text === SENTENCE);
  assert.ok(block);
  const result = reviewer.applyDocumentOperations({
    version: 1,
    mode: 'tracked-changes',
    operations: [{ id: 'enter', type: 'splitBlock', blockId: block.id, offset }],
  }, { undefinedReferences: 'refuse' });
  assert.equal(result.applied.length, 1, JSON.stringify(result));
  const saved = await reviewer.save({ repack: 'allow' });
  assert.ok('buffer' in saved, JSON.stringify(saved));
  return new Uint8Array(saved.buffer);
}

const SPLITS: Array<[string, number]> = [
  ['at the start of the range', 'Prefix '.length],
  ['in the middle of the range', 'Prefix comm'.length],
  ['at the end of the range', 'Prefix commented'.length],
];

for (const engine of ENGINES) {
  for (const [where, offset] of SPLITS) {
    test(`${engine}: a lawyer's tracked Enter ${where} is an ordinary save, accepted by both guards`, async (t) => {
      const { c, before } = await withAssistantComment(engine, t);
      const out = await lawyerSplits(c, before, offset);
      const { window, hub } = await guarded(c, before, out);
      assert.deepEqual(window, []);
      assert.equal(hub.status, 'applied', JSON.stringify(hub));
    });
  }
}

/**
 * Tampering stays refused: the comment's range is moved from 'commented' to 'suffix.' (the comment's w:id and paraId
 * stay; the markers move). Both guards must refuse it. Done on the working copy's own XML so only the anchor changes.
 */
for (const engine of ENGINES) {
  test(`${engine}: moving the comment's range to other text is refused by both guards`, async (t) => {
    const { c, before } = await withAssistantComment(engine, t);
    const zip = await JSZip.loadAsync(before.bytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    const id = /commentRangeStart w:id="(\d+)"/.exec(xml)?.[1];
    assert.ok(id, 'the working copy holds the assistant comment range');
    // The same paragraph (its w14:paraId and text kept), with the range on 'suffix.' instead of where the engine put it.
    const moved = xml.replace(/(<w:p [^>]*>)[\s\S]*?(<\/w:p>)/, (_m, open: string, close: string) => `${open}`
      + `<w:r><w:t xml:space="preserve">Prefix commented </w:t></w:r>`
      + `<w:commentRangeStart w:id="${id}"/><w:r><w:t xml:space="preserve">suffix.</w:t></w:r><w:commentRangeEnd w:id="${id}"/>`
      + `<w:r><w:commentReference w:id="${id}"/></w:r>${close}`);
    assert.notEqual(moved, xml);
    zip.file('word/document.xml', moved);
    const after = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
    const { window, hub } = await guarded(c, before, after);
    assert.notDeepEqual(window, []);
    assert.equal(hub.status, 'rejected', JSON.stringify(hub));
  });
}
