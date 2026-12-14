/**
 * R5b-B (cross-family review of folio-r5b).
 * B1: a foreign comment whose range covers (or starts right at) an insertion of the assistant. Typography must keep the
 * range on exactly the text it covered, on both engines; and the foreign guard alone must see a range boundary that
 * moved from one side of an own insertion to the other (the reading without own insertions does not see it).
 * B2: single-letter words one after another in an insertion of the assistant (`a w`, `i w`) get their no-break spaces
 * in one typography call, on both engines, with the same text. Synthetic data only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { DocumentSnapshot } from '../core/types';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { ENGINE_KINDS, type EngineKind } from '../../tests/helpers/engines';
import { collectForeignElements, describeForeignInvariantViolation } from '../core/foreign-invariant';
import type { ForeignChangeKey } from '../core/ooxml-engine';
import { applyPolishTypographyToText } from '../core/legal-audit';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const OWN = new Set(['Asystent']);
const COMMENTS = `<?xml version="1.0"?><w:comments ${W}><w:comment w:id="1" w:author="Kontrahent" w:date="2024-01-01T00:00:00Z" w:initials="K"><w:p><w:r><w:t>Uwaga kontrahenta</w:t></w:r></w:p></w:comment></w:comments>`;
const doc = (paragraph: string) => `<?xml version="1.0"?><w:document ${W}><w:body>${paragraph}</w:body></w:document>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (id: number, text: string) => `<w:ins w:id="${id}" w:author="Asystent" w:date="2024-02-01T00:00:00Z">${run(text)}</w:ins>`;
const START = '<w:commentRangeStart w:id="1"/>';
const END = '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>';

const guard = (before: string, after: string, resolved: ForeignChangeKey[] = [], canonical = true) =>
  describeForeignInvariantViolation(
    collectForeignElements(new Map([['word/document.xml', doc(before)], ['word/comments.xml', COMMENTS]]), OWN),
    collectForeignElements(new Map([['word/document.xml', doc(after)], ['word/comments.xml', COMMENTS]]), OWN),
    resolved,
    { canonical },
  );

for (const canonical of [true, false]) {
  const label = canonical ? 'canonical (folio)' : 'byte (ooxml)';
  test(`R5b-B1 guard ${label}: a range end that moved from after an own insertion to before it is a violation`, () => {
    const before = `<w:p>${START}${run('Umowa ')}${ins(2, 'w domu - 5 zł')}${END}${run(' koniec.')}</w:p>`;
    const after = `<w:p>${START}${run('Umowa ')}${END}${ins(2, 'w domu - 5 zł')}${run(' koniec.')}</w:p>`;
    assert.notEqual(guard(before, after, [], canonical), null);
  });

  test(`R5b-B1 guard ${label}: a range start that moved from before an own insertion to after it is a violation`, () => {
    const before = `<w:p>${run('Umowa ')}${START}${ins(2, 'w domu - 5 zł')}${run(' koniec.')}${END}</w:p>`;
    const after = `<w:p>${run('Umowa ')}${ins(2, 'w domu - 5 zł')}${START}${run(' koniec.')}${END}</w:p>`;
    assert.notEqual(guard(before, after, [], canonical), null);
  });

  test(`R5b-B1 guard ${label}: a range boundary inside an own insertion that moved to its edge is a violation`, () => {
    const before = `<w:p>${run('Umowa ')}${ins(2, 'w domu ')}${START}${ins(2, '- 5 zł')}${run(' koniec.')}${END}</w:p>`;
    const after = `<w:p>${run('Umowa ')}${START}${ins(2, 'w domu - 5 zł')}${run(' koniec.')}${END}</w:p>`;
    assert.notEqual(guard(before, after, [], canonical), null);
  });

  test(`R5b-B1 guard ${label}: what keeps the range where it was is not a violation`, () => {
    const before = `<w:p>${START}${run('Umowa ')}${ins(2, 'w domu - 5 zł')}${END}${run(' koniec.')}</w:p>`;
    // R5b-C: the insertion at the range end rewritten (typography, a new w:id) is a violation now: with a boundary at it,
    // the text of an own insertion may not change (src/hub/r5c-range.test.ts has the whole table).
    assert.notEqual(guard(before, `<w:p>${START}${run('Umowa ')}${ins(9, 'w\u00a0domu – 5\u00a0zł')}${END}${run(' koniec.')}</w:p>`, [], canonical), null);
    // the insertion rejected (it is resolved by the action)
    const key: ForeignChangeKey = { part: 'word/document.xml', name: 'w:ins', revisionId: '2', author: 'Asystent' };
    assert.equal(guard(before, `<w:p>${START}${run('Umowa ')}${END}${run(' koniec.')}</w:p>`, [key], canonical), null);
    // the insertion accepted
    assert.equal(guard(before, `<w:p>${START}${run('Umowa ')}${run('w domu - 5 zł')}${END}${run(' koniec.')}</w:p>`, [key], canonical), null);
    // a new proposal elsewhere in the paragraph
    assert.equal(guard(before, `<w:p>${START}${run('Umowa ')}${ins(2, 'w domu - 5 zł')}${END}${run(' koniec')}${ins(3, ' nowy')}${run('.')}</w:p>`, [], canonical), null);
  });
}

async function open(t: TestContext, engine: EngineKind, body: string) {
  const zip = new JSZip();
  zip.file('word/document.xml', doc(body));
  if (body.includes('commentRangeStart')) zip.file('word/comments.xml', COMMENTS);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-r5b-review-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, 'Przeglad.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy');
  const opened = await hub.openDocument('Przeglad.docx');
  return { hub, docId: opened.docId, dir };
}

const typography = async (hub: LexDocxHubService, docId: string) =>
  await hub.executeMcpTool('apply_typography', { docId, scope: 'new_changes_only' }) as { status: string; reason?: string; updatedSegments?: number };
const inspect = async (hub: LexDocxHubService, docId: string) =>
  await hub.executeMcpTool('inspect_document', { docId }) as DocumentSnapshot;

/** The text between the comment's range start and end in the saved working copy (all text, inserted included). */

const B1_CASES = {
  'covers the insertion': `<w:p>${START}${run('Umowa ')}${ins(2, 'w domu - 5 zł')}${END}${run(' koniec.')}</w:p>`,
  'starts right before the insertion': `<w:p>${run('Umowa ')}${START}${ins(2, 'w domu - 5 zł')}${run(' koniec.')}${END}</w:p>`,
};

for (const engine of ENGINE_KINDS) {
  for (const [name, body] of Object.entries(B1_CASES) as Array<[string, string]>) {
    test(`[${engine}] R5b-B1 typography of an insertion where a foreign comment range ${name} is refused (R5b-C), the document stays`, async (t) => {
      const { hub, docId } = await open(t, engine, body);
      const result = await typography(hub, docId);
      // R5b-C: a foreign comment boundary at the insertion: the insertion is not rewritten (refusal), on both engines.
      assert.equal(result.status, 'rejected', 'the range would change');
      assert.deepEqual((await inspect(hub, docId)).anchors.map((anchor) => anchor.visibleText), ['Umowa w domu - 5 zł koniec.']);
    });
  }

  for (const phrase of ['a w szczególności termin.', 'i w terminie', 'z a i w domu']) {
    test(`[${engine}] R5b-B2 typography of single-letter words one after another („${phrase}”) in an insertion of the assistant`, async (t) => {
      const { hub, docId } = await open(t, engine, `<w:p>${run('Umowa ')}${ins(2, phrase)}${run(' koniec.')}</w:p>`);
      const result = await typography(hub, docId);
      assert.equal(result.status, 'applied', result.reason);
      const expected = `Umowa ${phrase.replace(/(^|\s)(\p{L}) /gu, '$1$2 ').replace(/(^|\s)(\p{L}) /gu, '$1$2 ')} koniec.`;
      const snapshot = await inspect(hub, docId);
      assert.deepEqual(snapshot.anchors.map((anchor) => anchor.visibleText), [expected]);
      assert.equal(snapshot.trackedChanges.filter((change) => change.author === 'Asystent').length, 1);
    });
  }
}

test('R5b-B2 the typography rules give the final text in one pass (a second pass changes nothing)', () => {
  for (const text of ['a w szczególności termin', 'z a i w domu', 'Cena "x" - 10 zł, art. 5 i o tym', '(a w) „i o” u z']) {
    const once = applyPolishTypographyToText(text);
    assert.equal(applyPolishTypographyToText(once), once, text);
    assert.doesNotMatch(once, /(^|[\s(„])[wziaouWZIAOU] (?=\S)/u, text);
  }
});
