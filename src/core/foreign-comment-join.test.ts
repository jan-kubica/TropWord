/**
 * A foreign comment over a paragraph its author deleted (text and paragraph mark): accepting both joins the paragraph with
 * the next one, whose text then stands in the paragraph with the comment markers. The range check follows that join, and
 * only that: a marker that moves any other way, or a join nobody decided, is still refused. A comment marker inside the
 * author's own insertion may be unwrapped by the decision on that insertion. Synthetic data only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { collectForeignElements, describeForeignInvariantViolation } from './foreign-invariant';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const PART = 'word/document.xml';
const OWN = new Set(['Asystent']);
const anna = 'Anna Kawka';
const meta = (id: number) => `w:id="${id}" w:author="${anna}" w:date="2017-02-20T12:29:00Z"`;
const comments = `<w:comments ${W}><w:comment w:id="21" w:author="${anna}" w:date="2017-02-20T12:29:00Z"><w:p><w:r><w:t>Uwaga</w:t></w:r></w:p></w:comment></w:comments>`;
const doc = (body: string) => `<w:document ${W}><w:body>${body}</w:body></w:document>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const key = (name: string, revisionId: string) => ({ part: PART, name, revisionId, author: anna });
const resolved = [key('w:del', '22'), key('w:del', '20')];

const before = doc(
  `<w:p w14:paraId="0000000A"><w:pPr><w:rPr><w:del ${meta(20)}/></w:rPr></w:pPr><w:commentRangeStart w:id="21"/>` +
  `<w:del ${meta(22)}><w:r><w:delText>Artykuł 5.</w:delText></w:r></w:del><w:commentRangeEnd w:id="21"/><w:r><w:commentReference w:id="21"/></w:r></w:p>` +
  `<w:p w14:paraId="0000000B">${text('Strony zgodnie ustalają.')}</w:p>`,
);

const check = (after: string, keys = resolved): string | null =>
  describeForeignInvariantViolation(
    collectForeignElements(new Map([[PART, before], ['word/comments.xml', comments]]), OWN),
    collectForeignElements(new Map([[PART, after], ['word/comments.xml', comments]]), OWN),
    keys,
    { canonical: true },
  );

test('accepting the deleted text and its paragraph mark: the markers go on in the joined paragraph', () => {
  // folio keeps the id of the next paragraph for the joined one; the ooxml engine keeps its own
  for (const paraId of ['0000000A', '0000000B']) {
    assert.equal(check(doc(`<w:p w14:paraId="${paraId}"><w:commentRangeStart w:id="21"/><w:commentRangeEnd w:id="21"/><w:r><w:commentReference w:id="21"/></w:r>${text('Strony zgodnie ustalają.')}</w:p>`)), null, paraId);
  }
});

test('the joined paragraph with the markers moved over the next paragraph text is refused', () => {
  const after = doc(`<w:p w14:paraId="0000000B"><w:commentRangeStart w:id="21"/>${text('Strony zgodnie')}<w:commentRangeEnd w:id="21"/><w:r><w:commentReference w:id="21"/></w:r>${text(' ustalają.')}</w:p>`);
  assert.match(check(after) ?? '', /^nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora/);
});

test('a join of the paragraphs that nobody decided (the paragraph mark is not among the resolved changes) is refused', () => {
  const after = doc(`<w:p w14:paraId="0000000B"><w:commentRangeStart w:id="21"/><w:commentRangeEnd w:id="21"/><w:r><w:commentReference w:id="21"/></w:r>${text('Strony zgodnie ustalają.')}</w:p>`);
  assert.match(check(after, [key('w:del', '22')]) ?? '', /^nie zastosowano: /);
});

test('the markers dropped by the decision are refused', () => {
  assert.match(check(doc(`<w:p w14:paraId="0000000B">${text('Strony zgodnie ustalają.')}</w:p>`)) ?? '', /^nie zastosowano: /);
});

test('the next paragraph text changed by the join is refused', () => {
  const after = doc(`<w:p w14:paraId="0000000B"><w:commentRangeStart w:id="21"/><w:commentRangeEnd w:id="21"/><w:r><w:commentReference w:id="21"/></w:r>${text('Strony zgodnie.')}</w:p>`);
  assert.match(check(after) ?? '', /^nie zastosowano: /);
});

test('an unresolved paragraph (no deleted mark) still must keep its markers in its own paragraph', () => {
  const plainBefore = doc(`<w:p w14:paraId="0000000A"><w:commentRangeStart w:id="21"/>${text('Tekst')}<w:commentRangeEnd w:id="21"/><w:r><w:commentReference w:id="21"/></w:r></w:p><w:p w14:paraId="0000000B">${text('Dalej')}</w:p>`);
  const plainAfter = doc(`<w:p w14:paraId="0000000B"><w:commentRangeStart w:id="21"/>${text('Tekst')}<w:commentRangeEnd w:id="21"/><w:r><w:commentReference w:id="21"/></w:r>${text('Dalej')}</w:p>`);
  const out = describeForeignInvariantViolation(
    collectForeignElements(new Map([[PART, plainBefore], ['word/comments.xml', comments]]), OWN),
    collectForeignElements(new Map([[PART, plainAfter], ['word/comments.xml', comments]]), OWN),
    [],
    { canonical: true },
  );
  assert.match(out ?? '', /^nie zastosowano: /);
});
