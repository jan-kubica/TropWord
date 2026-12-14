// D15 review regressions: a decision that collapses a foreign comment to a point gives no tolerance to other comments' order, and a paragraph's identity changes only with a real join.
import assert from 'node:assert/strict';
import test from 'node:test';
import { collectForeignElements, describeForeignInvariantViolation } from './foreign-invariant';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const anna = 'Anna Kawka';
const when = '2017-02-20T12:24:00Z';
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const reference = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const cs = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
const ce = (id: number) => `<w:commentRangeEnd w:id="${id}"/>`;
const comment = (id: number, text: string) =>
  `<w:comment w:id="${id}" w:author="${anna}" w:date="2017-02-20T12:26:00Z" w:initials="AK"><w:p><w:r><w:annotationRef/></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
const own = new Set(['Asystent', 'Mecenas Testowy']);
const markIns = `<w:pPr><w:rPr><w:ins w:id="15" w:author="${anna}" w:date="${when}"/></w:rPr></w:pPr>`;
const resolved = [{ part: 'word/document.xml', name: 'w:ins', revisionId: '15', author: anna }];
const comments = `<w:comments ${NS}>${comment(16, 'A')}</w:comments>`;
const wrap = (body: string) => `<w:document ${NS}><w:body>${body}</w:body></w:document>`;
const check = (b: string, a: string) => {
  const left = collectForeignElements(new Map([['word/document.xml', wrap(b)], ['word/comments.xml', comments]]), own);
  const right = collectForeignElements(new Map([['word/document.xml', wrap(a)], ['word/comments.xml', comments]]), own);
  return describeForeignInvariantViolation(left, right, resolved, { canonical: true });
};
const cell = (inner: string) => `<w:tc><w:tcPr/>${inner}</w:tc>`;
const table = (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid/><w:tr>${inner}</w:tr></w:tbl>`;

test('P1 (rejected inserted mark, no comment) then table then P2 with comment: changing P2 paraId must be refused', () => {
  const pPrev = `<w:p w14:paraId="00000010">${markIns}${run('Alfa')}</w:p>`;
  const tbl = table(cell(`<w:p w14:paraId="00000030">${run('cell')}</w:p>`));
  const p2 = (id: string) => `<w:p w14:paraId="${id}">${cs(16)}${run('Beta')}${ce(16)}${reference(16)}</w:p>`;
  const before = pPrev + tbl + p2('00000020');
  const afterOk = `<w:p w14:paraId="00000010">${run('Alfa')}</w:p>` + tbl + p2('00000020');
  const afterMoved = `<w:p w14:paraId="00000010">${run('Alfa')}</w:p>` + tbl + p2('00000099');
  assert.equal(check(before, afterOk), null, 'control');
  assert.ok(check(before, afterMoved), 'paraId of the comment paragraph changed (no join): should be refused');
});

test('CONTROL adjacent: P1 mark rejected, P1 and P2 join, P2 paraId kept or P1 paraId kept: accepted', () => {
  const pPrev = `<w:p w14:paraId="00000010">${markIns}${run('Alfa')}</w:p>`;
  const p2 = (id: string) => `<w:p w14:paraId="${id}">${cs(16)}${run('Beta')}${ce(16)}${reference(16)}</w:p>`;
  const before = pPrev + p2('00000020');
  const joinedKeepP2 = `<w:p w14:paraId="00000020">${run('Alfa')}${cs(16)}${run('Beta')}${ce(16)}${reference(16)}</w:p>`;
  assert.equal(check(before, joinedKeepP2), null);
});

{
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const anna = 'Anna Kawka'; const bob = 'Bartosz Nowak'; const when = '2017-02-20T12:24:00Z';
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const reference = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const cs = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
const ce = (id: number) => `<w:commentRangeEnd w:id="${id}"/>`;
const ins = (id: number, content: string, author = anna) => `<w:ins w:id="${id}" w:author="${author}" w:date="${when}">${content}</w:ins>`;
const comment = (id: number, text: string, author = anna) => `<w:comment w:id="${id}" w:author="${author}" w:date="2017-02-20T12:26:00Z" w:initials="AK"><w:p><w:r><w:annotationRef/></w:r><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
const own = new Set(['Asystent', 'Mecenas Testowy']);
const resolved = [{ part: 'word/document.xml', name: 'w:ins', revisionId: '15', author: anna }];
const comments = `<w:comments ${NS}>${comment(16, 'A')}${comment(17, 'B', bob)}</w:comments>`;
const wrap = (body: string) => `<w:document ${NS}><w:body>${body}</w:body></w:document>`;
const check = (b: string, a: string) => {
  const left = collectForeignElements(new Map([['word/document.xml', wrap(b)], ['word/comments.xml', comments]]), own);
  const right = collectForeignElements(new Map([['word/document.xml', wrap(a)], ['word/comments.xml', comments]]), own);
  return describeForeignInvariantViolation(left, right, resolved, { canonical: true });
};
const elsewhere = (b: boolean) => b ? `<w:p w14:paraId="00000001">${ins(15, run('Z'))}</w:p>` : `<w:p w14:paraId="00000001"/>`;
test('Lawyer rejects Anna insertion in ANOTHER paragraph; comment markers of Bob/Anna in paragraph 2 get their start order swapped', () => {
  const p2 = (s: string) => `<w:p w14:paraId="00000020">${s}</w:p>`;
  const before = elsewhere(true) + p2(cs(16) + cs(17) + run('Y') + ce(16) + ce(17) + reference(16) + reference(17));
  const after = elsewhere(false) + p2(cs(17) + cs(16) + run('Y') + ce(16) + ce(17) + reference(16) + reference(17));
  assert.ok(check(before, after), 'reordered comment starts must be refused');
});
}
