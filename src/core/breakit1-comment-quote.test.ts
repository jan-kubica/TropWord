/**
 * Break-it round 1, item 3: propose_comment refuses a quote that occurs more than once in the paragraph (propose_edit already
 * refuses an ambiguous oldText) instead of silently anchoring to the first occurrence.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { validateProposeComment, validateProposeEdit } from './anchor-validator';
import { parseDocxBuffer } from './docx-model';
import { buildDeterministicDocx } from '../../tests/helpers/r-tc-fixtures';

const why = (result: { ok: boolean }): string => (result as { reason?: string }).reason ?? '';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function modelOf(paragraphs: string[]) {
  const body = paragraphs.map((text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`).join('');
  const bytes = await buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
    },
  });
  return parseDocxBuffer(new Uint8Array(bytes), { docId: 'bi1', fileName: 'bi1.docx' });
}

test('break-it 1.3: propose_comment refuses an ambiguous quote and accepts a unique one', async () => {
  const model = await modelOf(['Kara umowna wynosi 100 zł, a druga kara umowna 200 zł.']);
  const ambiguous = validateProposeComment(model, { docId: 'bi1', anchorId: 'p_001', quote: 'kara umowna', body: 'Uwaga.' });
  // "Kara umowna" at the start is another case: only the lowercase occurrence counts, so use a quote that occurs twice exactly
  const twice = validateProposeComment(model, { docId: 'bi1', anchorId: 'p_001', quote: 'zł', body: 'Uwaga.' });
  assert.equal(twice.ok, false);
  assert.match(why(twice), /niejednoznaczne dopasowanie cytatu \(znaleziono 2 wystąpienia/);
  assert.match(why(twice), /quote/);
  assert.equal(ambiguous.ok, true, 'a quote that occurs once is anchored');
  const unique = validateProposeComment(model, { docId: 'bi1', anchorId: 'p_001', quote: '200 zł', body: 'Uwaga.' });
  assert.equal(unique.ok, true);
  // propose_edit says the same about oldText
  const edit = validateProposeEdit(model, { docId: 'bi1', anchorId: 'p_001', oldText: 'zł', newText: 'PLN', reason: 'x' });
  assert.equal(edit.ok, false);
  assert.match(why(edit), /niejednoznaczne dopasowanie/);
});

