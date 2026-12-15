/**
 * Break-it round 1, item 8: control characters are refused in `reason` and `legalBasis` as they are in newText / text / body.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { validateInsertParagraph, validateProposeComment, validateProposeEdit } from './anchor-validator';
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

test('break-it 1.8: control characters are refused in reason and legalBasis too', async () => {
  const model = await modelOf(['Kwota wynagrodzenia wynosi 1000 zł.']);
  const edit = (patch: Record<string, unknown>) => validateProposeEdit(model, { docId: 'bi1', anchorId: 'p_001', oldText: '1000', newText: '2000', reason: 'Test.', ...patch } as never);
  const reason = edit({ reason: 'Powód\u0001 zmiany' });
  assert.equal(reason.ok, false);
  assert.match(why(reason), /pole reason zawiera znak niedozwolony w XML \(U\+0001\)/);
  const basis = edit({ legalBasis: ['art. 353\u0007 k.c.'] });
  assert.equal(basis.ok, false);
  assert.match(why(basis), /pole legalBasis zawiera znak niedozwolony w XML \(U\+0007\)/);
  assert.equal(edit({}).ok, true);

  const insert = (patch: Record<string, unknown>) => validateInsertParagraph(model, { docId: 'bi1', afterAnchorId: 'p_001', text: 'Nowy akapit.', reason: 'Test.', ...patch } as never);
  assert.match(why(insert({ reason: 'x\u0001' })), /pole reason zawiera znak niedozwolony w XML \(U\+0001\)/);
  assert.match(why(insert({ legalBasis: ['art. 1\u0002 k.c.'] })), /pole legalBasis zawiera znak niedozwolony/);

  const comment = (patch: Record<string, unknown>) => validateProposeComment(model, { docId: 'bi1', anchorId: 'p_001', quote: '1000', body: 'Uwaga.', ...patch } as never);
  assert.match(why(comment({ legalBasis: ['art. 1\u0002 k.c.'] })), /pole legalBasis zawiera znak niedozwolony/);
  assert.equal(comment({}).ok, true);
});
