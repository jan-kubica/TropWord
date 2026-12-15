/**
 * Break-it round 1, item 7: zero-width characters (U+200B, U+200C, U+200D, U+2060, U+FEFF) are flagged by the pre_send audit,
 * never rejected in a proposal (a lawyer may paste them).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { validateProposeEdit } from './anchor-validator';
import { parseDocxBuffer } from './docx-model';
import { runLegalAudit } from './legal-audit';
import { buildDeterministicDocx } from '../../tests/helpers/r-tc-fixtures';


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

test('break-it 1.7: the pre_send audit flags zero-width characters, and propose_edit still accepts them', async () => {
  const model = await modelOf([
    'Zwykły akapit bez niewidocznych znaków.',
    'Kwota 1​000 zł oraz⁠ termin﻿.',
    'Para‌graf z ‍ znakiem.',
  ]);
  const report = runLegalAudit(model, ['pre_send']);
  const hits = report.findings.filter((finding) => finding.ruleId === 'zero_width');
  assert.deepEqual(hits.map((finding) => finding.anchorId), ['p_002', 'p_003']);
  assert.equal(hits[0]!.severity, 'warning');
  assert.equal(hits[0]!.category, 'pre_send');
  assert.match(hits[0]!.title, /U\+200B/);
  assert.match(hits[0]!.title, /U\+2060/);
  assert.match(hits[0]!.title, /U\+FEFF/);
  assert.ok(!hits.some((finding) => finding.anchorId === 'p_001'));

  // a ZWJ inside an emoji sequence is the emoji's, not a hidden character
  const emoji = await modelOf(['Rodzina \u{1F468}‍\u{1F469}‍\u{1F467} w umowie.']);
  assert.equal(runLegalAudit(emoji, ['pre_send']).findings.some((finding) => finding.ruleId === 'zero_width'), false);

  // not rejected in the proposals (a lawyer may paste them)
  const edit = validateProposeEdit(model, { docId: 'bi1', anchorId: 'p_001', oldText: 'Zwykły', newText: 'Zwy​kły', reason: 'Test.' });
  assert.equal(edit.ok, true);
});

