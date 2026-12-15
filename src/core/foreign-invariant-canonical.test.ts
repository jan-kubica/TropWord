/**
 * The canonical identity of a foreign element ignores spelling that carries no meaning (Candy, Google Docs, 2026-12-15):
 * folio's own bookkeeping attributes (`folio:keptCut`) and the spelling of on/off properties (`<w:i/>` = `<w:i w:val="1"/>`).
 * Real changes (a property turned off, added or removed, another attribute) still count. Synthetic data only.
 */
import assert from 'node:assert/strict';
import test from 'node:test';
import { canonicalForeignXmlIn } from './foreign-invariant';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const FOLIO = 'xmlns:folio="urn:stella:folio:review-history:1"';
const scope = `${W} ${FOLIO}`;
const ins = (rPr: string) => `<w:ins w:id="5" w:author="Anna Kawka" w:date="2023-03-07T12:32:00Z"><w:r><w:rPr>${rPr}</w:rPr><w:t>Regulamin;</w:t></w:r></w:ins>`;
const same = (a: string, b: string) => canonicalForeignXmlIn(a, scope) === canonicalForeignXmlIn(b, scope);

test('on/off property spellings are the same element', () => {
  for (const on of ['<w:i/>', '<w:i w:val="1"/>', '<w:i w:val="true"/>', '<w:i w:val="on"/>']) {
    assert.ok(same(ins('<w:b w:val="0"/><w:i w:val="1"/>'), ins(`<w:b w:val="false"/>${on}`)), on);
  }
  assert.ok(same(`<w:p><w:pPr><w:keepNext w:val="1"/></w:pPr></w:p>`, `<w:p><w:pPr><w:keepNext/></w:pPr></w:p>`));
});

test('a real property change still counts', () => {
  assert.ok(!same(ins('<w:i/>'), ins('<w:i w:val="0"/>')), 'italics turned off');
  assert.ok(!same(ins('<w:i/>'), ins('')), 'italics removed');
  assert.ok(!same(ins('<w:i/>'), ins('<w:i/><w:b/>')), 'bold added');
  assert.ok(!same(ins('<w:u w:val="single"/>'), ins('<w:u w:val="double"/>')), 'not an on/off property');
});

test('folio bookkeeping attributes are not part of the identity; other attributes are', () => {
  const marker = '<w:commentRangeEnd w:id="0"/>';
  assert.ok(same(marker, '<w:commentRangeEnd w:id="0" folio:keptCut="{&quot;version&quot;:2}"/>'));
  assert.ok(!same(marker, '<w:commentRangeEnd w:id="1"/>'));
  assert.ok(!same(marker, `<w:commentRangeEnd w:id="0" xmlns:x="urn:other" x:note="1"/>`));
  assert.ok(!same(marker, `<w:commentRangeEnd w:id="0" xmlns:x="urn:stella:folioX" x:note="1"/>`), 'only folio\'s own namespace, as the export stripper reads it');
});
