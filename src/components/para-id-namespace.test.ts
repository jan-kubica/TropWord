/**
 * The window reads paragraph ids by the w14 NAMESPACE, with either quote style (the same helpers as the hub:
 * core/para-ids.ts), and decodes text with core/xml-text.ts. Before, conflict-edits.ts and docx-package-cache.ts
 * hardcoded `w14:paraId="…"`: a document that binds the w14 namespace to another prefix, or writes the attribute with
 * single quotes, lost every paragraph id there. Synthetic fixtures only.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { docxParagraphTexts } from './conflict-edits';
import { paragraphSignaturesOfXml } from './docx-package-cache';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W14_URI = 'http://schemas.microsoft.com/office/word/2010/wordml';

/** Another prefix for the w14 namespace and single quotes; `w14:` here is bound to something else and must be ignored. */
const OTHER_PREFIX = [
  `<w:document ${W} xmlns:x="${W14_URI}" xmlns:w14="urn:example:not-w14"><w:body>`,
  `<w:p x:paraId='0000000A' x:textId='11111111' w:rsidR="00AA00AA"><w:r><w:t>Jan &amp; Anna &#x20AC;5</w:t></w:r></w:p>`,
  `<w:p x:paraId="0000000B" w14:paraId="0000000C"><w:r><w:t>Drugi</w:t></w:r><w:r><w:delText>skreślony</w:delText></w:r></w:p>`,
  `</w:body></w:document>`,
].join('');

async function docx(documentXml: string): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file('word/document.xml', documentXml);
  return zip.generateAsync({ type: 'arraybuffer' });
}

test('docxParagraphTexts finds paragraph ids by the w14 namespace (any prefix, either quote) and decodes entities', async () => {
  const texts = await docxParagraphTexts(await docx(OTHER_PREFIX));
  assert.deepEqual([...texts!.entries()], [['0000000A', 'Jan & Anna €5'], ['0000000B', 'Drugi']]);
});

test('docxParagraphTexts still reads the usual w14: prefix with double quotes', async () => {
  const xml = `<w:document ${W} xmlns:w14="${W14_URI}"><w:body><w:p w14:paraId="0000000d"><w:r><w:t>Zwykły</w:t></w:r></w:p></w:body></w:document>`;
  assert.deepEqual([...(await docxParagraphTexts(await docx(xml)))!.entries()], [['0000000D', 'Zwykły']]);
});

test('paragraphSignaturesOfXml names paragraphs by the w14 namespace and leaves the ids and volatile attributes out of the signature', () => {
  const signatures = paragraphSignaturesOfXml(OTHER_PREFIX)!;
  assert.deepEqual(signatures.map(([name]) => name), ['0000000A', '0000000B']);
  assert.ok(!signatures[0]![1].includes('0000000A') && !signatures[0]![1].includes('11111111') && !signatures[0]![1].includes('rsidR'), signatures[0]![1]);
  // the same paragraph with other ids / rsids / quotes has the same signature
  const again = OTHER_PREFIX.replace("x:paraId='0000000A'", 'x:paraId="0000000A"').replace('11111111', '22222222').replace('00AA00AA', '00BB00BB');
  assert.equal(paragraphSignaturesOfXml(again)![0]![1], signatures[0]![1]);
  // but a changed text is a different signature
  assert.notEqual(paragraphSignaturesOfXml(OTHER_PREFIX.replace('Jan &amp;', 'Jan i'))![0]![1], signatures[0]![1]);
});

test('paragraphSignaturesOfXml gives a paragraph without a paraId the name of the closest earlier one, and null when there is none', () => {
  const noId = `<w:document ${W} xmlns:x="${W14_URI}"><w:body><w:p><w:r><w:t>a</w:t></w:r></w:p></w:body></w:document>`;
  assert.equal(paragraphSignaturesOfXml(noId), null);
  const second = `<w:document ${W} xmlns:x="${W14_URI}"><w:body><w:p x:paraId='0000000A'/><w:p><w:r><w:t>b</w:t></w:r></w:p></w:body></w:document>`;
  assert.deepEqual(paragraphSignaturesOfXml(second)!.map(([name]) => name), ['0000000A', '0000000A']);
});
