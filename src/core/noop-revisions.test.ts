import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import {
  dropEmptyRevisionMarksXml,
  dropNoOpGridChangesXml,
  hasDuplicateRevisionIds,
  normalizeDuplicateRevisions,
  uniqueRevisionIdsXml,
} from './noop-revisions';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

async function packDocument(bodyXml: string, extraParts: Record<string, string> = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('word/document.xml', `${HEAD}<w:document ${W}><w:body>${bodyXml}</w:body></w:document>`);
  for (const [name, xml] of Object.entries(extraParts)) zip.file(name, xml);
  const full = await withPackageSkeleton(zip);
  return full.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

test('packages without duplicated revision IDs are returned unchanged (strict byte-for-byte rule)', async () => {
  const body =
    '<w:p>' +
    '<w:ins w:id="1" w:author="Jan" w:date="2026-01-01T10:00:00Z"><w:r><w:t>Wstawka</w:t></w:r></w:ins>' +
    '<w:del w:id="2" w:author="Jan" w:date="2026-01-01T10:00:00Z"/>' +
    '</w:p>' +
    '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/>' +
    '<w:tblGridChange w:id="3"><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange>' +
    '</w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const original = await packDocument(body);
  const out = await normalizeDuplicateRevisions(original);
  assert.equal(out, original, 'returns exact same Uint8Array reference when no revision w:id is duplicated');
});

test('packages with duplicated revision IDs apply (a) unique w:ids, (b) empty mark drop, (c) author-less no-op tblGridChange drop', async () => {
  const body =
    '<w:p>' +
    '<w:pPr><w:rPr><w:ins w:id="0" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"/></w:rPr></w:pPr>' +
    '<w:ins w:id="0" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"><w:r><w:t>Pierwsza</w:t></w:r></w:ins>' +
    '<w:ins w:id="0" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"><w:r><w:t xml:space="preserve"> </w:t></w:r></w:ins>' +
    '<w:del w:id="0" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"/>' +
    '<w:ins w:id="0" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"><w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r></w:ins>' +
    '<w:del w:id="0" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"><w:r><w:delText>Usunięte</w:delText></w:r></w:del>' +
    '<w:bookmarkStart w:id="0" w:name="b0"/><w:bookmarkEnd w:id="0"/>' +
    '</w:p>' +
    '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/>' +
    '<w:tblGridChange w:id="0"><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange>' +
    '</w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const original = await packDocument(body);
  const normalized = await normalizeDuplicateRevisions(original);
  assert.notEqual(normalized, original);

  const zip = await JSZip.loadAsync(normalized);
  const xml = await zip.file('word/document.xml')!.async('string');

  assert.equal(hasDuplicateRevisionIds([{ name: 'word/document.xml', xml }]), false, 'all remaining revision w:ids are unique');
  assert.doesNotMatch(xml, /<w:tblGridChange\b/, 'author-less no-op tblGridChange dropped');
  assert.match(xml, /<w:rPr><w:ins w:id="0" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"\/><\/w:rPr>/, 'paragraph mark revision kept as first holder of id 0');
  assert.match(xml, /<w:ins w:id="1" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"><w:r><w:t>Pierwsza<\/w:t><\/w:r><\/w:ins>/, 'first content insertion renumbered and content/author/date intact');
  assert.match(xml, /<w:ins w:id="2" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"><w:r><w:t xml:space="preserve"> <\/w:t><\/w:r><\/w:ins>/, 'space-only insertion is NOT dropped');
  assert.match(xml, /<w:del w:id="3" w:author="Druga Strona" w:date="2026-02-01T09:00:00Z"><w:r><w:delText>Usunięte<\/w:delText><\/w:r><\/w:del>/, 'real deletion renumbered and kept');
  assert.match(xml, /<w:bookmarkStart w:id="0" w:name="b0"\/><w:bookmarkEnd w:id="0"\/>/, 'bookmark w:id is untouched');
});

test('dropNoOpGridChangesXml preserves authored or grid-changing tblGridChange', () => {
  const authored =
    '<w:tblGrid><w:gridCol w:w="1000"/>' +
    '<w:tblGridChange w:id="0" w:author="Jan"><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid></w:tblGridChange>' +
    '</w:tblGrid>';
  assert.equal(dropNoOpGridChangesXml(authored), authored);

  const changed =
    '<w:tblGrid><w:gridCol w:w="1000"/>' +
    '<w:tblGridChange w:id="0"><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid></w:tblGridChange>' +
    '</w:tblGrid>';
  assert.equal(dropNoOpGridChangesXml(changed), changed);
});

test('dropEmptyRevisionMarksXml keeps non-text run content (tabs, comment references) and paragraph marks', () => {
  const xml =
    `<w:document ${W}><w:body><w:p>` +
    '<w:pPr><w:rPr><w:del w:id="0" w:author="Jan"/></w:rPr></w:pPr>' +
    '<w:ins w:id="1" w:author="Jan"><w:r><w:tab/></w:r></w:ins>' +
    '<w:del w:id="2" w:author="Jan"><w:r><w:commentReference w:id="1"/></w:r></w:del>' +
    '<w:del w:id="3" w:author="Jan"><w:r><w:rPr><w:b/></w:rPr></w:r></w:del>' +
    '</w:p></w:body></w:document>';
  const out = dropEmptyRevisionMarksXml(xml);
  assert.match(out, /w:id="0"/, 'paragraph mark kept');
  assert.match(out, /w:id="1"/, 'tab insertion kept');
  assert.match(out, /w:id="2"/, 'commentReference deletion kept');
  assert.doesNotMatch(out, /w:id="3"/, 'run without content dropped');
});

test('uniqueRevisionIdsXml renumbers across multiple word/*.xml parts preserving first holder', () => {
  const doc = `<w:document ${W}><w:body><w:p><w:ins w:id="0" w:author="A"><w:r><w:t>Body</w:t></w:r></w:ins></w:p></w:body></w:document>`;
  const hdr = `<w:hdr ${W}><w:p><w:ins w:id="0" w:author="B"><w:r><w:t>Header</w:t></w:r></w:ins></w:p></w:hdr>`;
  const out = uniqueRevisionIdsXml([
    { name: 'word/document.xml', xml: doc },
    { name: 'word/header1.xml', xml: hdr },
  ]);
  assert.equal(out.has('word/document.xml'), false, 'first holder in document.xml keeps w:id="0"');
  assert.match(out.get('word/header1.xml') ?? '', /w:id="1" w:author="B"/, 'duplicate in header1.xml gets w:id="1"');
});
