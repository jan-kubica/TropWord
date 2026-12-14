/**
 * R2: the scope guard (changed parts and paragraphs only where the operation works) and the canonical identity of
 * foreign elements used with the folio engine. Each refusal sentence is checked here against the condition it names.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { describeScopeViolation } from './scope-guard';
import { canonicalForeignXml } from './foreign-invariant';
import { mapOffsets, pairAnchors } from './folio-engine-session';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const para = (text: string, paraId?: string) =>
  `<w:p${paraId ? ` w14:paraId="${paraId}"` : ''}><w:r><w:t>${text}</w:t></w:r></w:p>`;
const doc = (...paragraphs: string[]) => `<?xml version="1.0"?><w:document ${W}><w:body>${paragraphs.join('')}</w:body></w:document>`;

async function pkg(documentXml: string, extra: Record<string, string> = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', `<w:styles ${W}/>`);
  for (const [name, content] of Object.entries(extra)) zip.file(name, content);
  return zip.generateAsync({ type: 'uint8array' });
}

test('R2 scope: a change in the operation\'s paragraph passes; paraIds and run splits are not changes', async () => {
  const before = await pkg(doc(para('Alfa'), para('Beta')));
  const after = await pkg(doc(para('Alfa', 'AAAA0001'), `<w:p w14:paraId="BBBB0002"><w:r><w:t>Be</w:t></w:r><w:r><w:t>ta zmieniona</w:t></w:r></w:p>`));
  assert.equal(await describeScopeViolation(before, after, { parts: [], paragraphs: new Set(['BBBB0002']), repack: false }), null);
});

test('R2 scope: a change in another paragraph is refused with a sentence that quotes it', async () => {
  const before = await pkg(doc(para('Alfa'), para('Beta')));
  const after = await pkg(doc(para('Alfa ruszona', 'AAAA0001'), para('Beta zmieniona', 'BBBB0002')));
  const sentence = await describeScopeViolation(before, after, { parts: [], paragraphs: new Set(['BBBB0002']), repack: false });
  assert.equal(sentence, 'nie zastosowano: zapis zmieniłby akapit spoza zakresu operacji („Alfa ruszona”) (sprawdzono kanonicznie każdy akapit word/document.xml i miejsce, w którym stoi: treść główna, komórka tabeli albo pole tekstowe).');
});

test('R2 scope: a part outside the allowed list must stay byte for byte (selective save) or canonically (repack)', async () => {
  const before = await pkg(doc(para('Alfa')));
  const reformatted = await pkg(doc(para('Alfa')), { 'word/styles.xml': `<w:styles  ${W}></w:styles>` });
  assert.equal(
    await describeScopeViolation(before, reformatted, { parts: [], paragraphs: new Set(), repack: false }),
    'nie zastosowano: operacja zmieniłaby część pakietu word/styles.xml, której nie dotyczy (sprawdzono bajt po bajcie wszystkie części poza dozwolonymi).',
  );
  assert.equal(await describeScopeViolation(before, reformatted, { parts: [], paragraphs: new Set(), repack: true }), null);
  const added = await pkg(doc(para('Alfa')), { 'word/comments.xml': '<w:comments/>' });
  assert.equal(
    await describeScopeViolation(before, added, { parts: [], paragraphs: new Set(), repack: false }),
    'nie zastosowano: operacja dodałaby część pakietu word/comments.xml, której nie dotyczy (sprawdzono listę części pakietu przed i po zapisie).',
  );
  assert.equal(await describeScopeViolation(before, added, { parts: ['word/comments.xml'], paragraphs: new Set(), repack: false }), null);
});

test('R2 canonical foreign identity: formatting noise and the style of a comment mark are equal; text, author, date, id are not', () => {
  const base = '<w:comment w:id="0" w:author="Jan" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:annotationRef/></w:r><w:r><w:rPr></w:rPr><w:t>Uwaga</w:t></w:r></w:p></w:comment>';
  const folio = '<w:comment w:author="Jan" w:id="0" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="01000000"><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r><w:r><w:rPr/><w:t>Uwaga</w:t></w:r></w:p></w:comment>';
  assert.equal(canonicalForeignXml(folio), canonicalForeignXml(base));
  for (const [from, to] of [['Uwaga', 'Uwagi'], ['w:author="Jan"', 'w:author="Ewa"'], ['2026-01-01', '2026-01-02'], ['w:id="0"', 'w:id="7"']]) {
    assert.notEqual(canonicalForeignXml(base.replace(from, to)), canonicalForeignXml(base), `${from} -> ${to}`);
  }
});

test('R2b canonical foreign identity (nit 8): only an empty or CommentReference style of the mark is ignored', () => {
  // The rule must not reach across runs: a text run before a styled mark keeps its text in the identity.
  const across = (text: string) => `<w:comment w:id="0" w:author="Jan" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:annotationRef/></w:r></w:p></w:comment>`;
  assert.notEqual(canonicalForeignXml(across('Uwagi')), canonicalForeignXml(across('Uwaga')));
  // A mark with other run properties than the CommentReference style is a different mark.
  const mark = (rPr: string) => `<w:comment w:id="0" w:author="Jan" w:date="2026-01-01T00:00:00Z"><w:p><w:r>${rPr}<w:annotationRef/></w:r></w:p></w:comment>`;
  assert.equal(canonicalForeignXml(mark('<w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>')), canonicalForeignXml(mark('')));
  assert.equal(canonicalForeignXml(mark('<w:rPr/>')), canonicalForeignXml(mark('')));
  assert.notEqual(canonicalForeignXml(mark('<w:rPr><w:color w:val="FF0000"/></w:rPr>')), canonicalForeignXml(mark('')));
});

test('R2 anchors: projection text maps into folio text with markers; a non-breaking space matches a space (A23)', () => {
  assert.deepEqual(mapOffsets('ab', 'a[^1]\tb'), [0, 6, 7]);
  assert.equal(mapOffsets('w terminie 7 dni', 'w terminie 7 dni')?.length, 17);
  assert.equal(mapOffsets('abc', 'ab'), null);
  const pairs = pairAnchors(
    [{ anchorId: 'p_001', text: 'Alfa' }, { anchorId: 'tbl_0.r_0.c_0.p_0', text: 'X', table: { tableIndex: 0, rowIndex: 0, colIndex: 0 } }, { anchorId: 'p_002', text: 'Beta' }],
    [
      { id: 'A', kind: 'paragraph', text: 'Alfa' },
      { id: 'T', kind: 'paragraph', text: 'X', table: { tableIndex: 0, outerTableIndex: 0, rowIndex: 0, cellIndex: 0 } },
      { id: 'N', kind: 'paragraph', text: 'Wewnętrzna', table: { tableIndex: 1, outerTableIndex: 0, rowIndex: 0, cellIndex: 0 } },
      { id: 'B', kind: 'paragraph', text: 'Beta' },
    ],
  );
  assert.deepEqual([...pairs], [['p_001', 'A'], ['tbl_0.r_0.c_0.p_0', 'T'], ['p_002', 'B']]);
});

const outside = (quote: string) =>
  `nie zastosowano: zapis zmieniłby akapit spoza zakresu operacji („${quote}”) (sprawdzono kanonicznie każdy akapit word/document.xml i miejsce, w którym stoi: treść główna, komórka tabeli albo pole tekstowe).`;
const structure = (element: string) =>
  `nie zastosowano: zapis zmieniłby w word/document.xml element spoza akapitów (${element}) (sprawdzono kanonicznie wszystko poza akapitami).`;
const scopeOf = (...ids: string[]) => ({ parts: [], paragraphs: new Set(ids), repack: false });

test('R2b scope (finding 2): a second operation cannot change or delete a paragraph without paraId next to its own', async () => {
  // After the first save the operation's paragraph has a paraId; "Gamma" kept none (folio wrote it back as it was).
  const before = await pkg(doc(para('Alfa', 'AAAA0001'), para('Beta', 'BBBB0002'), para('Gamma')));
  const changed = await pkg(doc(para('Alfa', 'AAAA0001'), para('Beta nowa', 'BBBB0002'), para('Gamma ruszona')));
  assert.equal(await describeScopeViolation(before, changed, scopeOf('BBBB0002')), outside('Gamma ruszona'));
  const deleted = await pkg(doc(para('Alfa', 'AAAA0001'), para('Beta nowa', 'BBBB0002')));
  assert.equal(await describeScopeViolation(before, deleted, scopeOf('BBBB0002')), outside('Gamma'));
  // The operation's own paragraph written back without paraId (a reject) still passes.
  const rejected = await pkg(doc(para('Alfa', 'AAAA0001'), para('Beta stara'), para('Gamma')));
  assert.equal(await describeScopeViolation(before, rejected, scopeOf('BBBB0002')), null);
});

test('R2c scope (finding 2): a paragraph moved from the body into a table cell is refused', async () => {
  const cell = (...ps: string[]) => `<w:tbl><w:tblPr/><w:tr><w:tc><w:tcPr/>${ps.join('')}</w:tc></w:tr></w:tbl>`;
  const before = await pkg(doc(para('Alfa', 'AAAA0001'), cell(para('Beta', 'BBBB0002')), para('Inny', 'CCCC0003')));
  const moved = await pkg(doc(cell(para('Alfa', 'AAAA0001'), para('Beta', 'BBBB0002')), para('Inny zmieniony', 'CCCC0003')));
  assert.equal(
    await describeScopeViolation(before, moved, scopeOf('CCCC0003')),
    'nie zastosowano: zapis zmieniłby akapit spoza zakresu operacji („Alfa”) (sprawdzono kanonicznie każdy akapit word/document.xml i miejsce, w którym stoi: treść główna, komórka tabeli albo pole tekstowe).',
  );
  const edited = await pkg(doc(para('Alfa', 'AAAA0001'), cell(para('Beta', 'BBBB0002')), para('Inny zmieniony', 'CCCC0003')));
  assert.equal(await describeScopeViolation(before, edited, scopeOf('CCCC0003')), null);
});

test('R2d scope (B4): the operation\'s own paragraph cannot move into a table cell', async () => {
  const cell = (...ps: string[]) => `<w:tbl><w:tblPr/><w:tr><w:tc><w:tcPr/>${ps.join('')}</w:tc></w:tr></w:tbl>`;
  const before = await pkg(doc(para('Tytuł', 'AAAA0001'), para('Alfa', 'BBBB0002'), cell(para('Komórka', 'CCCC0003'))));
  const moved = await pkg(doc(para('Alfa', 'BBBB0002'), cell(para('Tytuł zmieniony', 'AAAA0001'), para('Komórka', 'CCCC0003'))));
  assert.equal(
    await describeScopeViolation(before, moved, scopeOf('AAAA0001')),
    'nie zastosowano: zapis przeniósłby akapit operacji („Tytuł zmieniony”) w inne miejsce dokumentu (sprawdzono w word/document.xml miejsce akapitu o tym samym w14:paraId: treść główna, komórka tabeli albo pole tekstowe, i kolejność akapitów).',
  );
  const edited = await pkg(doc(para('Tytuł zmieniony', 'AAAA0001'), para('Alfa', 'BBBB0002'), cell(para('Komórka', 'CCCC0003'))));
  assert.equal(await describeScopeViolation(before, edited, scopeOf('AAAA0001')), null);
  const removed = await pkg(doc(para('Alfa', 'BBBB0002'), cell(para('Komórka', 'CCCC0003'))));
  assert.equal(await describeScopeViolation(before, removed, scopeOf('AAAA0001')), null, 'removing the operation\'s paragraph is allowed');
});

test('R2b scope (finding 3): section, table and cell properties, body bookmarks and paragraph order are checked', async () => {
  const table = (tblPr: string, tcPr: string) =>
    `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tr><w:tc><w:tcPr>${tcPr}</w:tcPr>${para('Komórka', 'CCCC0003')}</w:tc></w:tr></w:tbl>`;
  const body = (opts: { sect?: string; tblPr?: string; tcPr?: string; bookmark?: boolean; order?: 'ab' | 'ba' } = {}) => doc(
    ...(opts.bookmark === false ? [] : ['<w:bookmarkStart w:id="0" w:name="cel"/>']),
    ...(opts.order === 'ba' ? [para('Beta', 'BBBB0002'), para('Alfa', 'AAAA0001')] : [para('Alfa', 'AAAA0001'), para('Beta', 'BBBB0002')]),
    table(opts.tblPr ?? '<w:tblW w:w="5000" w:type="pct"/>', opts.tcPr ?? '<w:tcW w:w="2000" w:type="dxa"/>'),
    '<w:bookmarkEnd w:id="0"/>',
    `<w:sectPr><w:pgSz w:w="${opts.sect ?? '11906'}" w:h="16838"/></w:sectPr>`,
  );
  const before = await pkg(body());
  const scope = scopeOf('AAAA0001');
  assert.equal(await describeScopeViolation(before, await pkg(body()), scope), null);
  assert.equal(await describeScopeViolation(before, await pkg(body({ sect: '12240' })), scope), structure('w:pgSz'));
  assert.equal(await describeScopeViolation(before, await pkg(body({ tblPr: '<w:tblW w:w="4000" w:type="pct"/>' })), scope), structure('w:tblW'));
  assert.equal(await describeScopeViolation(before, await pkg(body({ tcPr: '<w:tcW w:w="3000" w:type="dxa"/>' })), scope), structure('w:tcW'));
  assert.equal(await describeScopeViolation(before, await pkg(body({ bookmark: false })), scope), structure('w:bookmarkStart'));
  assert.equal(await describeScopeViolation(before, await pkg(body({ order: 'ba' })), scopeOf('CCCC0003')), outside('Beta'));
});

test('scope guard allowDropEmptiedSdts permits dropping only disposable block w:sdt whose sole in-scope paragraph was removed', async () => {
  const googSdt = (n: number, inner: string) =>
    `<w:sdt><w:sdtPr><w:tag w:val="goog_rdk_${n}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const semanticSdt = (inner: string) =>
    `<w:sdt><w:sdtPr><w:alias w:val="Pole"/><w:id w:val="77"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

  const before = await pkg(doc(
    googSdt(1, para('Pierwszy', 'AAAA0001')),
    para('Drugi', 'BBBB0002'),
    googSdt(2, para('Trzeci', 'CCCC0003')),
  ));
  const afterMerged = await pkg(doc(
    para('PierwszyDrugi', 'BBBB0002'),
    googSdt(2, para('Trzeci', 'CCCC0003')),
  ));
  const scope = { parts: [] as string[], paragraphs: new Set(['AAAA0001', 'BBBB0002']), repack: false };

  // Without opt-in, dropping the w:sdt is still refused as a structural change.
  assert.equal(await describeScopeViolation(before, afterMerged, scope), structure('w:tag'));
  // With opt-in, dropping the emptied in-scope goog_rdk_1 passes while keeping goog_rdk_2 strictly checked.
  assert.equal(await describeScopeViolation(before, afterMerged, { ...scope, allowDropEmptiedSdts: true }), null);

  // Mutating a paragraph inside the later untouched block w:sdt is still caught!
  const afterMutatedLater = await pkg(doc(
    para('PierwszyDrugi', 'BBBB0002'),
    googSdt(2, para('Trzeci zmieniony', 'CCCC0003')),
  ));
  assert.equal(
    await describeScopeViolation(before, afterMutatedLater, { ...scope, allowDropEmptiedSdts: true }),
    outside('Trzeci zmieniony'),
  );

  // Dropping a non-disposable semantic Word w:sdt is STILL refused even with allowDropEmptiedSdts: true!
  const beforeSemantic = await pkg(doc(semanticSdt(para('Pierwszy', 'AAAA0001')), para('Drugi', 'BBBB0002')));
  const afterSemantic = await pkg(doc(para('PierwszyDrugi', 'BBBB0002')));
  assert.equal(
    await describeScopeViolation(beforeSemantic, afterSemantic, { ...scope, allowDropEmptiedSdts: true }),
    structure('w:sdt'),
  );
});
