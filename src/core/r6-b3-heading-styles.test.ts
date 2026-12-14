/**
 * R6 B3: Missing heading styles (Heading1, Heading2, Heading3) in word/styles.xml.
 *
 * When a client .docx lacks built-in heading styles (e.g. LibreOffice exports like umowa-lo.docx,
 * minimal Word docs like regulamin-pracy-kprm.docx, or partial-heading templates like
 * wzor-umowy-liceum.docx), the hub supplies the missing definitions in getWorkingCopy so the
 * editing window can apply Heading 1/2/3 without duplicating localized template styles (e.g.
 * Polish Nagwek1/2/3) or mutating foreign revisions in existing styles.
 */
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { LexDocxHubService } from '../hub/hub-service';
import { checkPackage, newFindings } from '../../tests/helpers/ooxml-integrity';

const ROOT = process.cwd();
const EDYTOR = path.join(ROOT, 'tests', 'fixtures', 'edytor');
const WORD = path.join(ROOT, 'tests', 'fixtures', 'word');
const LAWYER = 'r.pr. Jan Kowalski';

function extractStyleBlocks(stylesXml: string): Array<{ id: string; name?: string; qFormat: boolean; outlineLvl?: string; raw: string }> {
  return [...stylesXml.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g)].map((m) => ({
    id: m[1],
    name: /<w:name\s+w:val="([^"]+)"/.exec(m[2])?.[1],
    qFormat: /<w:qFormat\b/.test(m[2]),
    outlineLvl: /<w:outlineLvl\s+w:val="([^"]+)"/.exec(m[2])?.[1],
    raw: m[0],
  }));
}

async function openFixtureWorkingCopy(t: TestContext, fixturePath: string, fileName = path.basename(fixturePath)) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-b3-'));
  const target = path.join(dir, fileName);
  fs.copyFileSync(fixturePath, target);
  const hub = new LexDocxHubService(dir, LAWYER, { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });
  const opened = await hub.openDocument(fileName, 'review');
  const wc = await hub.getWorkingCopy(opened.docId);
  return { dir, target, hub, opened, wc };
}

test('R6-B3-1 getWorkingCopy injects Heading1/2/3 into a file without heading styles (umowa-lo) cleanly and deterministically', async (t: TestContext) => {
  const origBytes = fs.readFileSync(path.join(EDYTOR, 'umowa-lo.docx'));
  const origFindings = await checkPackage(origBytes);
  const { hub, opened, wc } = await openFixtureWorkingCopy(t, path.join(EDYTOR, 'umowa-lo.docx'));

  const zip = await JSZip.loadAsync(wc.bytes);
  const stylesXml = await zip.file('word/styles.xml')?.async('string');
  assert.ok(stylesXml, 'working copy must contain word/styles.xml');
  const styles = extractStyleBlocks(stylesXml);

  for (const [level, expectedId] of [[1, 'Heading1'], [2, 'Heading2'], [3, 'Heading3']] as const) {
    const found = styles.find((s) => s.name?.toLowerCase().replace(/\s+/g, '') === `heading${level}`);
    assert.ok(found, `missing heading ${level} style in word/styles.xml`);
    assert.equal(found.id, expectedId);
    assert.equal(found.qFormat, true, `${expectedId} must have w:qFormat so StylePicker displays it`);
    assert.equal(found.outlineLvl, String(level - 1), `${expectedId} must set outlineLvl=${level - 1}`);
  }

  // Deterministic across repeated calls and introduces zero new OOXML integrity issues.
  const wc2 = await hub.getWorkingCopy(opened.docId);
  assert.equal(Buffer.compare(Buffer.from(wc.bytes), Buffer.from(wc2.bytes)), 0);
  const afterFindings = await checkPackage(wc.bytes);
  assert.deepEqual(newFindings(origFindings, afterFindings), []);

  // Sending getWorkingCopy bytes straight back to editorSave must be treated as unchanged.
  const unchanged = await hub.editorSave(opened.docId, wc.docRevision, wc.bytes);
  assert.equal(unchanged.status, 'unchanged');
});

test('R6-B3-2 getWorkingCopy does not duplicate localized Polish Word heading styles (umowa-o-dzielo-men: Nagwek1/2/3)', async (t: TestContext) => {
  const origBytes = fs.readFileSync(path.join(WORD, 'umowa-o-dzielo-men.docx'));
  const origZip = await JSZip.loadAsync(origBytes);
  const origStylesXml = await origZip.file('word/styles.xml')!.async('string');

  const { wc } = await openFixtureWorkingCopy(t, path.join(WORD, 'umowa-o-dzielo-men.docx'));
  const outZip = await JSZip.loadAsync(wc.bytes);
  const outStylesXml = await outZip.file('word/styles.xml')!.async('string');

  // Existing Polish Nagwek1/2/3 already cover levels 1-3: word/styles.xml stays byte-for-byte identical!
  assert.equal(outStylesXml, origStylesXml);
  const styles = extractStyleBlocks(outStylesXml);
  assert.equal(styles.filter((s) => s.name?.toLowerCase().replace(/\s+/g, '') === 'heading1').length, 1);
  assert.equal(styles.filter((s) => s.name?.toLowerCase().replace(/\s+/g, '') === 'heading2').length, 1);
  assert.equal(styles.filter((s) => s.name?.toLowerCase().replace(/\s+/g, '') === 'heading3').length, 1);
});

test('R6-B3-3 getWorkingCopy adds only missing heading levels on partial-heading template (wzor-umowy-liceum has Nagwek2 only)', async (t: TestContext) => {
  const origBytes = fs.readFileSync(path.join(WORD, 'wzor-umowy-liceum.docx'));
  const origFindings = await checkPackage(origBytes);
  const { wc } = await openFixtureWorkingCopy(t, path.join(WORD, 'wzor-umowy-liceum.docx'));

  const outZip = await JSZip.loadAsync(wc.bytes);
  const outStylesXml = await outZip.file('word/styles.xml')!.async('string');
  const styles = extractStyleBlocks(outStylesXml);

  // Heading 1 and Heading 3 added; existing Nagwek2 kept and NOT duplicated as Heading2.
  assert.equal(styles.filter((s) => s.name?.toLowerCase().replace(/\s+/g, '') === 'heading1').length, 1);
  assert.equal(styles.filter((s) => s.name?.toLowerCase().replace(/\s+/g, '') === 'heading2').length, 1);
  assert.equal(styles.find((s) => s.name?.toLowerCase().replace(/\s+/g, '') === 'heading2')?.id, 'Nagwek2');
  assert.equal(styles.filter((s) => s.name?.toLowerCase().replace(/\s+/g, '') === 'heading3').length, 1);
  assert.deepEqual(newFindings(origFindings, await checkPackage(wc.bytes)), []);
});

test('R6-B3-4 getWorkingCopy creates valid word/styles.xml when package has no styles.xml part at all', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-b3-nostyles-'));
  const docPath = path.join(dir, 'bez-stylow.docx');
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '</Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  );
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
  );
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Paragraf pierwszy umowy bez stylów.</w:t></w:r></w:p><w:sectPr/></w:body>' +
      '</w:document>',
  );
  fs.writeFileSync(docPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const hub = new LexDocxHubService(dir, LAWYER, { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  const opened = await hub.openDocument('bez-stylow.docx', 'review');
  const wc = await hub.getWorkingCopy(opened.docId);
  const outZip = await JSZip.loadAsync(wc.bytes);

  const stylesXml = await outZip.file('word/styles.xml')?.async('string');
  assert.ok(stylesXml, 'word/styles.xml must be created');
  const relsXml = await outZip.file('word/_rels/document.xml.rels')?.async('string');
  assert.ok(relsXml && /relationships\/styles/.test(relsXml), 'styles relationship must be wired in document.xml.rels');
  const ctXml = await outZip.file('[Content_Types].xml')?.async('string');
  assert.ok(ctXml && /PartName="\/word\/styles\.xml"/.test(ctXml), '[Content_Types].xml must declare /word/styles.xml');

  const styles = extractStyleBlocks(stylesXml);
  assert.ok(styles.some((s) => s.id === 'Heading1' && s.qFormat));
  assert.ok(styles.some((s) => s.id === 'Heading2' && s.qFormat));
  assert.ok(styles.some((s) => s.id === 'Heading3' && s.qFormat));
  assert.deepEqual(await checkPackage(wc.bytes), []);
});

test('R6-B3-5 injected Heading1 style preserves foreign revisions in styles.xml and converts cleanly in LibreOffice (when installed)', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-b3-foreign-'));
  const origBytes = fs.readFileSync(path.join(EDYTOR, 'umowa-lo.docx'));
  const zip = await JSZip.loadAsync(origBytes);
  const stylesXml = await zip.file('word/styles.xml')!.async('string');
  const foreignRev =
    '<w:pPr><w:pPrChange w:id="99" w:author="Anna Obca" w:date="2026-01-02T10:00:00Z"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr>';
  const withForeign = stylesXml.replace(
    '</w:styles>',
    `<w:style w:type="paragraph" w:styleId="CustomForeign"><w:name w:val="CustomForeign"/>${foreignRev}</w:style></w:styles>`,
  );
  zip.file('word/styles.xml', withForeign);
  const docPath = path.join(dir, 'umowa-foreign-style.docx');
  fs.writeFileSync(docPath, await zip.generateAsync({ type: 'nodebuffer' }));

  const hub = new LexDocxHubService(dir, LAWYER, { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  const opened = await hub.openDocument('umowa-foreign-style.docx', 'review');
  const wc = await hub.getWorkingCopy(opened.docId);
  const outZip = await JSZip.loadAsync(wc.bytes);
  const outStyles = await outZip.file('word/styles.xml')!.async('string');
  assert.ok(outStyles.includes(foreignRev), 'foreign revision inside existing w:style must remain byte-for-byte intact');
  assert.ok(/w:styleId="Heading1"/.test(outStyles));

  // Optional LibreOffice smoke check when soffice is available in PATH.
  const soffice = spawnSync('soffice', ['--version'], { encoding: 'utf8' });
  if (soffice.status === 0) {
    const outDocx = path.join(dir, 'heading-applied.docx');
    const docXml = await outZip.file('word/document.xml')!.async('string');
    outZip.file(
      'word/document.xml',
      docXml.replace(/<w:p\b([^>]*)>/, '<w:p$1><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'),
    );
    fs.writeFileSync(outDocx, await outZip.generateAsync({ type: 'nodebuffer' }));
    const conv = spawnSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', dir, outDocx], {
      encoding: 'utf8',
      timeout: 30_000,
    });
    assert.equal(conv.status, 0, `LibreOffice failed: ${conv.stderr}`);
    const pdfPath = path.join(dir, 'heading-applied.pdf');
    assert.ok(fs.existsSync(pdfPath) && fs.statSync(pdfPath).size > 1000);
  }
});

test('R6-B3-6 character style named Heading1, self-closing style, CT_Style qFormat order, and $ literals in hidden heading', async () => {
  const { ensureHeadingStylesInXml } = await import('./heading-styles');
  const stylesXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="EmptySelfClose"/>' +
    '<w:style w:type="character" w:styleId="Heading1"><w:name w:val="Heading 1 Char"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Nagwek2"><w:name w:val="heading 2"/><w:semiHidden/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:rFonts w:ascii="A$\'B$$C$&amp;D"/></w:rPr></w:style>' +
    '</w:styles>';
  const { xml, addedStyleIds } = ensureHeadingStylesInXml(stylesXml);
  assert.ok(addedStyleIds.includes('LexHeading1'), `expected non-colliding LexHeading1 after self-closing style, got ${JSON.stringify(addedStyleIds)}`);
  assert.ok(addedStyleIds.includes('Heading3'));
  assert.ok(!addedStyleIds.includes('Heading2'), 'existing Nagwek2 must not be duplicated');
  // Blocker #1: <w:qFormat/> must appear BEFORE <w:pPr> (CT_Style schema order).
  const nagwek2 = /<w:style\b[^>]*w:styleId="Nagwek2"[^>]*>([\s\S]*?)<\/w:style>/.exec(xml)?.[1] ?? '';
  assert.ok(nagwek2.includes('<w:qFormat/>'), 'Nagwek2 must receive <w:qFormat/>');
  assert.ok(nagwek2.indexOf('<w:qFormat/>') < nagwek2.indexOf('<w:pPr>'), '<w:qFormat/> must precede <w:pPr>');
  // Blocker #2: literal `$'` / `$$` / `$&` must never be expanded or corrupted.
  assert.ok(nagwek2.includes('w:ascii="A$\'B$$C$&amp;D"'), `font attribute with $ literals corrupted: ${nagwek2}`);
});

test('R6-B3-7 withHeadingStyles resolves custom styles relationship target (absolute /custom/styles.xml)', async () => {
  const { withHeadingStyles } = await import('./heading-styles');
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/custom/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '</Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  );
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="/custom/styles.xml"/>' +
      '</Relationships>',
  );
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Test</w:t></w:r></w:p><w:sectPr/></w:body></w:document>',
  );
  zip.file(
    'custom/styles.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>',
  );
  const out = await withHeadingStyles(await zip.generateAsync({ type: 'uint8array' }));
  const outZip = await JSZip.loadAsync(out);
  assert.equal(outZip.file('word/styles.xml'), null, 'must update /custom/styles.xml rather than creating duplicate word/styles.xml');
  const customStyles = await outZip.file('custom/styles.xml')!.async('string');
  assert.match(customStyles, /w:styleId="Heading1"/);
  assert.match(customStyles, /w:styleId="Heading2"/);
  assert.match(customStyles, /w:styleId="Heading3"/);
});

