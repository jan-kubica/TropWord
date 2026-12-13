import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { listRevisions, visibleParagraphTexts, type PackageParts } from './canon-xml';
import { documentSegments, viewA, viewR } from './revision-views';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import {
  compareVersions,
  compareVersionsWith,
  type CompareDiffRunner,
} from './compare-versions';

const FIXTURES_DIR = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const readFixture = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES_DIR, name)));

async function loadParts(bytes: Uint8Array): Promise<PackageParts> {
  const zip = await JSZip.loadAsync(bytes);
  const parts: PackageParts = new Map();
  for (const [name, entry] of Object.entries(zip.files)) {
    if (!entry.dir) parts.set(name, await entry.async('uint8array'));
  }
  return parts;
}

async function editPartXml(bytes: Uint8Array, partName: string, transform: (xml: string) => string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const file = zip.file(partName);
  assert.ok(file, `Expected part ${partName} to exist in fixture`);
  const before = await file.async('string');
  const after = transform(before);
  assert.notEqual(after, before, `Transform did not modify ${partName}`);
  zip.file(partName, after);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

async function addPartXml(bytes: Uint8Array, partName: string, xml: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.file(partName, xml);
  // Ensure [Content_Types].xml and word/_rels/document.xml.rels know about endnotes if added
  if (partName === 'word/endnotes.xml') {
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    if (!ct.includes('/word/endnotes.xml')) {
      zip.file(
        '[Content_Types].xml',
        ct.replace(
          '</Types>',
          '<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/></Types>',
        ),
      );
    }
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
    if (!rels.includes('endnotes.xml')) {
      zip.file(
        'word/_rels/document.xml.rels',
        rels.replace(
          '</Relationships>',
          '<Relationship Id="rIdEndnotesTest" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/></Relationships>',
        ),
      );
    }
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/**
 * Builds v2 from recenzja-lo.docx by changing one word in body text outside Jan's 3 changes:
 * "dwóch" -> "trzech" in the last paragraph.
 */
async function buildRecenzjaV2(v1: Uint8Array): Promise<Uint8Array> {
  return editPartXml(v1, 'word/document.xml', (xml) => xml.replace('dwóch', 'trzech'));
}

/**
 * Builds v1h and v2h / v2hh matching docs/review/sonda-docxodus.md section 1b:
 * - v1h: recenzja-lo.docx + Jan's open insertion in word/header2.xml (" (roboczy)")
 *        and Jan's open del/ins in word/footnotes.xml (-"netto", +"brutto").
 * - v2h: v1h + "dwóch" -> "trzech" in body only (header and footnote untouched).
 * - v2hh: v2h + "nr 7/2026" -> "nr 8/2026" in header2.xml and "kara" -> "opłata" in footnotes.xml.
 */
async function buildHeaderFootnoteVariants(): Promise<{ v1h: Uint8Array; v2h: Uint8Array; v2hh: Uint8Array }> {
  const base = readFixture('recenzja-lo.docx');
  const janDate = '2026-11-20T10:00:00Z';
  const withHeader = await editPartXml(base, 'word/header2.xml', (xml) =>
    xml.replace(
      '</w:p>',
      `<w:ins w:id="50" w:author="Jan Kowalski" w:date="${janDate}"><w:r><w:t xml:space="preserve"> (roboczy)</w:t></w:r></w:ins></w:p>`,
    ),
  );
  const v1h = await editPartXml(withHeader, 'word/footnotes.xml', (xml) =>
    xml.replace(
      'wynagrodzenia netto.',
      `wynagrodzenia </w:t></w:r><w:del w:id="51" w:author="Jan Kowalski" w:date="${janDate}"><w:r><w:delText>netto</w:delText></w:r></w:del><w:ins w:id="52" w:author="Jan Kowalski" w:date="${janDate}"><w:r><w:t>brutto</w:t></w:r></w:ins><w:r><w:t>.`,
    ),
  );
  const v2h = await buildRecenzjaV2(v1h);
  const v2hhHeader = await editPartXml(v2h, 'word/header2.xml', (xml) => xml.replace('nr 7/2026', 'nr 8/2026'));
  const v2hh = await editPartXml(v2hhHeader, 'word/footnotes.xml', (xml) => xml.replace('kara', 'opłata'));
  return { v1h, v2h, v2hh };
}

let docxodusOracle: typeof import('docxodus/core') | null = null;
async function getOracle() {
  if (!docxodusOracle) {
    docxodusOracle = await import('docxodus/core');
    await docxodusOracle.initialize();
  }
  return docxodusOracle;
}

test('R6a-01 package.json pins docxodus to 17.1.0, THIRD-PARTY-NOTICES credits Microsoft & John Scrudato IV, and import is lazy', () => {
  const pkg = JSON.parse(fs.readFileSync(path.resolve(process.cwd(), 'package.json'), 'utf8'));
  assert.equal(pkg.dependencies.docxodus, '17.1.0', 'docxodus must be pinned to exact 17.1.0 without ^ or ~');

  const notices = fs.readFileSync(path.resolve(process.cwd(), 'THIRD-PARTY-NOTICES.md'), 'utf8');
  assert.match(notices, /docxodus/i);
  assert.match(notices, /17\.1\.0/);
  assert.match(notices, /MIT/);
  assert.match(notices, /Microsoft/);
  assert.match(notices, /John Scrudato IV/);

  const source = fs.readFileSync(path.resolve(process.cwd(), 'src/core/compare-versions.ts'), 'utf8');
  assert.doesNotMatch(source, /^\s*import\s+(?!type\b).*['"]docxodus/m, 'docxodus must be imported lazily, not at top level');
  assert.match(source, /import\s*\(\s*['"]docxodus\/core['"]\s*\)/, 'compare-versions.ts must dynamically import docxodus/core');
});

test('R6a-02 clean documents compare cleanly, pass all checks, and satisfy Docxodus reversibility oracle', async () => {
  const left = readFixture('umowa-lo.docx');
  const right = await editPartXml(left, 'word/document.xml', (xml) => xml.replace('dwóch', 'trzech'));

  const res = await compareVersions(left, right, { author: 'Prawnik' });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;

  assert.ok(res.bytes instanceof Uint8Array && res.bytes.byteLength > 0);
  assert.equal(res.report.author, 'Prawnik');
  assert.ok(res.report.generatedChangeCount >= 2, 'should generate at least ins + del for word replacement');
  assert.equal(res.report.left.inputCount, 0);
  assert.equal(res.report.right.inputCount, 0);
  assert.equal(res.report.checks.validPackage.passed, true);
  assert.equal(res.report.checks.reversibility.passed, true);
  assert.equal(res.report.checks.reversibility.acceptMatchesRight, true);
  assert.equal(res.report.checks.reversibility.rejectMatchesLeft, true);
  assert.equal(res.report.checks.generatedAuthorOnly.passed, true);
  assert.deepEqual(res.report.checks.generatedAuthorOnly.unexpectedAuthors, []);
  assert.equal(res.report.checks.noAssistantTraces.passed, true);
  assert.equal(res.report.checks.preservedInputChanges.passed, true);

  // Independent check of output revisions and views
  const outParts = await loadParts(res.bytes);
  const revs = listRevisions(outParts);
  assert.ok(revs.length >= 2);
  assert.ok(revs.every((r) => r.author === 'Prawnik'), 'every generated revision carries only Prawnik');

  const outDocXml = new TextDecoder().decode(outParts.get('word/document.xml')!);
  const leftDocXml = new TextDecoder().decode((await loadParts(left)).get('word/document.xml')!);
  const rightDocXml = new TextDecoder().decode((await loadParts(right)).get('word/document.xml')!);
  assert.deepEqual(visibleParagraphTexts(outDocXml, 'after'), visibleParagraphTexts(rightDocXml, 'after'));
  assert.deepEqual(visibleParagraphTexts(outDocXml, 'before'), visibleParagraphTexts(leftDocXml, 'before'));

  // Second oracle: Docxodus proveRedlineReversibility
  const oracle = await getOracle();
  const proof = await oracle.proveRedlineReversibility(left, right, res.bytes);
  assert.equal(proof.findings.length, 0);
  assert.equal(proof.acceptToFinal?.completed, true);
  assert.equal(proof.rejectToBaseline?.completed, true);
  assert.equal(proof.acceptToFinal?.preExistingRevisionsPreserved, true);
  assert.equal(proof.rejectToBaseline?.preExistingRevisionsPreserved, true);
});

test('R6a-03 identical clean documents produce 0 generated changes and pass all checks', async () => {
  const doc = readFixture('umowa-lo.docx');
  const res = await compareVersions(doc, doc, { author: 'Prawnik' });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;
  assert.equal(res.report.generatedChangeCount, 0);
  assert.equal(res.report.checks.validPackage.passed, true);
  assert.equal(res.report.checks.reversibility.passed, true);
});

test('R6a-04 adding a whole paragraph is reversible on accept and reject', async () => {
  const left = readFixture('umowa-lo.docx');
  const right = await editPartXml(left, 'word/document.xml', (xml) =>
    xml.replace('</w:body>', '<w:p><w:r><w:t>Dodatkowy akapit końcowy umowy.</w:t></w:r></w:p></w:body>'),
  );
  const res = await compareVersions(left, right, { author: 'Prawnik' });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;
  assert.ok(res.report.generatedChangeCount >= 1);
  assert.equal(res.report.checks.reversibility.passed, true);
  assert.equal(res.report.checks.reversibility.acceptMatchesRight, true);
  assert.equal(res.report.checks.reversibility.rejectMatchesLeft, true);
});

test('R6a-05 default refuse policy refuses recenzja-lo.docx with Polish sentence naming count, author, and choices', async () => {
  const v1 = readFixture('recenzja-lo.docx');
  const v2 = await buildRecenzjaV2(v1);

  const both = await compareVersions(v1, v2, { author: 'Prawnik' });
  assert.equal(both.ok, false);
  if (both.ok) return;
  assert.equal('bytes' in both, false, 'refusal must never return bytes');
  assert.equal(both.code, 'open_changes_refused');
  assert.match(both.reason, /Wersja A ma 3 otwarte zmiany \(Jan Kowalski\)/);
  assert.match(both.reason, /Wersja B ma 3 otwarte zmiany \(Jan Kowalski\)/);
  assert.match(both.reason, /Wybierz: przyjąć je, odrzucić je albo zachować\./);

  // Only left has open changes
  const clean = readFixture('umowa-lo.docx');
  const leftOnly = await compareVersions(v1, clean, { author: 'Prawnik' });
  assert.equal(leftOnly.ok, false);
  if (leftOnly.ok) return;
  assert.equal(leftOnly.code, 'open_changes_refused');
  assert.equal(
    leftOnly.reason,
    'Wersja A ma 3 otwarte zmiany (Jan Kowalski). Wybierz: przyjąć je, odrzucić je albo zachować.',
  );

  // Only right has open changes
  const rightOnly = await compareVersions(clean, v1, { author: 'Prawnik' });
  assert.equal(rightOnly.ok, false);
  if (rightOnly.ok) return;
  assert.equal(rightOnly.code, 'open_changes_refused');
  assert.equal(
    rightOnly.reason,
    'Wersja B ma 3 otwarte zmiany (Jan Kowalski). Wybierz: przyjąć je, odrzucić je albo zachować.',
  );
});

test('R6a-06 default refuse detects open changes in header, footer, footnote, endnote, and comments', async () => {
  const clean = readFixture('umowa-lo.docx');
  const insTag = '<w:ins w:id="99" w:author="Jan Kowalski" w:date="2026-11-20T10:00:00Z"><w:r><w:t>dopisek</w:t></w:r></w:ins>';

  const stories: Array<{ label: string; build: () => Promise<Uint8Array> }> = [
    {
      label: 'header',
      build: () => editPartXml(clean, 'word/header2.xml', (xml) => xml.replace('</w:p>', `${insTag}</w:p>`)),
    },
    {
      label: 'footer',
      build: () => editPartXml(clean, 'word/footer1.xml', (xml) => xml.replace('</w:p>', `${insTag}</w:p>`)),
    },
    {
      label: 'footnote',
      build: () => editPartXml(clean, 'word/footnotes.xml', (xml) => xml.replace('netto.', `netto.${insTag}`)),
    },
    {
      label: 'endnote',
      build: () =>
        addPartXml(
          clean,
          'word/endnotes.xml',
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:endnote w:id="1"><w:p><w:r><w:t>Nota końcowa </w:t></w:r>${insTag}</w:p></w:endnote></w:endnotes>`,
        ),
    },
    {
      label: 'comments',
      build: async () => {
        const rev = readFixture('recenzja-lo.docx');
        // Resolve body changes first by using umowa-lo body, keep comments.xml with an open change inside a comment
        const zip = await JSZip.loadAsync(rev);
        const cleanZip = await JSZip.loadAsync(clean);
        zip.file('word/document.xml', await cleanZip.file('word/document.xml')!.async('uint8array'));
        const commentsXml = await zip.file('word/comments.xml')!.async('string');
        zip.file('word/comments.xml', commentsXml.replace('</w:p>', `${insTag}</w:p>`));
        return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
      },
    },
  ];

  for (const story of stories) {
    const withChange = await story.build();
    const res = await compareVersions(withChange, clean, { author: 'Prawnik' });
    assert.equal(res.ok, false, `expected refusal for open change in ${story.label}`);
    if (res.ok) continue;
    assert.equal(res.code, 'open_changes_refused', `story ${story.label}`);
    assert.equal(
      res.reason,
      'Wersja A ma 1 otwartą zmianę (Jan Kowalski). Wybierz: przyjąć je, odrzucić je albo zachować.',
      `story ${story.label}`,
    );
  }
});

test('R6a-07 accept policy resolves open changes ourselves, reports neutral Polish sentence, and matches accepted views', async () => {
  const v1 = readFixture('recenzja-lo.docx');
  const v2 = await buildRecenzjaV2(v1);

  const res = await compareVersions(v1, v2, {
    author: 'Prawnik',
    openChanges: { left: 'accept', right: 'accept' },
  });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;

  assert.equal(res.report.left.action, 'accepted');
  assert.equal(res.report.left.resolvedCount, 3);
  assert.match(res.report.left.sentence ?? '', /przyjęto do porównania: 3 zmiany autora: Jan Kowalski/);
  assert.equal(res.report.right.action, 'accepted');
  assert.equal(res.report.right.resolvedCount, 3);
  assert.match(res.report.right.sentence ?? '', /przyjęto do porównania: 3 zmiany autora: Jan Kowalski/);

  const outParts = await loadParts(res.bytes);
  const revs = listRevisions(outParts);
  assert.equal(revs.filter((r) => r.author === 'Jan Kowalski').length, 0, 'Jan changes were accepted before compare');
  assert.ok(revs.length >= 2 && revs.every((r) => r.author === 'Prawnik'));

  const outDocXml = new TextDecoder().decode(outParts.get('word/document.xml')!);
  const v1DocXml = new TextDecoder().decode((await loadParts(v1)).get('word/document.xml')!);
  const v2DocXml = new TextDecoder().decode((await loadParts(v2)).get('word/document.xml')!);
  assert.deepEqual(visibleParagraphTexts(outDocXml, 'after'), visibleParagraphTexts(v2DocXml, 'after'));
  assert.deepEqual(visibleParagraphTexts(outDocXml, 'before'), visibleParagraphTexts(v1DocXml, 'after'));
  assert.ok(visibleParagraphTexts(outDocXml, 'before').some((p) => p.includes('łącznie 20%')));
  assert.ok(visibleParagraphTexts(outDocXml, 'before').some((p) => p.includes('30 dni')));
});

test('R6a-08 reject policy resolves open changes ourselves (opposite of Docxodus pre-accept) and matches rejected views', async () => {
  const v1 = readFixture('recenzja-lo.docx');
  const v2 = await buildRecenzjaV2(v1);

  const res = await compareVersions(v1, v2, {
    author: 'Prawnik',
    openChanges: { left: 'reject', right: 'reject' },
  });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;

  assert.equal(res.report.left.action, 'rejected');
  assert.equal(res.report.left.resolvedCount, 3);
  assert.match(res.report.left.sentence ?? '', /odrzucono do porównania: 3 zmiany autora: Jan Kowalski/);
  assert.equal(res.report.right.action, 'rejected');
  assert.equal(res.report.right.resolvedCount, 3);
  assert.match(res.report.right.sentence ?? '', /odrzucono do porównania: 3 zmiany autora: Jan Kowalski/);

  const outParts = await loadParts(res.bytes);
  const outDocXml = new TextDecoder().decode(outParts.get('word/document.xml')!);
  const v1DocXml = new TextDecoder().decode((await loadParts(v1)).get('word/document.xml')!);
  const v2DocXml = new TextDecoder().decode((await loadParts(v2)).get('word/document.xml')!);
  // Reject view has "14 dni" and NO "łącznie "
  assert.deepEqual(visibleParagraphTexts(outDocXml, 'after'), visibleParagraphTexts(v2DocXml, 'before'));
  assert.deepEqual(visibleParagraphTexts(outDocXml, 'before'), visibleParagraphTexts(v1DocXml, 'before'));
  assert.ok(visibleParagraphTexts(outDocXml, 'after').every((p) => !p.includes('łącznie ')));
  assert.ok(visibleParagraphTexts(outDocXml, 'after').some((p) => p.includes('14 dni')));
});

test('R6a-09 mixed per-side policy (left reject, right accept) diffs Jan rejected vs Jan accepted cleanly', async () => {
  const v1 = readFixture('recenzja-lo.docx');
  const res = await compareVersions(v1, v1, {
    author: 'Prawnik',
    openChanges: { left: 'reject', right: 'accept' },
  });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;

  assert.equal(res.report.left.action, 'rejected');
  assert.equal(res.report.right.action, 'accepted');
  assert.ok(res.report.generatedChangeCount >= 2);
  assert.equal(res.report.checks.reversibility.passed, true);

  const outDocXml = new TextDecoder().decode((await loadParts(res.bytes)).get('word/document.xml')!);
  const v1DocXml = new TextDecoder().decode((await loadParts(v1)).get('word/document.xml')!);
  assert.deepEqual(visibleParagraphTexts(outDocXml, 'after'), visibleParagraphTexts(v1DocXml, 'after'));
  assert.deepEqual(visibleParagraphTexts(outDocXml, 'before'), visibleParagraphTexts(v1DocXml, 'before'));
});

test('R6a-10 accept and reject resolve open changes in headers and footnotes too (v1h -> v2hh)', async () => {
  const { v1h, v2hh } = await buildHeaderFootnoteVariants();

  for (const mode of ['accept', 'reject'] as const) {
    const res = await compareVersions(v1h, v2hh, {
      author: 'Prawnik',
      openChanges: { left: mode, right: mode },
    });
    assert.equal(res.ok, true, `mode ${mode}: ${res.ok ? '' : res.reason}`);
    if (!res.ok) continue;
    assert.equal(res.report.left.resolvedCount, 6);
    assert.equal(res.report.right.resolvedCount, 6);
    const expectedPhrase = mode === 'accept' ? 'przyjęto do porównania: 6 zmian autora: Jan Kowalski' : 'odrzucono do porównania: 6 zmian autora: Jan Kowalski';
    assert.ok(res.report.left.sentence?.includes(expectedPhrase), `got: ${res.report.left.sentence}`);

    const outParts = await loadParts(res.bytes);
    assert.equal(listRevisions(outParts).filter((r) => r.author === 'Jan Kowalski').length, 0);

    const outHeader = new TextDecoder().decode(outParts.get('word/header2.xml')!);
    const outFoot = new TextDecoder().decode(outParts.get('word/footnotes.xml')!);
    if (mode === 'accept') {
      assert.ok(viewA(documentSegments(outHeader)).includes('nr 8/2026') && viewA(documentSegments(outHeader)).includes('(roboczy)'));
      assert.ok(viewR(documentSegments(outHeader)).includes('nr 7/2026') && viewR(documentSegments(outHeader)).includes('(roboczy)'));
      assert.ok(viewA(documentSegments(outFoot)).includes('opłata') && viewA(documentSegments(outFoot)).includes('brutto'));
      assert.ok(viewR(documentSegments(outFoot)).includes('kara') && viewR(documentSegments(outFoot)).includes('brutto'));
    } else {
      assert.ok(viewA(documentSegments(outHeader)).includes('nr 8/2026') && !viewA(documentSegments(outHeader)).includes('(roboczy)'));
      assert.ok(viewR(documentSegments(outHeader)).includes('nr 7/2026') && !viewR(documentSegments(outHeader)).includes('(roboczy)'));
      assert.ok(viewA(documentSegments(outFoot)).includes('opłata') && viewA(documentSegments(outFoot)).includes('netto'));
      assert.ok(viewR(documentSegments(outFoot)).includes('kara') && viewR(documentSegments(outFoot)).includes('netto'));
    }
  }
});

test('R6a-11 preserve succeeds on body-only edit (v1 -> v2) and preserves Jan changes; verified by oracle', async () => {
  const v1 = readFixture('recenzja-lo.docx');
  const v2 = await buildRecenzjaV2(v1);

  const res = await compareVersions(v1, v2, {
    author: 'Prawnik',
    openChanges: { left: 'preserve', right: 'preserve' },
  });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;

  assert.equal(res.report.left.action, 'preserved');
  assert.equal(res.report.left.preservedCount, 3);
  assert.equal(res.report.right.action, 'preserved');
  assert.equal(res.report.right.preservedCount, 3);
  assert.equal(res.report.checks.preservedInputChanges.passed, true);
  assert.equal(res.report.checks.preservedInputChanges.expectedCount, 3);
  assert.equal(res.report.checks.preservedInputChanges.preservedCount, 3);
  assert.equal(res.report.checks.preservedInputChanges.missingCount, 0);
  assert.equal(res.report.checks.reversibility.passed, true);
  assert.equal(res.report.checks.generatedAuthorOnly.passed, true);

  const outParts = await loadParts(res.bytes);
  const janRevs = listRevisions(outParts).filter((r) => r.author === 'Jan Kowalski');
  assert.equal(janRevs.length, 3);
  assert.deepEqual(
    janRevs.map((r) => [r.part, r.kind, r.date, r.text]),
    [
      ['word/document.xml', 'w:ins', '2026-11-20T10:00:00Z', 'łącznie '],
      ['word/document.xml', 'w:del', '2026-11-20T10:00:00Z', '14'],
      ['word/document.xml', 'w:ins', '2026-11-20T10:00:00Z', '30'],
    ],
  );

  // Second oracle: Docxodus proveRedlineReversibility
  const oracle = await getOracle();
  const proof = await oracle.proveRedlineReversibility(v1, v2, res.bytes);
  assert.equal(proof.findings.length, 0);
  assert.equal(proof.acceptToFinal?.preExistingRevisionsPreserved, true);
  assert.equal(proof.rejectToBaseline?.preExistingRevisionsPreserved, true);
});

test('R6a-12 preserve succeeds on v1h -> v2h (unchanged header & footnote keep Jan changes)', async () => {
  const { v1h, v2h } = await buildHeaderFootnoteVariants();

  const res = await compareVersions(v1h, v2h, {
    author: 'Prawnik',
    openChanges: { left: 'preserve', right: 'preserve' },
  });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;

  assert.equal(res.report.checks.preservedInputChanges.expectedCount, 6);
  assert.equal(res.report.checks.preservedInputChanges.preservedCount, 6);
  assert.equal(res.report.checks.preservedInputChanges.missingCount, 0);

  const oracle = await getOracle();
  const proof = await oracle.proveRedlineReversibility(v1h, v2h, res.bytes);
  assert.equal(proof.acceptToFinal?.preExistingRevisionsPreserved, true);
  assert.equal(proof.rejectToBaseline?.preExistingRevisionsPreserved, true);
});

test('R6a-13 preserve REFUSES on v1h -> v2hh where Docxodus loses Jan changes in changed header & footnote', async () => {
  const { v1h, v2hh } = await buildHeaderFootnoteVariants();

  const res = await compareVersions(v1h, v2hh, {
    author: 'Prawnik',
    openChanges: { left: 'preserve', right: 'preserve' },
  });
  assert.equal(res.ok, false, 'must refuse because Docxodus drops Jan changes in changed header and footnote');
  if (res.ok) return;

  assert.equal('bytes' in res, false, 'refusal must never return bytes');
  assert.equal(res.code, 'preserved_changes_lost');
  assert.match(res.reason, /utraciłoby 3 otwarte zmiany/);
  assert.match(res.reason, /Jan Kowalski/);
  assert.equal(res.missingPreservedChanges?.length, 3);
  assert.ok(res.missingPreservedChanges?.some((c) => c.part === 'word/header2.xml'));
  assert.ok(res.missingPreservedChanges?.some((c) => c.part === 'word/footnotes.xml'));
});

test('R6a-14 preserve REFUSES when an edit next to Jan change causes Docxodus to lose Jan authorship', async () => {
  const v1 = readFixture('recenzja-lo.docx');
  // Edit directly adjacent to Jan's <w:ins>łącznie </w:ins> ("20% wynagrodzenia" -> "25% wynagrodzenia")
  const v2Adjacent = await editPartXml(v1, 'word/document.xml', (xml) => xml.replace('20% wynagrodzenia', '25% wynagrodzenia'));

  const res = await compareVersions(v1, v2Adjacent, {
    author: 'Prawnik',
    openChanges: { left: 'preserve', right: 'preserve' },
  });
  assert.equal(res.ok, false, 'edit adjacent to Jan insertion loses Jan authorship in Docxodus and must refuse');
  if (res.ok) return;
  assert.equal('bytes' in res, false);
  assert.equal(res.code, 'preserved_changes_lost');
  assert.match(res.reason, /utraciłoby 1 otwartą zmianę autora: Jan Kowalski/);
  assert.equal(res.missingPreservedChanges?.length, 1);
});

test('R6a-15 invalid author (empty or Asystent/Assistant variants) and invalid input bytes are refused', async () => {
  const clean = readFixture('umowa-lo.docx');

  for (const badAuthor of ['', '   ', 'Asystent', 'asystent', 'Assistant', 'ASSISTANT', 'A\u00adsystent']) {
    const res = await compareVersions(clean, clean, { author: badAuthor });
    assert.equal(res.ok, false, `expected refusal for author ${JSON.stringify(badAuthor)}`);
    if (res.ok) continue;
    assert.equal(res.code, 'invalid_author');
    assert.equal('bytes' in res, false);
  }

  const badZip = new Uint8Array([1, 2, 3, 4, 5]);
  const badLeft = await compareVersions(badZip, clean, { author: 'Prawnik' });
  assert.equal(badLeft.ok, false);
  if (!badLeft.ok) {
    assert.equal(badLeft.code, 'invalid_input');
    assert.match(badLeft.reason, /Wersja A/);
  }

  const badRight = await compareVersions(clean, badZip, { author: 'Prawnik' });
  assert.equal(badRight.ok, false);
  if (!badRight.ok) {
    assert.equal(badRight.code, 'invalid_input');
    assert.match(badRight.reason, /Wersja B/);
  }
});

test('R6a-16 neutral Polish formatting works for any arbitrary author name and counts 1, 2, 5', async () => {
  const clean = readFixture('umowa-lo.docx');
  const makeIns = (id: number, author: string, text: string) =>
    `<w:ins w:id="${id}" w:author="${author}" w:date="2026-11-20T10:00:00Z"><w:r><w:t>${text}</w:t></w:r></w:ins>`;

  const oneChange = await editPartXml(clean, 'word/document.xml', (xml) =>
    xml.replace('</w:p>', `${makeIns(10, 'mec. Anna Nowak', ' x')}</w:p>`),
  );
  const r1 = await compareVersions(oneChange, clean, { author: 'Prawnik', openChanges: { left: 'accept', right: 'refuse' } });
  assert.equal(r1.ok, true, r1.ok ? '' : r1.reason);
  if (r1.ok) {
    assert.match(r1.report.left.sentence ?? '', /przyjęto do porównania: 1 zmianę autora: mec\. Anna Nowak/);
  }

  const fiveChanges = await editPartXml(clean, 'word/document.xml', (xml) =>
    xml.replace(
      '</w:p>',
      [1, 2, 3, 4, 5].map((i) => makeIns(20 + i, 'Spółka ABC', ` ${i}`)).join('') + '</w:p>',
    ),
  );
  const r5refuse = await compareVersions(fiveChanges, clean, { author: 'Prawnik' });
  assert.equal(r5refuse.ok, false);
  if (!r5refuse.ok) {
    assert.equal(
      r5refuse.reason,
      'Wersja A ma 5 otwartych zmian (Spółka ABC). Wybierz: przyjąć je, odrzucić je albo zachować.',
    );
  }
  const r5accept = await compareVersions(fiveChanges, clean, { author: 'Prawnik', openChanges: { left: 'accept', right: 'refuse' } });
  assert.equal(r5accept.ok, true, r5accept.ok ? '' : r5accept.reason);
  if (r5accept.ok) {
    assert.match(r5accept.report.left.sentence ?? '', /przyjęto do porównania: 5 zmian autora: Spółka ABC/);
  }
});

test('R6a-17 every post-check refusal triggers cleanly on adversarial mutant outputs (never returns bytes)', async () => {
  const left = readFixture('umowa-lo.docx');
  const right = await editPartXml(left, 'word/document.xml', (xml) => xml.replace('dwóch', 'trzech'));

  // Helper to get a real valid redline first so we can mutate one property at a time
  const baseline = await compareVersions(left, right, { author: 'Prawnik' });
  assert.equal(baseline.ok, true, baseline.ok ? '' : baseline.reason);
  if (!baseline.ok) return;

  // 1. Invalid output package (corrupt bytes)
  const corruptRunner: CompareDiffRunner = async () => new Uint8Array([0, 1, 2, 3]);
  const rCorrupt = await compareVersionsWith(left, right, { author: 'Prawnik' }, corruptRunner);
  assert.equal(rCorrupt.ok, false);
  if (!rCorrupt.ok) {
    assert.equal(rCorrupt.code, 'invalid_output_package');
    assert.equal('bytes' in rCorrupt, false);
    assert.match(rCorrupt.reason, /pakiet/i);
  }

  // 2. Broken XML inside output package
  const brokenXmlRunner: CompareDiffRunner = async () =>
    editPartXml(baseline.bytes, 'word/document.xml', (xml) => xml.replace('</w:body>', '<w:p><w:r></w:body>'));
  const rBrokenXml = await compareVersionsWith(left, right, { author: 'Prawnik' }, brokenXmlRunner);
  assert.equal(rBrokenXml.ok, false);
  if (!rBrokenXml.ok) {
    assert.equal(rBrokenXml.code, 'invalid_output_package');
    assert.equal('bytes' in rBrokenXml, false);
  }

  // 3. Reversibility mismatch (output text modified so accept !== right)
  const wrongTextRunner: CompareDiffRunner = async () =>
    editPartXml(baseline.bytes, 'word/document.xml', (xml) => xml.replace('trzech', 'czterech'));
  const rRev = await compareVersionsWith(left, right, { author: 'Prawnik' }, wrongTextRunner);
  assert.equal(rRev.ok, false);
  if (!rRev.ok) {
    assert.equal(rRev.code, 'reversibility_mismatch');
    assert.equal('bytes' in rRev, false);
    assert.match(rRev.reason, /nie zgadza się/i);
  }

  // 4. Unexpected generated author
  const wrongAuthorRunner: CompareDiffRunner = async () =>
    editPartXml(baseline.bytes, 'word/document.xml', (xml) => xml.replace('w:author="Prawnik"', 'w:author="Docxodus"'));
  const rAuthor = await compareVersionsWith(left, right, { author: 'Prawnik' }, wrongAuthorRunner);
  assert.equal(rAuthor.ok, false);
  if (!rAuthor.ok) {
    assert.equal(rAuthor.code, 'unexpected_generated_author');
    assert.equal('bytes' in rAuthor, false);
    assert.match(rAuthor.reason, /Docxodus/);
  }

  // 5. Added assistant trace in metadata (docProps/core.xml)
  const assistantMetaRunner: CompareDiffRunner = async () => {
    const zip = await JSZip.loadAsync(baseline.bytes);
    const core = await zip.file('docProps/core.xml')!.async('string');
    zip.file('docProps/core.xml', core.replace('</cp:coreProperties>', '<cp:lastModifiedBy>Asystent</cp:lastModifiedBy></cp:coreProperties>'));
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  };
  const rAssistMeta = await compareVersionsWith(left, right, { author: 'Prawnik' }, assistantMetaRunner);
  assert.equal(rAssistMeta.ok, false);
  if (!rAssistMeta.ok) {
    assert.equal(rAssistMeta.code, 'assistant_trace_added');
    assert.equal('bytes' in rAssistMeta, false);
    assert.match(rAssistMeta.reason, /Asystent|Assistant/);
  }

  // 6. Added "Assistant" trace in text/comment
  const assistantTextRunner: CompareDiffRunner = async () => {
    const zip = await JSZip.loadAsync(baseline.bytes);
    zip.file(
      'word/comments.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="1" w:author="Assistant"><w:p><w:r><w:t>Assistant note</w:t></w:r></w:p></w:comment></w:comments>',
    );
    return (await withPackageSkeleton(zip)).generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  };
  const rAssistText = await compareVersionsWith(left, right, { author: 'Prawnik' }, assistantTextRunner);
  assert.equal(rAssistText.ok, false);
  if (!rAssistText.ok) {
    assert.equal(rAssistText.code, 'assistant_trace_added');
    assert.equal('bytes' in rAssistText, false);
  }
});

test('R6a-18 legitimate pre-existing word "Asystent Zarządu" in input contract text does not cause a false refusal', async () => {
  const left = await editPartXml(readFixture('umowa-lo.docx'), 'word/document.xml', (xml) =>
    xml.replace('Zamawiającemu', 'Asystent Zarządu Zamawiającego'),
  );
  const right = await editPartXml(left, 'word/document.xml', (xml) => xml.replace('dwóch', 'trzech'));

  const res = await compareVersions(left, right, { author: 'Prawnik' });
  assert.equal(res.ok, true, res.ok ? '' : res.reason);
  if (!res.ok) return;
  assert.equal(res.report.checks.noAssistantTraces.passed, true);
});

test('R6a-19 p3000-lo.docx: preserve refuses when edit next to Jan change loses 1/300; accept succeeds and records timing', async () => {
  const p3000Path = path.join(FIXTURES_DIR, 'p3000-lo.docx');
  if (!fs.existsSync(p3000Path)) return;

  const left = readFixture('p3000-lo.docx');
  // Edit paragraph "Ustęp 1250" right next to Jan's insertion (same case as sonda-docxodus.md line 79)
  const right = await editPartXml(left, 'word/document.xml', (xml) => {
    const target = 'Ustęp 1250.';
    assert.ok(xml.includes(target), 'p3000-lo.docx should contain Ustęp 1250.');
    return xml.replace(target, 'Ustęp 1250 zmieniony.');
  });

  const tPreserve = performance.now();
  const resPreserve = await compareVersions(left, right, {
    author: 'Prawnik',
    openChanges: { left: 'preserve', right: 'preserve' },
  });
  const preserveMs = Math.round(performance.now() - tPreserve);

  // Per sonda-docxodus.md line 79, preserve loses 1 of 300 Jan changes next to the edit -> must REFUSE!
  assert.equal(resPreserve.ok, false, 'p3000 preserve next to Jan change must refuse because 1 of 300 Jan changes is lost');
  if (!resPreserve.ok) {
    assert.equal(resPreserve.code, 'preserved_changes_lost');
    assert.equal('bytes' in resPreserve, false);
    assert.match(resPreserve.reason, /utraciłoby 1 otwartą zmianę autora: Jan Kowalski/);
    assert.equal(resPreserve.missingPreservedChanges?.length, 1);
  }

  const tAccept = performance.now();
  const resAccept = await compareVersions(left, right, {
    author: 'Prawnik',
    openChanges: { left: 'accept', right: 'accept' },
  });
  const acceptMs = Math.round(performance.now() - tAccept);

  assert.equal(resAccept.ok, true, resAccept.ok ? '' : resAccept.reason);
  if (resAccept.ok) {
    assert.equal(resAccept.report.left.resolvedCount, 300);
    assert.equal(resAccept.report.right.resolvedCount, 300);
    assert.equal(resAccept.report.checks.reversibility.passed, true);
    assert.equal(resAccept.report.checks.validPackage.passed, true);
    console.log(`[R6a timing] p3000-lo.docx: preserve(refuse)=${preserveMs} ms, accept(ok)=${acceptMs} ms`);
  }
});

test('R6a-20 comparing umowa-lo.docx (no comments) vs recenzja-lo.docx (with comments, accepted) works in both directions', async () => {
  const clean = readFixture('umowa-lo.docx');
  const rev = readFixture('recenzja-lo.docx');

  const r1 = await compareVersions(clean, rev, { author: 'Prawnik', openChanges: { left: 'refuse', right: 'accept' } });
  assert.equal(r1.ok, true, r1.ok ? '' : r1.reason);
  if (r1.ok) {
    assert.equal(r1.report.right.resolvedCount, 3);
    assert.equal(r1.report.checks.reversibility.passed, true);
  }

  const r2 = await compareVersions(rev, clean, { author: 'Prawnik', openChanges: { left: 'accept', right: 'refuse' } });
  assert.equal(r2.ok, true, r2.ok ? '' : r2.reason);
  if (r2.ok) {
    assert.equal(r2.report.left.resolvedCount, 3);
    assert.equal(r2.report.checks.reversibility.passed, true);
  }
});

test('R6a-21 asymmetric preserve (clean vs recenzja-lo) refuses cleanly instead of returning broken redline', async () => {
  const clean = readFixture('umowa-lo.docx');
  const rev = readFixture('recenzja-lo.docx');

  // rev (left, preserve) -> clean (right): Docxodus loses all 3 of Jan's changes -> preserved_changes_lost
  const r1 = await compareVersions(rev, clean, { author: 'Prawnik', openChanges: { left: 'preserve', right: 'refuse' } });
  assert.equal(r1.ok, false);
  if (!r1.ok) {
    assert.equal('bytes' in r1, false);
    assert.equal(r1.code, 'preserved_changes_lost');
    assert.match(r1.reason, /utraciłoby 3 otwarte zmiany autora: Jan Kowalski/);
  }

  // clean (left) -> rev (right, preserve): rejecting only generated changes does not reproduce clean -> reversibility_mismatch
  const r2 = await compareVersions(clean, rev, { author: 'Prawnik', openChanges: { left: 'refuse', right: 'preserve' } });
  assert.equal(r2.ok, false);
  if (!r2.ok) {
    assert.equal('bytes' in r2, false);
    assert.ok(r2.code === 'reversibility_mismatch' || r2.code === 'preserved_changes_lost', `unexpected code ${r2.code}`);
  }
});

test('R6a-22 unsupported structural revision in accept/reject and engine errors refuse cleanly without bytes', async () => {
  const clean = readFixture('umowa-lo.docx');
  const withCellIns = await editPartXml(clean, 'word/document.xml', (xml) =>
    xml.replace('<w:tcPr>', '<w:tcPr><w:cellIns w:id="77" w:author="Jan Kowalski" w:date="2026-11-20T10:00:00Z"/>'),
  );

  const rStruct = await compareVersions(withCellIns, clean, {
    author: 'Prawnik',
    openChanges: { left: 'accept', right: 'refuse' },
  });
  assert.equal(rStruct.ok, false);
  if (!rStruct.ok) {
    assert.equal('bytes' in rStruct, false);
    assert.equal(rStruct.code, 'open_changes_resolution_failed');
    assert.match(rStruct.reason, /w:cellIns/);
  }

  const failingRunner: CompareDiffRunner = async () => {
    throw new Error('symulowany błąd silnika');
  };
  const rEngine = await compareVersionsWith(clean, clean, { author: 'Prawnik' }, failingRunner);
  assert.equal(rEngine.ok, false);
  if (!rEngine.ok) {
    assert.equal('bytes' in rEngine, false);
    assert.equal(rEngine.code, 'compare_engine_failed');
    assert.match(rEngine.reason, /symulowany błąd silnika/);
  }
});

test('R6a-23 multi-author preserve refusal names every author and count accurately', async () => {
  const { v1h, v2hh } = await buildHeaderFootnoteVariants();
  // Change header change author from Jan Kowalski to Prawnik so two distinct authors lose changes in v1h -> v2hh
  const v1Multi = await editPartXml(v1h, 'word/header2.xml', (xml) => xml.replace('w:author="Jan Kowalski"', 'w:author="Prawnik"'));
  const v2Multi = await editPartXml(v2hh, 'word/header2.xml', (xml) => xml.replace('w:author="Jan Kowalski"', 'w:author="Prawnik"'));

  const res = await compareVersions(v1Multi, v2Multi, {
    author: 'Prawnik',
    openChanges: { left: 'preserve', right: 'preserve' },
  });
  assert.equal(res.ok, false);
  if (!res.ok) {
    assert.equal('bytes' in res, false);
    assert.equal(res.code, 'preserved_changes_lost');
    assert.match(res.reason, /utraciłoby 3 otwarte zmiany/);
    assert.match(res.reason, /2 zmiany autora: Jan Kowalski/);
    assert.match(res.reason, /1 zmianę autora: Prawnik/);
  }
});

// ---------------------------------------------------------------------------
// R6a-B: Blockers 1-3, Polish grammar, and reject/header/footnote mutants
// ---------------------------------------------------------------------------

const W_ATTRS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const JAN_ATTRS = 'w:author="Jan Kowalski" w:date="2026-11-20T10:00:00Z"';
const DEFAULT_SECT = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';

async function syntheticPackage(body: string, extraParts: Record<string, string> = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_ATTRS}><w:body>${body}</w:body></w:document>`,
  );
  for (const [name, xml] of Object.entries(extraParts)) {
    zip.file(name, xml);
  }
  await withPackageSkeleton(zip);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const simpleCell = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const simpleTable = (rows: string) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl><w:p/>`;

test('R6a-24 Blocker 1: row-level w:trPr/w:ins and w:trPr/w:del refuse under accept and reject (never silently leave row)', async () => {
  const rowIns = `<w:tr><w:trPr><w:ins w:id="1" ${JAN_ATTRS}/></w:trPr>${simpleCell('Wiersz dodany przez Jana')}</w:tr>`;
  const leftIns = await syntheticPackage(simpleTable(`<w:tr>${simpleCell('Wiersz 1')}</w:tr>${rowIns}`) + DEFAULT_SECT);
  const rightIns = await syntheticPackage(simpleTable(`<w:tr>${simpleCell('Wiersz 1')}</w:tr><w:tr>${simpleCell('Wiersz dodany przez Jana')}</w:tr>`) + DEFAULT_SECT);

  for (const mode of ['reject', 'accept'] as const) {
    const res = await compareVersions(leftIns, rightIns, { author: 'Prawnik', openChanges: { left: mode } });
    assert.equal(res.ok, false, `w:trPr/w:ins with ${mode} must refuse`);
    if (res.ok) continue;
    assert.equal('bytes' in res, false);
    assert.equal(res.code, 'open_changes_resolution_failed');
    assert.match(res.reason, /w:trPr\/w:ins/);
  }

  // Word-like row insertion (demo5.mts shape)
  const wordRowIns =
    `<w:tr><w:trPr><w:ins w:id="1" ${JAN_ATTRS}/></w:trPr>` +
    `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>` +
    `<w:p><w:pPr><w:rPr><w:ins w:id="2" ${JAN_ATTRS}/></w:rPr></w:pPr>` +
    `<w:ins w:id="3" ${JAN_ATTRS}><w:r><w:t>Wiersz Jana</w:t></w:r></w:ins></w:p></w:tc></w:tr>`;
  const leftWordRow = await syntheticPackage(simpleTable(`<w:tr>${simpleCell('Wiersz 1')}</w:tr>${wordRowIns}`) + DEFAULT_SECT);
  const rightNoRow = await syntheticPackage(simpleTable(`<w:tr>${simpleCell('Wiersz 1')}</w:tr>`) + DEFAULT_SECT);
  const rWordRow = await compareVersions(leftWordRow, rightNoRow, { author: 'Prawnik', openChanges: { left: 'reject' } });
  assert.equal(rWordRow.ok, false);
  if (!rWordRow.ok) {
    assert.equal(rWordRow.code, 'open_changes_resolution_failed');
    assert.doesNotMatch(rWordRow.reason, /w Wersja [AB]/, 'Polish grammar must use locative Wersji A/B');
  }

  // Row deletion (trPr/w:del) with deleted text
  const rowDel =
    `<w:tr><w:trPr><w:del w:id="2" ${JAN_ATTRS}/></w:trPr>` +
    `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>` +
    `<w:p><w:del w:id="3" ${JAN_ATTRS}><w:r><w:delText>Wiersz usuniety</w:delText></w:r></w:del></w:p></w:tc></w:tr>`;
  const leftDel = await syntheticPackage(simpleTable(`<w:tr>${simpleCell('Wiersz 1')}</w:tr>${rowDel}`) + DEFAULT_SECT);
  for (const mode of ['accept', 'reject'] as const) {
    const res = await compareVersions(leftDel, rightNoRow, { author: 'Prawnik', openChanges: { left: mode } });
    assert.equal(res.ok, false, `w:trPr/w:del with ${mode} must refuse`);
    if (res.ok) continue;
    assert.equal('bytes' in res, false);
    assert.equal(res.code, 'open_changes_resolution_failed');
    assert.match(res.reason, /w:trPr\/w:del/);
  }
});

test('R6a-25 Blocker 2: w:sectPrChange refuses under reject and accept (never drops headerReference)', async () => {
  const hdr = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${W_ATTRS}><w:p><w:r><w:t>Nagłówek</w:t></w:r></w:p></w:hdr>`;
  const sectWithChange =
    `<w:sectPr><w:headerReference w:type="default" r:id="rIdR5p1"/><w:pgSz w:w="11906" w:h="16838"/>` +
    `<w:sectPrChange w:id="5" ${JAN_ATTRS}><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:sectPrChange></w:sectPr>`;
  const doc = await syntheticPackage(`<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>${sectWithChange}`, { 'word/header1.xml': hdr });

  for (const mode of ['reject', 'accept'] as const) {
    const res = await compareVersions(doc, doc, { author: 'Prawnik', openChanges: mode });
    assert.equal(res.ok, false, `w:sectPrChange with ${mode} must refuse`);
    if (res.ok) continue;
    assert.equal('bytes' in res, false);
    assert.equal(res.code, 'open_changes_resolution_failed');
    assert.match(res.reason, /w:sectPrChange/);
  }
});

test('R6a-26 Blocker 3: trPrChange and the other table/section *PrChange refuse under accept and reject (QA R4: rPrChange/pPrChange compare); preserve still works', async () => {
  const clean = await syntheticPackage(`<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>${DEFAULT_SECT}`);

  const cases: Array<{ tag: string; body: string }> = [
    {
      tag: 'w:pPrChange',
      body:
        `<w:p><w:pPr><w:jc w:val="center"/><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>` +
        `<w:pPrChange w:id="4" ${JAN_ATTRS}><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>Koniec sekcji</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Dalej</w:t></w:r></w:p>${DEFAULT_SECT}`,
    },
    {
      tag: 'w:trPrChange',
      body:
        simpleTable(
          `<w:tr><w:trPr><w:cantSplit/><w:trPrChange w:id="6" ${JAN_ATTRS}><w:trPr/></w:trPrChange></w:trPr>${simpleCell('Komórka')}</w:tr>`,
        ) + DEFAULT_SECT,
    },
    {
      tag: 'w:rPrChange',
      body: `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="7" ${JAN_ATTRS}><w:rPr/></w:rPrChange></w:rPr><w:t>Tekst</w:t></w:r></w:p>${DEFAULT_SECT}`,
    },
    {
      tag: 'w:tblPrChange',
      body:
        `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblPrChange w:id="8" ${JAN_ATTRS}><w:tblPr/></w:tblPrChange></w:tblPr>` +
        `<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${simpleCell('A')}</w:tr></w:tbl><w:p/>${DEFAULT_SECT}`,
    },
    {
      tag: 'w:tcPrChange',
      body:
        simpleTable(
          `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:tcPrChange w:id="9" ${JAN_ATTRS}><w:tcPr/></w:tcPrChange></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr>`,
        ) + DEFAULT_SECT,
    },
    {
      tag: 'w:tblGridChange',
      body:
        `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>` +
        `<w:tblGrid><w:gridCol w:w="2000"/><w:tblGridChange w:id="10" ${JAN_ATTRS}><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid></w:tblGridChange></w:tblGrid>` +
        `<w:tr>${simpleCell('A')}</w:tr></w:tbl><w:p/>${DEFAULT_SECT}`,
    },
  ];

  for (const item of cases) {
    const doc = await syntheticPackage(item.body);
    for (const mode of ['accept', 'reject'] as const) {
      const res = await compareVersions(doc, clean, { author: 'Prawnik', openChanges: { left: mode } });
      // QA R4 F5: run and paragraph formatting changes are resolved before the comparison (resolveFormattingChanges).
      if (item.tag === 'w:rPrChange' || item.tag === 'w:pPrChange') {
        assert.equal(res.ok, true, `${item.tag} with ${mode} must now compare: ${res.ok ? '' : res.reason}`);
        continue;
      }
      assert.equal(res.ok, false, `${item.tag} with ${mode} must refuse`);
      if (res.ok) continue;
      assert.equal('bytes' in res, false);
      assert.equal(res.code, 'open_changes_resolution_failed');
      assert.ok(res.reason.includes(item.tag), `expected ${item.tag} in reason: ${res.reason}`);
    }
  }

  // Keep 'preserve' working on rPrChange when edit is in another paragraph (matches demo4.mts)
  const rPrBody = (other: string) =>
    `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="7" ${JAN_ATTRS}><w:rPr/></w:rPrChange></w:rPr><w:t>10%</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>${other}</w:t></w:r></w:p>${DEFAULT_SECT}`;
  const pLeft = await syntheticPackage(rPrBody('Akapit A'));
  const pRight = await syntheticPackage(rPrBody('Akapit B'));
  const rPres = await compareVersions(pLeft, pRight, { author: 'Prawnik', openChanges: 'preserve' });
  assert.equal(rPres.ok, true, rPres.ok ? '' : rPres.reason);
});

test('R6a-27 Polish grammar: locative "w Wersji A/B" and remaining counts 1, 3, 5', async () => {
  const clean = await syntheticPackage(`<w:p><w:r><w:t>Podstawa</w:t></w:r></w:p>${DEFAULT_SECT}`);
  const altNs = 'xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const makeUnresolvedIns = (count: number) =>
    Array.from({ length: count }, (_, i) => `<x:ins ${altNs} x:id="${i + 1}" x:author="Jan Kowalski" x:date="2026-11-20T10:00:00Z"><x:r><x:t> ${i + 1}</x:t></x:r></x:ins>`).join('');

  // Count 1 in Wersja A
  const doc1 = await syntheticPackage(`<w:p><w:r><w:t>Tekst</w:t></w:r>${makeUnresolvedIns(1)}</w:p>${DEFAULT_SECT}`);
  const r1 = await compareVersions(doc1, clean, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(r1.ok, false);
  if (!r1.ok) {
    assert.equal(r1.code, 'open_changes_resolution_failed');
    assert.equal(r1.reason, 'Po próbie rozstrzygnięcia otwartych zmian w Wersji A pozostała 1 otwarta zmiana.');
  }

  // Count 3 in Wersja A
  const doc3 = await syntheticPackage(`<w:p><w:r><w:t>Tekst</w:t></w:r>${makeUnresolvedIns(3)}</w:p>${DEFAULT_SECT}`);
  const r3 = await compareVersions(doc3, clean, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(r3.ok, false);
  if (!r3.ok) {
    assert.equal(r3.code, 'open_changes_resolution_failed');
    assert.equal(r3.reason, 'Po próbie rozstrzygnięcia otwartych zmian w Wersji A pozostały 3 otwarte zmiany.');
  }

  // Count 5 in Wersja B
  const doc5 = await syntheticPackage(`<w:p><w:r><w:t>Tekst</w:t></w:r>${makeUnresolvedIns(5)}</w:p>${DEFAULT_SECT}`);
  const r5 = await compareVersions(clean, doc5, { author: 'Prawnik', openChanges: { right: 'reject' } });
  assert.equal(r5.ok, false);
  if (!r5.ok) {
    assert.equal(r5.code, 'open_changes_resolution_failed');
    assert.equal(r5.reason, 'Po próbie rozstrzygnięcia otwartych zmian w Wersji B pozostało 5 otwartych zmian.');
  }
});

test('R6a-28 post-check mutants: breaking ONLY reject side, ONLY header, or ONLY footnote causes refusal', async () => {
  const left = readFixture('umowa-lo.docx');
  const right = await editPartXml(left, 'word/document.xml', (xml) => xml.replace('dwóch', 'trzech'));
  const baseline = await compareVersions(left, right, { author: 'Prawnik' });
  assert.equal(baseline.ok, true, baseline.ok ? '' : baseline.reason);
  if (!baseline.ok) return;

  // 1. Mutant breaking ONLY the reject side (accept still equals right "trzech", reject becomes "pięciu" != "dwóch")
  const rejectOnlyMutant: CompareDiffRunner = async () =>
    editPartXml(baseline.bytes, 'word/document.xml', (xml) => xml.replace('<w:delText>dwóch</w:delText>', '<w:delText>pięciu</w:delText>'));
  const rReject = await compareVersionsWith(left, right, { author: 'Prawnik' }, rejectOnlyMutant);
  assert.equal(rReject.ok, false, 'mutant breaking only reject view must refuse');
  if (!rReject.ok) {
    assert.equal('bytes' in rReject, false);
    assert.equal(rReject.code, 'reversibility_mismatch');
    assert.match(rReject.reason, /odrzucenie zmian w word\/document\.xml nie zgadza się z Wersją A/);
    assert.doesNotMatch(rReject.reason, /przyjęcie zmian/, 'accept side was intact');
  }

  // 2. Mutant breaking ONLY a header (body untouched)
  const headerMutant: CompareDiffRunner = async () =>
    editPartXml(baseline.bytes, 'word/header2.xml', (xml) => xml.replace('nr 7/2026', 'nr 99/2026'));
  const rHeader = await compareVersionsWith(left, right, { author: 'Prawnik' }, headerMutant);
  assert.equal(rHeader.ok, false, 'mutant altering only header2.xml must refuse');
  if (!rHeader.ok) {
    assert.equal('bytes' in rHeader, false);
    assert.equal(rHeader.code, 'reversibility_mismatch');
    assert.match(rHeader.reason, /word\/header2\.xml/);
  }

  // 3. Mutant breaking ONLY a footnote (body untouched)
  const footnoteMutant: CompareDiffRunner = async () =>
    editPartXml(baseline.bytes, 'word/footnotes.xml', (xml) => xml.replace('netto', 'zmienione'));
  const rFootnote = await compareVersionsWith(left, right, { author: 'Prawnik' }, footnoteMutant);
  assert.equal(rFootnote.ok, false, 'mutant altering only footnotes.xml must refuse');
  if (!rFootnote.ok) {
    assert.equal('bytes' in rFootnote, false);
    assert.equal(rFootnote.code, 'reversibility_mismatch');
    assert.match(rFootnote.reason, /word\/footnotes\.xml/);
  }
});

// ---------------------------------------------------------------------------
// R6a-C: C1 (paragraph-mark merge pPr/sectPr), C2 (structural mutant), C3 (full sentences)
// ---------------------------------------------------------------------------

const LANDSCAPE_SECT = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>';

test('R6a-29 C1: merging paragraphs with sectPr on P2 refuses under both accept and reject with full Polish sentence', async () => {
  const right = await syntheticPackage(
    `<w:p><w:pPr>${LANDSCAPE_SECT}</w:pPr><w:r><w:t>Ala ma kota</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Dalej</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );

  // Accept deleted mark on P1, sectPr on P2
  const leftAccept = await syntheticPackage(
    `<w:p><w:pPr><w:rPr><w:del w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t>Ala </w:t></w:r></w:p>` +
      `<w:p><w:pPr>${LANDSCAPE_SECT}</w:pPr><w:r><w:t>ma kota</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Dalej</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const resAccept = await compareVersions(leftAccept, right, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(resAccept.ok, false, 'accepting deleted mark when P2 holds sectPr must refuse');
  if (!resAccept.ok) {
    assert.equal('bytes' in resAccept, false);
    assert.equal(resAccept.code, 'open_changes_resolution_failed');
    assert.equal(
      resAccept.reason,
      'Łączone akapity w Wersji A (word/document.xml) mają różne formatowanie albo podział sekcji, więc tej zmiany nie można automatycznie przyjąć przed porównaniem.',
    );
  }

  // Reject inserted mark on P1, sectPr on P2
  const leftReject = await syntheticPackage(
    `<w:p><w:pPr><w:rPr><w:ins w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t>Ala </w:t></w:r></w:p>` +
      `<w:p><w:pPr>${LANDSCAPE_SECT}</w:pPr><w:r><w:t>ma kota</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Dalej</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const resReject = await compareVersions(leftReject, right, { author: 'Prawnik', openChanges: { left: 'reject' } });
  assert.equal(resReject.ok, false, 'rejecting inserted mark when P2 holds sectPr must refuse');
  if (!resReject.ok) {
    assert.equal('bytes' in resReject, false);
    assert.equal(resReject.code, 'open_changes_resolution_failed');
    assert.equal(
      resReject.reason,
      'Łączone akapity w Wersji A (word/document.xml) mają różne formatowanie albo podział sekcji, więc tej zmiany nie można automatycznie odrzucić przed porównaniem.',
    );
  }
});

test('R6a-30 C1: merging paragraphs with different pStyle/jc refuses in body and in footnote, while identical pPr merges with ok:true', async () => {
  // Different pStyle vs jc in body (accept & reject)
  const rightBody = await syntheticPackage(
    `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Ala ma kota</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const leftDiffAccept = await syntheticPackage(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:del w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t>Ala </w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>ma kota</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const rDiffAccept = await compareVersions(leftDiffAccept, rightBody, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(rDiffAccept.ok, false, 'accepting merge of Heading1 + jc=right must refuse');
  if (!rDiffAccept.ok) {
    assert.equal('bytes' in rDiffAccept, false);
    assert.equal(rDiffAccept.code, 'open_changes_resolution_failed');
    assert.equal(
      rDiffAccept.reason,
      'Łączone akapity w Wersji A (word/document.xml) mają różne formatowanie albo podział sekcji, więc tej zmiany nie można automatycznie przyjąć przed porównaniem.',
    );
  }

  const leftDiffReject = await syntheticPackage(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:ins w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t>Ala </w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>ma kota</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const rDiffReject = await compareVersions(leftDiffReject, rightBody, { author: 'Prawnik', openChanges: { left: 'reject' } });
  assert.equal(rDiffReject.ok, false, 'rejecting merge of Heading1 + jc=right must refuse');
  if (!rDiffReject.ok) {
    assert.equal('bytes' in rDiffReject, false);
    assert.equal(rDiffReject.code, 'open_changes_resolution_failed');
    assert.equal(
      rDiffReject.reason,
      'Łączone akapity w Wersji A (word/document.xml) mają różne formatowanie albo podział sekcji, więc tej zmiany nie można automatycznie odrzucić przed porównaniem.',
    );
  }

  // Same mismatch inside word/footnotes.xml (accept & reject)
  const docWithFnRef = `<w:p><w:r><w:t>Umowa</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>${DEFAULT_SECT}`;
  const fnXml = (mark: 'del' | 'ins') =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W_ATTRS}>` +
    `<w:footnote w:id="1">` +
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:${mark} w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t>Przypis </w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>drugi.</w:t></w:r></w:p>` +
    `</w:footnote></w:footnotes>`;
  const fnRightXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${W_ATTRS}>` +
    `<w:footnote w:id="1"><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Przypis drugi.</w:t></w:r></w:p></w:footnote></w:footnotes>`;

  const rightFn = await syntheticPackage(docWithFnRef, { 'word/footnotes.xml': fnRightXml });
  const leftFnAccept = await syntheticPackage(docWithFnRef, { 'word/footnotes.xml': fnXml('del') });
  const rFnAccept = await compareVersions(leftFnAccept, rightFn, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(rFnAccept.ok, false, 'footnote merge with differing pPr (accept) must refuse');
  if (!rFnAccept.ok) {
    assert.equal('bytes' in rFnAccept, false);
    assert.equal(rFnAccept.code, 'open_changes_resolution_failed');
    assert.equal(
      rFnAccept.reason,
      'Łączone akapity w Wersji A (word/footnotes.xml) mają różne formatowanie albo podział sekcji, więc tej zmiany nie można automatycznie przyjąć przed porównaniem.',
    );
  }

  const leftFnReject = await syntheticPackage(docWithFnRef, { 'word/footnotes.xml': fnXml('ins') });
  const rFnReject = await compareVersions(leftFnReject, rightFn, { author: 'Prawnik', openChanges: { left: 'reject' } });
  assert.equal(rFnReject.ok, false, 'footnote merge with differing pPr (reject) must refuse');
  if (!rFnReject.ok) {
    assert.equal('bytes' in rFnReject, false);
    assert.equal(rFnReject.code, 'open_changes_resolution_failed');
    assert.equal(
      rFnReject.reason,
      'Łączone akapity w Wersji A (word/footnotes.xml) mają różne formatowanie albo podział sekcji, więc tej zmiany nie można automatycznie odrzucić przed porównaniem.',
    );
  }

  // Identical pPr STILL merges cleanly with ok:true (both accept and reject), keeping shared jc="right"
  const rightSame = await syntheticPackage(
    `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Ala ma psa</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const leftSameAccept = await syntheticPackage(
    `<w:p><w:pPr><w:jc w:val="right"/><w:rPr><w:del w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t>Ala </w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>ma kota</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const rSameAccept = await compareVersions(leftSameAccept, rightSame, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(rSameAccept.ok, true, rSameAccept.ok ? '' : rSameAccept.reason);
  if (rSameAccept.ok) {
    assert.equal(rSameAccept.report.checks.reversibility.passed, true);
    const outXml = new TextDecoder().decode((await loadParts(rSameAccept.bytes)).get('word/document.xml')!);
    assert.match(outXml, /w:jc w:val="right"/);
  }

  const leftSameReject = await syntheticPackage(
    `<w:p><w:pPr><w:jc w:val="right"/><w:rPr><w:ins w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t>Ala </w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>ma kota</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const rSameReject = await compareVersions(leftSameReject, rightSame, { author: 'Prawnik', openChanges: { left: 'reject' } });
  assert.equal(rSameReject.ok, true, rSameReject.ok ? '' : rSameReject.reason);
  if (rSameReject.ok) {
    assert.equal(rSameReject.report.checks.reversibility.passed, true);
    const outXml = new TextDecoder().decode((await loadParts(rSameReject.bytes)).get('word/document.xml')!);
    assert.match(outXml, /w:jc w:val="right"/);
  }
});

test('R6a-31 C2: structural post-check mutant (dropping sectPr or pStyle while keeping text identical) refuses with full sentence', async () => {
  // Paragraph with a text revision + pStyle + a landscape section break; text stays 100% identical when mutant drops pStyle or sectPr
  const left = await syntheticPackage(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/>${LANDSCAPE_SECT}</w:pPr>` +
      `<w:r><w:t>Wstęp </w:t></w:r><w:ins w:id="1" ${JAN_ATTRS}><w:r><w:t>umowy</w:t></w:r></w:ins></w:p>` +
      `<w:p><w:r><w:t>Dalej</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const right = await syntheticPackage(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/>${LANDSCAPE_SECT}</w:pPr><w:r><w:t>Wstęp umowy</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Dalej</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );

  // Mutant 1: drops landscape sectPr (invisible to documentSegments text check!)
  const rDropSect = await compareVersionsWith(
    left,
    right,
    { author: 'Prawnik', openChanges: { left: 'accept' } },
    async () => {
      throw new Error('diff should not run when structural post-check fails');
    },
    {
      mutateResolvedXml: (_part: string, xml: string) => xml.replace(LANDSCAPE_SECT, ''),
    },
  );
  assert.equal(rDropSect.ok, false, 'dropping sectPr in resolved XML must be caught by structural post-check');
  if (!rDropSect.ok) {
    assert.equal('bytes' in rDropSect, false);
    assert.equal(rDropSect.code, 'open_changes_resolution_failed');
    assert.equal(
      rDropSect.reason,
      'Weryfikacja struktury po rozstrzygnięciu otwartych zmian w Wersji A (word/document.xml) nie powiodła się.',
    );
  }

  // Mutant 2: drops pStyle="Heading1" on a paragraph-mark merge with identical pPr (proves structural check is NOT skipped on merges!)
  const leftMerge = await syntheticPackage(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:del w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t>Ala </w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>ma kota</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const rightMerge = await syntheticPackage(
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Ala ma kota</w:t></w:r></w:p>${DEFAULT_SECT}`,
  );
  const rDropStyle = await compareVersionsWith(
    leftMerge,
    rightMerge,
    { author: 'Prawnik', openChanges: { left: 'accept' } },
    async () => {
      throw new Error('diff should not run when structural post-check fails on merge');
    },
    {
      mutateResolvedXml: (_part: string, xml: string) => xml.replace('<w:pStyle w:val="Heading1"/>', ''),
    },
  );
  assert.equal(rDropStyle.ok, false, 'dropping pStyle on merged paragraph must be caught by structural post-check');
  if (!rDropStyle.ok) {
    assert.equal('bytes' in rDropStyle, false);
    assert.equal(rDropStyle.code, 'open_changes_resolution_failed');
    assert.equal(
      rDropStyle.reason,
      'Weryfikacja struktury po rozstrzygnięciu otwartych zmian w Wersji A (word/document.xml) nie powiodła się.',
    );
  }
});

test('R6a-32 C3: full Polish refusal sentence for unsupported changes (accept and reject, Wersja A and Wersja B)', async () => {
  const clean = await syntheticPackage(`<w:p><w:r><w:t>Podstawa</w:t></w:r></w:p>${DEFAULT_SECT}`);
  const withRowIns = await syntheticPackage(
    simpleTable(`<w:tr><w:trPr><w:ins w:id="1" ${JAN_ATTRS}/></w:trPr>${simpleCell('Wiersz')}</w:tr>`) + DEFAULT_SECT,
  );
  const withSectChange = await syntheticPackage(
    `<w:p><w:r><w:t>Tekst</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:sectPrChange w:id="5" ${JAN_ATTRS}><w:sectPr/></w:sectPrChange></w:sectPr>`,
  );

  const rA = await compareVersions(withRowIns, clean, { author: 'Prawnik', openChanges: { left: 'reject' } });
  assert.equal(rA.ok, false);
  if (!rA.ok) {
    assert.equal(rA.code, 'open_changes_resolution_failed');
    assert.equal(
      rA.reason,
      'Wersja A zawiera nieobsługiwane zmiany (w:trPr/w:ins) w części word/document.xml, których nie można automatycznie odrzucić przed porównaniem.',
    );
  }

  const rB = await compareVersions(clean, withSectChange, { author: 'Prawnik', openChanges: { right: 'accept' } });
  assert.equal(rB.ok, false);
  if (!rB.ok) {
    assert.equal(rB.code, 'open_changes_resolution_failed');
    assert.equal(
      rB.reason,
      'Wersja B zawiera nieobsługiwane zmiany (w:sectPrChange) w części word/document.xml, których nie można automatycznie przyjąć przed porównaniem.',
    );
  }
});

// R6a-D (review of a9fcc4d): a story with a single paragraph (header, footer, footnote,
// endnote, comment) must never be left without a paragraph by our own accept/reject.
// Word keeps the last paragraph mark of a story; dropping it produced ok:true with an
// invented paragraph-mark change by the compare author.
const SECT_WITH_HEADER = '<w:sectPr><w:headerReference w:type="default" r:id="rIdR5p1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const BODY_TEXT = '<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>';
const FOOTNOTE_BODY = `<w:p><w:r><w:t>Umowa</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>${DEFAULT_SECT}`;
const footnotesXml = (inner: string) => `${XML_DECL}<w:footnotes ${W_ATTRS}><w:footnote w:id="1">${inner}</w:footnote></w:footnotes>`;
const headerXml = (inner: string) => `${XML_DECL}<w:hdr ${W_ATTRS}>${inner}</w:hdr>`;
const EMPTY_STORY_SENTENCE = (side: 'Wersji A' | 'Wersji B', part: string, verb: 'przyjąć' | 'odrzucić') =>
  `Rozstrzygnięcie otwartych zmian w ${side} (${part}) zostawiłoby nagłówek, stopkę, przypis albo komentarz bez żadnego akapitu, więc tej zmiany nie można automatycznie ${verb} przed porównaniem.`;

test('R6a-33 D: accepting a deleted mark of the only paragraph in a footnote or header refuses instead of emptying the story', async () => {
  const delMark = `<w:p><w:pPr><w:rPr><w:del w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr></w:p>`;
  const fnLeft = await syntheticPackage(FOOTNOTE_BODY, { 'word/footnotes.xml': footnotesXml(delMark) });
  const fnRight = await syntheticPackage(FOOTNOTE_BODY, { 'word/footnotes.xml': footnotesXml('<w:p/>') });
  const r1 = await compareVersions(fnLeft, fnRight, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(r1.ok, false);
  if (!r1.ok) {
    assert.equal(r1.code, 'open_changes_resolution_failed');
    assert.equal(r1.reason, EMPTY_STORY_SENTENCE('Wersji A', 'word/footnotes.xml', 'przyjąć'));
    assert.equal('bytes' in r1, false);
  }

  const hdrLeft = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml(delMark) });
  const hdrRight = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml('<w:p/>') });
  const r2 = await compareVersions(hdrRight, hdrLeft, { author: 'Prawnik', openChanges: { right: 'accept' } });
  assert.equal(r2.ok, false);
  if (!r2.ok) {
    assert.equal(r2.reason, EMPTY_STORY_SENTENCE('Wersji B', 'word/header1.xml', 'przyjąć'));
    assert.equal('bytes' in r2, false);
  }
});

test('R6a-34 D: rejecting an inserted only paragraph (text and mark) in a header refuses instead of emptying the story', async () => {
  const insPara = `<w:p><w:pPr><w:rPr><w:ins w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:ins w:id="2" ${JAN_ATTRS}><w:r><w:t>Nowy</w:t></w:r></w:ins></w:p>`;
  const left = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml(insPara) });
  const right = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml('<w:p/>') });
  const r = await compareVersions(left, right, { author: 'Prawnik', openChanges: { left: 'reject' } });
  assert.equal(r.ok, false);
  if (!r.ok) {
    assert.equal(r.code, 'open_changes_resolution_failed');
    assert.equal(r.reason, EMPTY_STORY_SENTENCE('Wersji A', 'word/header1.xml', 'odrzucić'));
    assert.equal('bytes' in r, false);
  }
});

test('R6a-35 D: a header with two paragraphs still resolves a deleted mark (merge) with ok:true', async () => {
  const twoParas = `<w:p><w:pPr><w:rPr><w:del w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Ala </w:t></w:r></w:p><w:p><w:r><w:t>ma kota</w:t></w:r></w:p>`;
  const left = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml(twoParas) });
  const right = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, {
    'word/header1.xml': headerXml('<w:p><w:r><w:t xml:space="preserve">Ala </w:t></w:r><w:r><w:t>ma kota</w:t></w:r></w:p>'),
  });
  const r = await compareVersions(left, right, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(r.ok, true, r.ok ? '' : r.reason);
  if (r.ok) assert.equal(r.report.generatedChangeCount, 0);
});

// R6a-E (review of 868619c): the only paragraph wrapped in a content control (w:sdt) must
// count as the story's paragraph; footers and comments are stories too.
test('R6a-36 E: sole paragraph inside w:sdt in a header, footer or comment is never dropped by accept', async () => {
  const delMark = `<w:p><w:pPr><w:rPr><w:del w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr></w:p>`;
  const sdt = (inner: string) => `<w:sdt><w:sdtPr/><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

  const hL = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml(sdt(delMark)) });
  const hR = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml(sdt('<w:p/>')) });
  const r1 = await compareVersions(hL, hR, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(r1.ok, false);
  if (!r1.ok) {
    assert.equal(r1.reason, EMPTY_STORY_SENTENCE('Wersji A', 'word/header1.xml', 'przyjąć'));
    assert.equal('bytes' in r1, false);
  }

  const sectWithFooter = '<w:sectPr><w:footerReference w:type="default" r:id="rIdR5p1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
  const ftr = (inner: string) => `${XML_DECL}<w:ftr ${W_ATTRS}>${inner}</w:ftr>`;
  const fL = await syntheticPackage(BODY_TEXT + sectWithFooter, { 'word/footer1.xml': ftr(delMark) });
  const fR = await syntheticPackage(BODY_TEXT + sectWithFooter, { 'word/footer1.xml': ftr('<w:p/>') });
  const r2 = await compareVersions(fL, fR, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(r2.ok, false);
  if (!r2.ok) {
    assert.equal(r2.reason, EMPTY_STORY_SENTENCE('Wersji A', 'word/footer1.xml', 'przyjąć'));
    assert.equal('bytes' in r2, false);
  }

  const comments = (inner: string) =>
    `${XML_DECL}<w:comments ${W_ATTRS}><w:comment w:id="1" w:author="Jan Kowalski" w:date="2026-11-20T10:00:00Z">${inner}</w:comment></w:comments>`;
  const body = `<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Tekst</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>${DEFAULT_SECT}`;
  const cL = await syntheticPackage(body, { 'word/comments.xml': comments(sdt(delMark)) });
  const cR = await syntheticPackage(body, { 'word/comments.xml': comments(sdt('<w:p/>')) });
  const r3 = await compareVersions(cL, cR, { author: 'Prawnik', openChanges: { left: 'accept' } });
  assert.equal(r3.ok, false);
  if (!r3.ok) {
    assert.equal(r3.reason, EMPTY_STORY_SENTENCE('Wersji A', 'word/comments.xml', 'przyjąć'));
    assert.equal('bytes' in r3, false);
  }
});

test('R6a-37 E: a dropped empty paragraph before a content control that keeps a paragraph is not refused as an empty story', async () => {
  const delMark = `<w:p><w:pPr><w:rPr><w:del w:id="1" ${JAN_ATTRS}/></w:rPr></w:pPr></w:p>`;
  const kept = '<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>Zostaje</w:t></w:r></w:p></w:sdtContent></w:sdt>';
  const left = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml(delMark + kept) });
  const right = await syntheticPackage(BODY_TEXT + SECT_WITH_HEADER, { 'word/header1.xml': headerXml(delMark + kept) });
  const r = await compareVersions(left, right, { author: 'Prawnik', openChanges: 'accept' });
  if (!r.ok) assert.notEqual(r.reason, EMPTY_STORY_SENTENCE('Wersji A', 'word/header1.xml', 'przyjąć'));
});

test('QA R4 F5: resolveFormattingChanges accepts (keeps current) and rejects (restores old) run and paragraph formatting, keeping the section break', async () => {
  const { resolveFormattingChanges } = await import('./compare-versions');
  const xml = '<w:body><w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:b/></w:rPr><w:sectPr><w:pgSz w:w="1"/></w:sectPr>'
    + '<w:pPrChange w:id="1" w:author="A"><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:pPrChange></w:pPr>'
    + '<w:r><w:rPr><w:i/><w:rPrChange w:id="2" w:author="A"><w:rPr><w:u w:val="single"/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p></w:body>';
  const accepted = resolveFormattingChanges(xml, 'accept');
  assert.doesNotMatch(accepted, /PrChange/);
  assert.match(accepted, /<w:pStyle w:val="Heading1"\/>/);
  assert.match(accepted, /<w:i\/>/);
  const rejected = resolveFormattingChanges(xml, 'reject');
  assert.doesNotMatch(rejected, /PrChange/);
  assert.match(rejected, /<w:pPr><w:pStyle w:val="Normal"\/><w:rPr><w:b\/><\/w:rPr><w:sectPr><w:pgSz w:w="1"\/><\/w:sectPr><\/w:pPr>/);
  assert.match(rejected, /<w:r><w:rPr><w:u w:val="single"\/><\/w:rPr><w:t>x<\/w:t><\/w:r>/);
});

test('QA R4 review: rejecting a paragraph formatting change whose record holds the old mark rPr does not duplicate it', async () => {
  const { resolveFormattingChanges } = await import('./compare-versions');
  const xml = '<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:b/></w:rPr>'
    + '<w:pPrChange w:id="1" w:author="A"><w:pPr><w:jc w:val="left"/><w:rPr><w:i/></w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>x</w:t></w:r></w:p>';
  const rejected = resolveFormattingChanges(xml, 'reject');
  assert.equal((rejected.match(/<w:rPr>/g) ?? []).length, 1, rejected);
  assert.match(rejected, /<w:pPr><w:jc w:val="left"\/><w:rPr><w:i\/><\/w:rPr><\/w:pPr>/);
  const nested = '<w:p><w:pPr><w:rPr><w:b/><w:rPrChange w:id="2" w:author="A"><w:rPr/></w:rPrChange></w:rPr></w:pPr><w:r><w:t>y</w:t></w:r></w:p>';
  const accepted = resolveFormattingChanges(nested, 'accept');
  assert.equal(accepted, '<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>y</w:t></w:r></w:p>');
});

test('QA R4 review: reject keeps a tracked paragraph-mark deletion and resolves a nested mark rPrChange', async () => {
  const { resolveFormattingChanges } = await import('./compare-versions');
  const withMarkDel = '<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:del w:id="5" w:author="A"/><w:b/></w:rPr>'
    + '<w:pPrChange w:id="1" w:author="A"><w:pPr><w:jc w:val="left"/><w:rPr><w:i/></w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>x</w:t></w:r></w:p>';
  const rejected = resolveFormattingChanges(withMarkDel, 'reject');
  assert.match(rejected, /<w:pPr><w:jc w:val="left"\/><w:rPr><w:i\/><w:del w:id="5" w:author="A"\/><\/w:rPr><\/w:pPr>/);
  const nested = '<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:b/><w:rPrChange w:id="2" w:author="A"><w:rPr><w:u w:val="single"/></w:rPr></w:rPrChange></w:rPr>'
    + '<w:pPrChange w:id="1" w:author="A"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>y</w:t></w:r></w:p>';
  const r2 = resolveFormattingChanges(nested, 'reject');
  assert.doesNotMatch(r2, /PrChange/);
  assert.match(r2, /<w:pPr><w:rPr><w:u w:val="single"\/><\/w:rPr><\/w:pPr>/);
});
