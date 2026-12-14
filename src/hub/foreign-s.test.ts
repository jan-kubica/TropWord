import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import { exportDocxForClient } from '../core/ooxml-engine';
import { scanDocxZipForLeaks } from '../core/export-layer';
import type { DocumentSnapshot, ExportMode } from '../core/types';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const lawyer = 'r.pr. Jan Kowalski';
const anna = 'Anna Nowak';
const paragraph = '<w:p><w:r><w:t>Postanowienie</w:t></w:r></w:p>';

async function openPackage(t: TestContext, body: string, extras: Record<string, string> = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-foreign-s-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${ns}><w:body>${body}</w:body></w:document>`);
  for (const [part, xml] of Object.entries(extras)) zip.file(part, xml);
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), bytes);
  const hub = new LexDocxHubService(dir, lawyer);
  return { dir, hub, opened: await hub.openDocument('Umowa.docx'), bytes };
}

const foreignPerson =
  `<w15:people ${ns}><w15:person w15:author="${anna}"><w15:presenceInfo w15:providerId="None" w15:userId="Asystent"/></w15:person></w15:people>`;

for (const mode of ['redline', 'clean'] as const) {
  test(`S1 ${mode} export refuses an assistant user ID on a foreign person`, async (t) => {
    const { dir, hub, opened } = await openPackage(t, paragraph, { 'word/people.xml': foreignPerson });
    await assert.rejects(() => hub.exportForClient(opened.docId, mode), /word\/people\.xml.*w15:userId.*Asystent.*innego autora/);
    const suffix = mode === 'redline' ? 'klient' : 'final';
    assert.equal(fs.existsSync(path.join(dir, `Umowa.${suffix}.docx`)), false);
  });
}

test('S1 the ZIP audit flags assistant identity attributes already present in the original', async (t) => {
  const body = `<w:p author="Asystent" w15:initials='&#65;systent' w:userId="Asystent"><w:r><w:t>Asystent</w:t></w:r></w:p>`;
  const { bytes } = await openPackage(t, body, { 'word/people.xml': foreignPerson });
  const audit = await scanDocxZipForLeaks(bytes, ['Asystent'], bytes);
  assert.equal(audit.passed, false);
  assert.deepEqual(audit.leaks.map(({ file, positionClass, exportCount, originalCount }) =>
    [file, positionClass, exportCount, originalCount]), [
    ['word/document.xml', 'author', 3, 3],
    ['word/people.xml', 'author', 1, 1],
  ]);
});

async function readPart(file: string, part: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return zip.file(part)!.async('string');
}

for (const name of ['cellIns', 'cellDel', 'cellMerge', 'numberingChange']) {
  test(`S2 redline export replaces assistant identity on w:${name}`, async (t) => {
    const change = `<w:${name} w:id="8" w:author="Asystent" w15:author='&#65;systent'/>`;
    const body = name === 'numberingChange'
      ? `<w:p><w:pPr><w:numPr>${change}</w:numPr></w:pPr><w:r><w:t>Lista</w:t></w:r></w:p>`
      : `<w:tbl><w:tr><w:tc><w:tcPr>${change}</w:tcPr>${paragraph}</w:tc></w:tr></w:tbl>`;
    const { hub, opened } = await openPackage(t, body);
    const out = await hub.exportForClient(opened.docId, 'redline');
    const xml = await readPart(out.outputPath, 'word/document.xml');
    assert.ok(xml.includes(change.replace('Asystent', lawyer).replace('&#65;systent', lawyer)));
  });
}

test('S2 redline export replaces a bare assistant author and initials on a comment', async (t) => {
  const comment = `<w:comment w:id="2" author = 'Asystent' w:initials="Asystent">${paragraph}</w:comment>`;
  const comments = `<w:comments ${ns}>${comment}</w:comments>`;
  const { hub, opened } = await openPackage(t, paragraph, { 'word/comments.xml': comments });
  const out = await hub.exportForClient(opened.docId, 'redline', undefined, { assistantComments: 'include' });
  const xml = await readPart(out.outputPath, 'word/comments.xml');
  assert.match(xml, /author = 'r\.pr\. Jan Kowalski' w:initials="JK"/);
});

test('S2 both client exports identify conflicting bare and namespaced comment authors', async (t) => {
  const comment = `<w:comment w:id="2" w:author="${anna}" author='Asystent'>${paragraph}</w:comment>`;
  const comments = `<w:comments ${ns}>${comment}</w:comments>`;
  const { hub, opened } = await openPackage(t, paragraph, { 'word/comments.xml': comments });
  for (const mode of ['redline', 'clean'] as const) {
    await assert.rejects(() => hub.exportForClient(opened.docId, mode), /word\/comments\.xml.*sprzeczne wartości w atrybutach autora/);
  }
  assert.equal(await readPart(opened.model.originalPath, 'word/comments.xml'), comments);
});

function modalHtml(snapshot: DocumentSnapshot, initialMode: ExportMode = 'clean'): string {
  return renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: lawyer,
    openVerificationFlags: 0,
    trackedChanges: snapshot.trackedChanges,
    clientExportBlockers: snapshot.clientExportBlockers,
    initialMode,
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('Eksport zablokowany')),
    onAcceptChange: () => Promise.resolve(),
    onRejectChange: () => Promise.resolve(),
    onAcceptAllByAuthor: () => Promise.resolve(),
    onRejectAllByAuthor: () => Promise.resolve(),
  }));
}

function submitButtonDisabled(html: string): boolean {
  const button = html.match(/<button(?=\s)[^>]*\stype="submit"[^>]*>/)?.[0];
  assert.ok(button);
  return /\sdisabled(?=[=\s>])/.test(button.replace(/"[^"]*"|'[^']*'/g, ''));
}

const glossaryPart = 'word/glossary/document.xml';
const glossary = (body: string) =>
  `<w:glossaryDocument ${ns}><w:docParts><w:docPart><w:docPartBody>${body}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`;

for (const [part, wrap] of [
  [glossaryPart, glossary],
  ['word/numbering.xml', (body: string) => `<w:numbering ${ns}>${body}</w:numbering>`],
] as const) {
  test(`S3 an unpaired move in ${part} blocks clean export before source text can be dropped`, async (t) => {
    const source = `<w:p><w:moveFrom w:id="1" w:author="${lawyer}"><w:r><w:delText>Przeniesiono</w:delText></w:r></w:moveFrom></w:p>`;
    const { bytes, hub, opened } = await openPackage(t, paragraph, { [part]: wrap(source) });
    const check = (error: Error) => error.message.includes(part) && /nie ma pary źródło–cel/.test(error.message);
    await assert.rejects(() => exportDocxForClient(opened.model, { mode: 'clean', lawyerAuthor: lawyer, baseZipBytes: bytes }), check);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), check);
    const html = modalHtml(opened.snapshot);
    assert.equal(submitButtonDisabled(html), true);
    assert.match(html, /nie ma pary źródło–cel/);
  });
}

const nestedFormat = `<w:rPrChange w:id="11" w:author="${anna}"><w:rPr><w:i/></w:rPr></w:rPrChange>`;
const runWithNestedFormat =
  `<w:r><w:rPr><w:b/><w:rPrChange w:id="10" w:author="Asystent"><w:rPr>${nestedFormat}</w:rPr></w:rPrChange></w:rPr><w:t>Klauzula</w:t></w:r>`;

test('S3 clean serialization refuses a foreign property change inside an assistant property change', async (t) => {
  const { bytes, opened } = await openPackage(t, `<w:p>${runWithNestedFormat}</w:p>`);
  await assert.rejects(() => exportDocxForClient(opened.model, {
    mode: 'clean', lawyerAuthor: lawyer, baseZipBytes: bytes, cleanRevisionAuthors: new Set(['Asystent', lawyer]),
  }), /zmiany innych autorów.*word\/document\.xml/);
});

test('S3 the modal lists a foreign property change nested inside a different author’s formatting', async (t) => {
  const { hub, opened } = await openPackage(t, `<w:p>${runWithNestedFormat}</w:p>`);
  const summary = opened.snapshot.trackedChanges.find(({ author }) => author === anna);
  assert.match(summary?.resolutionMessage ?? '', /zmiana formatu/);
  assert.equal(submitButtonDisabled(modalHtml(opened.snapshot)), true);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /zmiana formatu/);
  const out = await hub.exportForClient(opened.docId, 'redline');
  assert.ok((await readPart(out.outputPath, 'word/document.xml')).includes(nestedFormat));
});

test('S4 repeated section revision IDs in a nested table and a body paragraph both reach the snapshot', async (t) => {
  const sectionParagraph = (author: string, text: string) =>
    `<w:p><w:pPr><w:sectPr><w:sectPrChange w:id="50" w:author="${author}"><w:sectPr/></w:sectPrChange></w:sectPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const nestedTable =
    `<w:tbl><w:tr><w:tc><w:tbl><w:tr><w:tc>${sectionParagraph(anna, 'Wewnątrz')}</w:tc></w:tr></w:tbl>${paragraph}</w:tc></w:tr></w:tbl>`;
  const { hub, opened } = await openPackage(t, nestedTable + sectionParagraph(lawyer, 'Na zewnątrz'));
  const foreign = opened.snapshot.trackedChanges.filter(({ author }) => author === anna);
  assert.equal(foreign.length, 1);
  assert.match(foreign[0].resolutionMessage ?? '', /zmiana właściwości sekcji/);
  assert.equal(submitButtonDisabled(modalHtml(opened.snapshot)), true);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /zmiana właściwości sekcji/);
});

test('S5 conflicting revision authors disable both export buttons with the package location', async (t) => {
  const revision = `<w:ins w:id="11" w:author="Asystent" w15:author="${anna}"><w:r><w:t>Wstawka</w:t></w:r></w:ins>`;
  const { hub, opened } = await openPackage(t, `<w:p>${revision}</w:p>`);
  for (const mode of ['redline', 'clean'] as const) {
    const html = modalHtml(opened.snapshot, mode);
    assert.equal(submitButtonDisabled(html), true, mode);
    assert.match(html, /word\/document\.xml.*sprzeczne wartości w atrybutach autora/);
    await assert.rejects(() => hub.exportForClient(opened.docId, mode), /sprzeczne wartości w atrybutach autora/);
  }
});

test('S5 conflicting authors in a comment disable both export buttons without adding a tracked change', async (t) => {
  const comments = `<w:comments ${ns}><w:comment w:id="1" w:author="${anna}" w15:author="Asystent">${paragraph}</w:comment></w:comments>`;
  const { hub, opened } = await openPackage(t, paragraph, { 'word/comments.xml': comments });
  assert.equal(opened.snapshot.trackedChanges.length, 0);
  for (const mode of ['redline', 'clean'] as const) {
    const html = modalHtml(opened.snapshot, mode);
    assert.equal(submitButtonDisabled(html), true, mode);
    assert.match(html, /word\/comments\.xml.*sprzeczne wartości w atrybutach autora/);
    await assert.rejects(() => hub.exportForClient(opened.docId, mode), /sprzeczne wartości w atrybutach autora/);
  }
});

test('S5 a passive content-control range reports conflicting authors as its blocking cause', async (t) => {
  const start = `<w:customXmlDelRangeStart w:id="7" w:author="Asystent" w15:author="${anna}"/>`;
  const control = `<w:sdt><w:sdtContent>${paragraph}</w:sdtContent></w:sdt>`;
  const end = '<w:customXmlDelRangeEnd w:id="7"/>';
  const { hub, opened } = await openPackage(t, paragraph, { [glossaryPart]: glossary(start + control + end) });
  const [change] = opened.snapshot.trackedChanges;
  assert.match(change?.resolutionMessage ?? '', /Glosariusz.*sprzeczne wartości w atrybutach autora/);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /sprzeczne wartości w atrybutach autora/);
});

for (const [label, character] of [
  ['U+00AD', '\u00AD'],
  ['U+200E', '\u200E'],
  ['U+200F', '\u200F'],
  ['U+E0061', '\u{E0061}'],
] as const) {
  test(`S6 an author name with ${label} still reserves that name in a client export`, async (t) => {
    const target = 'r.pr. Łukasz Król';
    const foreign = `<w:ins w:id="14" w:author="r.pr. Łuk${character}asz Król"><w:r><w:t>Cudza</w:t></w:r></w:ins>`;
    const own = '<w:ins w:id="15" w:author="Asystent"><w:r><w:t>Moja</w:t></w:r></w:ins>';
    const { dir, hub, opened } = await openPackage(t, `<w:p>${foreign}${own}</w:p>`);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', target), /nazwiskiem innego autora/);
    assert.equal(fs.existsSync(path.join(dir, 'Umowa.klient.docx')), false);
    const otherAuthor = `Ewa${character} Lis`;
    const out = await hub.exportForClient(opened.docId, 'redline', otherAuthor);
    const xml = await readPart(out.outputPath, 'word/document.xml');
    assert.ok(xml.includes(foreign));
    assert.ok(xml.includes(`w:author="${otherAuthor}"`));
  });
}
