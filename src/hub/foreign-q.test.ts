import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import { collectForeignElements, readForeignPackageParts } from '../core/foreign-invariant';
import type { TrackedChangeSummary } from '../core/types';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const lawyer = 'r.pr. Jan Kowalski';
const anna = 'Anna Nowak';

async function openPackage(t: TestContext, body: string, extras: Record<string, string> = {}, defaultAuthor = lawyer) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-foreign-q-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${ns}><w:body>${body}</w:body></w:document>`);
  for (const [part, xml] of Object.entries(extras)) zip.file(part, xml);
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), bytes);
  const hub = new LexDocxHubService(dir, defaultAuthor);
  return { hub, opened: await hub.openDocument('Umowa.docx'), bytes };
}

async function documentXml(file: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return zip.file('word/document.xml')!.async('string');
}

function modalHtml(trackedChanges: TrackedChangeSummary[]): string {
  return renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: lawyer,
    openVerificationFlags: 0,
    trackedChanges,
    initialMode: 'clean',
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('Nieoczekiwany eksport')),
    onAcceptChange: () => Promise.resolve(),
    onRejectChange: () => Promise.resolve(),
    onAcceptAllByAuthor: () => Promise.resolve(),
    onRejectAllByAuthor: () => Promise.resolve(),
  }));
}

function submitButtonDisabled(html: string): boolean {
  const button = html.match(/<button(?=\s)[^>]*\stype="submit"[^>]*>/)?.[0];
  assert.ok(button, 'Brak przycisku eksportu');
  return /\sdisabled(?=[=\s>])/.test(button.replace(/"[^"]*"|'[^']*'/g, ''));
}

function tableWith(change: string): string {
  return `<w:tbl><w:tr><w:tblPrEx>${change}</w:tblPrEx><w:tc><w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
}

test('Q1 preserves the exact XML of an authorless table property exception on redline export', async (t) => {
  const change = '<w:tblPrExChange w:id="68" w:rsidR="00AA11BB"><w:tblPrEx/></w:tblPrExChange>';
  const { hub, opened, bytes } = await openPackage(t, tableWith(change));
  const parts = await readForeignPackageParts(bytes);
  const foreign = collectForeignElements(parts, new Set(['Asystent', lawyer]));
  assert.equal(foreign.find(({ name }) => name === 'w:tblPrExChange')?.outerXml, change);
  const out = await hub.exportForClient(opened.docId, 'redline');
  assert.ok((await documentXml(out.outputPath)).includes(change));
});

test('Q1 clean export accepts the lawyer’s own table property exception', async (t) => {
  const change = `<w:tblPrExChange w:id="68" w:author="${lawyer}"><w:tblPrEx/></w:tblPrExChange>`;
  const { hub, opened } = await openPackage(t, tableWith(change));
  assert.equal(submitButtonDisabled(modalHtml(opened.snapshot.trackedChanges)), false);
  const out = await hub.exportForClient(opened.docId, 'clean');
  assert.doesNotMatch(await documentXml(out.outputPath), /w:tblPrExChange/);
});

test('Q2 the inline review bar lets an explicitly recorded author named Nieznany be resolved', async (t) => {
  const body = '<w:p><w:ins w:id="41" w:author="Nieznany"><w:r><w:t>Postanowienie</w:t></w:r></w:ins></w:p>';
  const { hub, opened } = await openPackage(t, body);
  const accepted = await hub.resolveChange(opened.docId, 'chg_41', 'accept');
  assert.equal(accepted.result.status, 'applied', accepted.result.reason);
});

test('Q2 whitespace in a revision author is displayed as Nieznany', async (t) => {
  const body = '<w:p><w:ins w:id="42" w:author="   "><w:r><w:t>Postanowienie</w:t></w:r></w:ins></w:p>';
  const { opened } = await openPackage(t, body);
  assert.equal(opened.snapshot.trackedChanges[0]?.author, 'Nieznany');
});

test('Q3 clean export accepts the lawyer’s deletion nested in the assistant’s insertion', async (t) => {
  const body =
    `<w:p><w:ins w:id="1" w:author="Asystent"><w:r><w:t>Tekst</w:t></w:r>` +
    `<w:del w:id="2" w:author="${lawyer}"><w:r><w:delText>Skreślenie</w:delText></w:r></w:del></w:ins></w:p>`;
  const { hub, opened } = await openPackage(t, body);
  assert.equal(submitButtonDisabled(modalHtml(opened.snapshot.trackedChanges)), false);
  const out = await hub.exportForClient(opened.docId, 'clean');
  const xml = await documentXml(out.outputPath);
  assert.match(xml, /Tekst/);
  assert.doesNotMatch(xml, /Skreślenie|<w:(?:del|ins)\b/);
});

test('Q5 the configured lawyer name is trimmed before the redline author collision check', async (t) => {
  const otherSpelling = lawyer.toUpperCase();
  const foreign = `<w:ins w:id="2" w:author="${otherSpelling}"><w:r><w:t>Cudze</w:t></w:r></w:ins>`;
  const body = `<w:p><w:ins w:id="1" w:author="Asystent"><w:r><w:t>Moje</w:t></w:r></w:ins>${foreign}</w:p>`;
  const { hub, opened } = await openPackage(t, body, {}, `  ${lawyer}  `);
  const out = await hub.exportForClient(opened.docId, 'redline');
  const xml = await documentXml(out.outputPath);
  assert.match(xml, /w:author="r\.pr\. Jan Kowalski"/);
  assert.ok(xml.includes(foreign));
});

function formattedRun(author: string, text: string, id = 50): string {
  return `<w:r><w:rPr><w:b/><w:rPrChange w:id="${id}" w:author="${author}"><w:rPr/></w:rPrChange></w:rPr><w:t>${text}</w:t></w:r>`;
}

test('Q6 each repeated format revision ID is listed before clean export', async (t) => {
  const body =
    `<w:p>${formattedRun(lawyer, 'Moje')}</w:p>` +
    `<w:p>${formattedRun(anna, 'Cudze')}${formattedRun(anna, 'Dalsze')}</w:p>`;
  const { hub, opened } = await openPackage(t, body);
  const changes = opened.snapshot.trackedChanges;
  assert.equal(changes.length, 2);
  assert.ok(changes.every(({ author, anchorId }) => author === anna && anchorId === 'p_002'));
  assert.equal(new Set(changes.map(({ changeId }) => changeId)).size, 2);
  assert.equal(submitButtonDisabled(modalHtml(changes)), true);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /zmiana formatu/);
});

const glossaryPart = 'word/glossary/document.xml';
const glossary = (body: string) =>
  `<w:glossaryDocument ${ns}><w:docParts><w:docPart><w:docPartBody>${body}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`;
const plainParagraph = '<w:p><w:r><w:t>Postanowienie</w:t></w:r></w:p>';

test('Q7 unsupported glossary control changes are listed before clean export', async (t) => {
  const id = '7';
  const start = `<w:customXmlDelRangeStart w:id="${id}" w:author="${anna}"/>`;
  const end = `<w:customXmlDelRangeEnd w:id="${id}"/>`;
  const control = `<w:sdt><w:sdtContent>${plainParagraph}</w:sdtContent></w:sdt>`;
  const { hub, opened } = await openPackage(t, plainParagraph, { [glossaryPart]: glossary(start + control + end) });
  const html = modalHtml(opened.snapshot.trackedChanges);
  assert.equal(opened.snapshot.trackedChanges.length, 1);
  assert.equal(submitButtonDisabled(html), true);
  assert.match(html, /Glosariusz/);
  assert.match(html, /nierozstrzygniętą zmianą kontrolki treści/);
  assert.doesNotMatch(html, />Przyjmij<|>Odrzuć</);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /nierozstrzygniętą zmianą kontrolki treści/);
});

test('Q7 own unsupported glossary structure changes retain their actual reason for blocking export', async (t) => {
  for (const [name, reason] of [
    ['cellIns', 'wstawienie komórki tabeli'],
    ['cellDel', 'usunięcie komórki tabeli'],
    ['cellMerge', 'scalenie komórek tabeli'],
    ['numberingChange', 'zmiana numeracji'],
  ]) {
    const marker = `<w:${name} w:id="8" w:author="${lawyer}"/>`;
    const content = name === 'numberingChange'
      ? `<w:p><w:pPr><w:numPr>${marker}</w:numPr></w:pPr><w:r><w:t>Lista</w:t></w:r></w:p>`
      : `<w:tbl><w:tr><w:tc><w:tcPr>${marker}</w:tcPr>${plainParagraph}</w:tc></w:tr></w:tbl>`;
    const { hub, opened } = await openPackage(t, plainParagraph, { [glossaryPart]: glossary(content) });
    const html = modalHtml(opened.snapshot.trackedChanges);
    assert.equal(submitButtonDisabled(html), true, name);
    assert.ok(html.includes(reason), name);
    assert.doesNotMatch(html, />Przyjmij<|>Odrzuć</);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), (error: Error) =>
      error.message.includes(reason) && !error.message.includes('zmiany innych autorów'));
  }
});

test('Q8 direct decisions on a listed format change explain why Word is required', async (t) => {
  const { hub, opened } = await openPackage(t, `<w:p>${formattedRun(anna, 'Klauzula')}</w:p>`);
  const [change] = opened.snapshot.trackedChanges;
  assert.ok(change);
  for (const action of ['accept', 'reject'] as const) {
    const { result, decisionMessage } = await hub.resolveChange(opened.docId, change.changeId, action);
    assert.equal(result.status, 'rejected');
    assert.match(decisionMessage, /zmiana formatu.*Wordzie/);
    assert.doesNotMatch(decisionMessage, /Nie znaleziono|pkg:|w:[a-z]/i);
  }
});

test('Q8 the bulk decision counts the visible changes of the selected author', async (t) => {
  const insertion = `<w:ins w:id="1" w:author="${lawyer}"><w:r><w:t>Wstawka</w:t></w:r></w:ins>`;
  const { hub, opened } = await openPackage(t, `<w:p>${insertion}${formattedRun(lawyer, 'Moja')}</w:p>`);
  assert.equal(opened.snapshot.trackedChanges.length, 1);
  const bulk = await hub.acceptAllChanges(opened.docId, lawyer);
  assert.equal(bulk.listedCount, 1);
  assert.equal(bulk.acceptedCount, 1);
  assert.deepEqual(bulk.unresolved, []);
});

test('Q9 the export test distinguishes a disabled attribute from a Tailwind class', () => {
  const enabled = modalHtml([]);
  const withDisabledClass = enabled.replace(
    /(<button type="submit"[^>]* class=")/,
    '$1disabled:opacity-45 ',
  );
  assert.notEqual(withDisabledClass, enabled);
  assert.equal(submitButtonDisabled(enabled), false);
  assert.equal(submitButtonDisabled(withDisabledClass), false);
  const source = fs.readFileSync(new URL('./export-modal.test.ts', import.meta.url), 'utf8');
  assert.doesNotMatch(source, /<button\[\^>\]\*type="submit"\[\^>\]\*disabled\[\^>\]\*>/);
});

test('Q10 an authorless revision does not reserve the client export name Nieznany', async (t) => {
  const authorless = '<w:ins w:id="7"><w:r><w:t>Niezmienione</w:t></w:r></w:ins>';
  const assistant = '<w:ins w:id="8" w:author="Asystent"><w:r><w:t>Dodane</w:t></w:r></w:ins>';
  const { hub, opened } = await openPackage(t, `<w:p>${authorless}${assistant}</w:p>`);
  const output = await hub.exportForClient(opened.docId, 'redline', 'Nieznany');
  const xml = await documentXml(output.outputPath);
  assert.ok(xml.includes(authorless));
  assert.match(xml, /w:author="Nieznany"/);
});

