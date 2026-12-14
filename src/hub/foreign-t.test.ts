import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import type { DocumentSnapshot, ExportMode } from '../core/types';
import { exportDocxForClient } from '../core/ooxml-engine';
import { remapAssistantAuthorInDocxZip } from '../core/export-layer';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const lawyer = 'r.pr. Jan Kowalski';
const anna = 'Anna Nowak';
const paragraph = '<w:p><w:r><w:t>Postanowienie</w:t></w:r></w:p>';

async function openPackage(t: TestContext, body: string, extras: Record<string, string> = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-foreign-t-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${ns}><w:body>${body}</w:body></w:document>`);
  for (const [part, xml] of Object.entries(extras)) zip.file(part, xml);
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), bytes);
  const hub = new LexDocxHubService(dir, lawyer);
  return { dir, hub, opened: await hub.openDocument('Umowa.docx'), bytes };
}

async function readPart(file: string, part: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return zip.file(part)!.async('string');
}

test('T1 clean export accepts the configured lawyer’s deletion containing an assistant insertion', async (t) => {
  const body =
    `<w:p><w:del w:id="1" w:author="${lawyer}"><w:r><w:delText>Usunięto</w:delText></w:r>` +
    '<w:ins w:id="2" w:author="Asystent"><w:r><w:t>Zagnieżdżone</w:t></w:r></w:ins>' +
    '</w:del><w:r><w:t>Zostaje</w:t></w:r></w:p>';
  const { hub, opened } = await openPackage(t, body);
  const out = await hub.exportForClient(opened.docId, 'clean');
  const xml = await readPart(out.outputPath, 'word/document.xml');
  assert.match(xml, /Zostaje/);
  assert.doesNotMatch(xml, /Asystent|Usunięto|Zagnieżdżone|<w:(?:ins|del)\b/);
});

test('T1 redline export gives the lawyer an assistant insertion inside the lawyer’s own deletion', async (t) => {
  const body =
    `<w:p><w:del w:id="1" w:author="${lawyer}" w:date="2026-01-02T10:00:00Z"><w:r><w:delText>Usunięto</w:delText></w:r>` +
    '<w:ins w:id="2" w:author="Asystent" w:date="2026-01-02T11:00:00Z"><w:r><w:t>Zagnieżdżone</w:t></w:r></w:ins>' +
    '</w:del><w:r><w:t>Zostaje</w:t></w:r></w:p>';
  const { hub, opened } = await openPackage(t, body);
  const out = await hub.exportForClient(opened.docId, 'redline');
  const xml = await readPart(out.outputPath, 'word/document.xml');
  assert.doesNotMatch(xml, /Asystent/);
  assert.match(xml, new RegExp(`<w:ins w:id="2" w:author="${lawyer}"`));
  assert.match(xml, new RegExp(`<w:del w:id="1" w:author="${lawyer}" w:date="2026-01-02T10:00:00Z">`));
});

test('T1 the export screen lists no blocker for the lawyer’s own wrapper but still lists one for another author’s wrapper', async (t) => {
  const inner = '<w:ins w:id="2" w:author="Asystent" w:date="2026-01-02T11:00:00Z"><w:r><w:t>Zagnieżdżone</w:t></w:r></w:ins>';
  const own = await openPackage(t, `<w:p><w:del w:id="1" w:author="${lawyer}"><w:r><w:delText>A</w:delText></w:r>${inner}</w:del></w:p>`);
  assert.deepEqual(own.opened.snapshot.clientExportBlockers ?? [], []);
  const foreign = await openPackage(t, `<w:p><w:del w:id="1" w:author="${anna}"><w:r><w:delText>A</w:delText></w:r>${inner}</w:del></w:p>`);
  assert.equal(foreign.opened.snapshot.clientExportBlockers?.length, 1);
  await assert.rejects(() => foreign.hub.exportForClient(foreign.opened.docId, 'redline'), /innego autora/);
});

test('T2 the document state read on start or page refresh carries the client export blockers', async (t) => {
  const comments = `<w:comments ${ns}><w:comment w:id="1" w:author="${anna}" w15:author="Asystent">${paragraph}</w:comment></w:comments>`;
  const { hub, opened } = await openPackage(t, paragraph, { 'word/comments.xml': comments });
  assert.equal(opened.snapshot.clientExportBlockers?.length, 1);
  const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { clientExportBlockers?: string[] };
  assert.deepEqual(inspected.clientExportBlockers, opened.snapshot.clientExportBlockers);
});

test('T3 assistant identity left on the lawyer’s own comment or person is listed before export', async (t) => {
  const cases: Array<[string, string]> = [
    ['word/comments.xml', `<w:comments ${ns}><w:comment w:id="1" w:author="${lawyer}" w:initials="Asystent">${paragraph}</w:comment></w:comments>`],
    ['word/people.xml', `<w15:people ${ns}><w15:person w15:author="${lawyer}"><w15:presenceInfo w15:providerId="None" w15:userId="asystent"/></w15:person></w15:people>`],
  ];
  for (const [part, xml] of cases) {
    const { hub, opened } = await openPackage(t, paragraph, { [part]: xml });
    const blockers = opened.snapshot.clientExportBlockers ?? [];
    assert.equal(blockers.length, 1, part);
    assert.match(blockers[0], new RegExp(part.replace('.', '\\.')), part);
    assert.doesNotMatch(blockers[0], /innego autora/, part);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'redline'), part);
  }
});

test('T3 the export name is not an own author when the caller lists the own authors', async (t) => {
  const body =
    `<w:p><w:del w:id="1" w:author="${anna}" w:date="2026-01-01T10:00:00Z"><w:r><w:delText>Cudze</w:delText></w:r>` +
    '<w:ins w:id="2" w:author="Asystent" w:date="2026-01-01T11:00:00Z"><w:r><w:t>Wewnątrz</w:t></w:r></w:ins></w:del></w:p>';
  const { bytes, opened } = await openPackage(t, body);
  const own = new Set(['Asystent', lawyer]);
  await assert.rejects(
    () => exportDocxForClient(opened.model, { mode: 'redline', lawyerAuthor: anna, baseZipBytes: bytes, cleanRevisionAuthors: own }),
    /innego autora/,
  );
  await assert.rejects(() => remapAssistantAuthorInDocxZip(bytes, 'Asystent', anna, { ownAuthors: own }), /innego autora/);
});

test('T3 the exact assistant user id on the lawyer’s own person is replaced, not blocked', async (t) => {
  const people = `<w15:people ${ns}><w15:person w15:author="${lawyer}"><w15:presenceInfo w15:providerId="None" w15:userId="Asystent"/></w15:person></w15:people>`;
  const { hub, opened } = await openPackage(t, paragraph, { 'word/people.xml': people });
  assert.deepEqual(opened.snapshot.clientExportBlockers ?? [], []);
  const out = await hub.exportForClient(opened.docId, 'redline');
  const xml = await readPart(out.outputPath, 'word/people.xml');
  assert.doesNotMatch(xml, /Asystent/);
  assert.match(xml, new RegExp(`w15:userId="${lawyer}"`));
});

test('T4 any assistant identity the export does not replace is listed before export', async (t) => {
  const cases: Array<[string, string, Record<string, string>]> = [
    ['plain run inside the lawyer’s insertion',
      `<w:p><w:ins w:id="1" w:author="${lawyer}"><w:r w:author="Asystent"><w:t>Tekst</w:t></w:r></w:ins></w:p>`, {}],
    ['bare initials on the assistant insertion inside the lawyer’s deletion',
      `<w:p><w:del w:id="1" w:author="${lawyer}"><w:ins w:id="2" w:author="Asystent" initials="Asystent"><w:r><w:t>Tekst</w:t></w:r></w:ins></w:del></w:p>`, {}],
    ['initials on a run under the assistant insertion inside the lawyer’s insertion',
      `<w:p><w:ins w:id="1" w:author="${lawyer}"><w:ins w:id="2" w:author="Asystent"><w:r w:initials="Asystent"><w:t>Tekst</w:t></w:r></w:ins></w:ins></w:p>`, {}],
    ['case variant user id on the assistant child of the lawyer’s person', paragraph,
      { 'word/people.xml': `<w15:people ${ns}><w15:person w15:author="${lawyer}"><w15:presenceInfo w15:author="Asystent" w15:providerId="None" w15:userId="asystent"/></w15:person></w15:people>` }],
  ];
  for (const [label, body, extras] of cases) {
    const { hub, opened } = await openPackage(t, body, extras);
    assert.equal(opened.snapshot.clientExportBlockers?.length, 1, label);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'redline'), label);
  }
});

test('T4 assistant identity that the export replaces is not listed', async (t) => {
  const cases: Array<[string, string, Record<string, string>]> = [
    ['initials on the assistant insertion inside the lawyer’s deletion',
      `<w:p><w:del w:id="1" w:author="${lawyer}"><w:r><w:delText>A</w:delText></w:r><w:ins w:id="2" w:author="Asystent" w:initials="Asystent"><w:r><w:t>B</w:t></w:r></w:ins></w:del></w:p>`, {}],
    ['assistant reply under the lawyer’s comment', paragraph,
      { 'word/comments.xml': `<w:comments ${ns}><w:comment w:id="1" w:author="${lawyer}" w:initials="JK">${paragraph}</w:comment><w:comment w:id="2" w:author="Asystent" w:initials="Asystent">${paragraph}</w:comment></w:comments>` }],
  ];
  for (const [label, body, extras] of cases) {
    const { hub, opened } = await openPackage(t, body, extras);
    assert.deepEqual(opened.snapshot.clientExportBlockers ?? [], [], label);
    await hub.exportForClient(opened.docId, 'redline');
  }
});

function exportButtonDisabled(snapshot: DocumentSnapshot, initialMode: ExportMode): boolean {
  const props = {
    fileName: 'Umowa.docx',
    defaultAuthor: lawyer,
    openVerificationFlags: 0,
    trackedChanges: snapshot.trackedChanges,
    clientExportBlockers: snapshot.clientExportBlockers,
    cleanExportBlockers: (snapshot as { cleanExportBlockers?: string[] }).cleanExportBlockers,
    initialMode,
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('nie wywołano')),
    onAcceptChange: () => Promise.resolve(),
    onRejectChange: () => Promise.resolve(),
    onAcceptAllByAuthor: () => Promise.resolve(),
    onRejectAllByAuthor: () => Promise.resolve(),
  };
  const html = renderToStaticMarkup(createElement(ExportClientModal, props as Parameters<typeof ExportClientModal>[0]));
  const button = html.match(/<button(?=\s)[^>]*\stype="submit"[^>]*>/)?.[0] ?? '';
  return /\sdisabled(?=[=\s>])/.test(button.replace(/"[^"]*"|'[^']*'/g, ''));
}

test('T5 an identity that only the redline keeps does not block the clean export', async (t) => {
  const cases: Array<[string, string, Record<string, string>]> = [
    ['initials on the lawyer’s comment', paragraph,
      { 'word/comments.xml': `<w:comments ${ns}><w:comment w:id="1" w:author="${lawyer}" w:initials="Asystent">${paragraph}</w:comment></w:comments>` }],
    ['assistant run inside the lawyer’s deletion',
      `<w:p><w:del w:id="1" w:author="${lawyer}"><w:r w:author="Asystent"><w:delText>Stare</w:delText></w:r></w:del><w:r><w:t>Zostaje</w:t></w:r></w:p>`, {}],
  ];
  for (const [label, body, extras] of cases) {
    const { hub, opened } = await openPackage(t, body, extras);
    assert.equal(opened.snapshot.clientExportBlockers?.length, 1, label);
    assert.deepEqual((opened.snapshot as { cleanExportBlockers?: string[] }).cleanExportBlockers, [], label);
    assert.equal(exportButtonDisabled(opened.snapshot, 'redline'), true, label);
    assert.equal(exportButtonDisabled(opened.snapshot, 'clean'), false, label);
    const out = await hub.exportForClient(opened.docId, 'clean');
    const zip = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
    for (const name of Object.keys(zip.files)) {
      if (/\.xml$/.test(name)) assert.doesNotMatch(await zip.file(name)!.async('string'), /Asystent/, `${label}: ${name}`);
    }
  }
});

test('T5 an identity kept by both exports blocks both buttons', async (t) => {
  const body = `<w:p><w:ins w:id="1" w:author="${lawyer}"><w:r w:author="Asystent"><w:t>Tekst</w:t></w:r></w:ins></w:p>`;
  const { hub, opened } = await openPackage(t, body);
  assert.equal((opened.snapshot as { cleanExportBlockers?: string[] }).cleanExportBlockers?.length, 1);
  assert.equal(exportButtonDisabled(opened.snapshot, 'clean'), true);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'));
});

test('T5 the redline removes rsid from an assistant insertion inside the lawyer’s deletion and keeps the lawyer’s own', async (t) => {
  const body =
    `<w:p><w:del w:id="1" w:author="${lawyer}" w:rsidDel="FEED1111"><w:r><w:delText>A</w:delText></w:r>` +
    '<w:ins w:id="2" w:author="Asystent" w:rsidR="A1B2C3D4"><w:r><w:t>B</w:t></w:r></w:ins></w:del></w:p>';
  const { hub, opened } = await openPackage(t, body);
  const out = await hub.exportForClient(opened.docId, 'redline');
  const xml = await readPart(out.outputPath, 'word/document.xml');
  assert.doesNotMatch(xml, /A1B2C3D4/);
  assert.match(xml, /w:rsidDel="FEED1111"/);
});

test('T6 inside the lawyer’s own revisions only the assistant’s rsid is removed', async (t) => {
  const body =
    `<w:p><w:del w:id="1" w:author="${lawyer}" w:rsidDel="FEED1111"><w:r w:rsidDel="FEED2222"><w:delText>A</w:delText></w:r>` +
    '<w:ins w:id="2" w:author="Asystent" w:rsidR="A1B2C3D4"><w:r w:rsidR="B1B2C3D4"><w:t>B</w:t></w:r></w:ins></w:del>' +
    `<w:ins w:id="5" w:author="${lawyer}" w:rsidR="EEEE1111"><w:r w:rsidR="EEEE2222"><w:t>E</w:t></w:r></w:ins></w:p>`;
  const { hub, opened } = await openPackage(t, body);
  const out = await hub.exportForClient(opened.docId, 'redline');
  const xml = await readPart(out.outputPath, 'word/document.xml');
  for (const kept of ['FEED1111', 'FEED2222', 'EEEE1111', 'EEEE2222']) assert.match(xml, new RegExp(kept), kept);
  for (const removed of ['A1B2C3D4', 'B1B2C3D4']) assert.doesNotMatch(xml, new RegExp(removed), removed);
});
