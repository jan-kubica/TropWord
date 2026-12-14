import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import { type DocumentSnapshot, type ExportMode } from '../core/types';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const lawyer = 'r.pr. Jan Kowalski';
const anna = 'Anna Nowak';
const paragraph = '<w:p><w:r><w:t>Postanowienie</w:t></w:r></w:p>';

async function openPackage(t: TestContext, body: string, extras: Record<string, string> = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-foreign-w-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document ${ns}><w:body>${body}</w:body></w:document>`);
  for (const [part, xml] of Object.entries(extras)) zip.file(part, xml);
  const bytes = await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
  fs.writeFileSync(path.join(dir, 'Umowa.docx'), bytes);
  const hub = new LexDocxHubService(dir, lawyer);
  return { dir, hub, opened: await hub.openDocument('Umowa.docx'), bytes };
}

function submitDisabled(snapshot: DocumentSnapshot, initialMode: ExportMode): boolean {
  const html = renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: lawyer,
    openVerificationFlags: 0,
    trackedChanges: snapshot.trackedChanges,
    clientExportBlockers: snapshot.clientExportBlockers,
    cleanExportBlockers: snapshot.cleanExportBlockers,
    initialMode,
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('nie wywołano')),
    onAcceptChange: () => Promise.resolve(),
    onRejectChange: () => Promise.resolve(),
    onAcceptAllByAuthor: () => Promise.resolve(),
    onRejectAllByAuthor: () => Promise.resolve(),
  }));
  const button = html.match(/<button(?=\s)[^>]*\stype="submit"[^>]*>/)?.[0] ?? '';
  return /\sdisabled(?=[=\s>])/.test(button.replace(/"[^"]*"|'[^']*'/g, ''));
}

const piotr = 'Piotr Zieliński';
const mark = `<w:p><w:pPr><w:rPr><w:ins w:id="12" w:author="${piotr}"/></w:rPr></w:pPr><w:r><w:t>Nagłówek</w:t></w:r></w:p>`;
const grid = `<w:tbl><w:tblGrid><w:tblGridChange w:id="10" w:author="${anna}"><w:tblGrid>${mark}</w:tblGrid></w:tblGridChange></w:tblGrid><w:tr><w:tc>${paragraph}</w:tc></w:tr></w:tbl>`;
const header = (inner: string) => ({ 'word/header1.xml': `<w:hdr ${ns}>${inner}</w:hdr>` });

test('W2 nested revisions identify conflicting authorship on the outer property change', async (t) => {
  const conflicting = `w:author="${anna}" w15:author="${piotr}"`;
  const inner = `<w:ins w:id="12" w:author="${piotr}"/>`;
  const body = `<w:p><w:pPr><w:pPrChange w:id="10" ${conflicting}><w:pPr><w:rPr>${inner}</w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Treść</w:t></w:r></w:p>`;
  const cases: Array<[string, string, Record<string, string>]> = [
    ['body', body, {}],
    ['header', paragraph, header(grid.replace(`w:author="${anna}"`, conflicting))],
  ];
  for (const [label, body, extras] of cases) {
    await t.test(label, async (t) => {
      const { opened } = await openPackage(t, body, extras);
      const change = opened.snapshot.trackedChanges.find((item) => item.author === piotr);
      assert.ok(change);
      assert.match(change.resolutionMessage ?? '', /ze sprzecznymi wartościami w atrybutach autora zawiera zmianę autora Piotr Zieliński/);
    });
  }
});

test('W3 non-Word revisions that clean export refuses appear in the clean blocker list', async (t) => {
  const identity = 'w:initials="Asys&#173;tent"';
  const foreignDeletion = `<w:del w:author="${anna}" ${identity}/>`;
  const cases: Array<[string, string, boolean]> = [
    ['foreign deletion', foreignDeletion, true],
    ['authorless deletion', `<w:del ${identity}/>`, true],
    ['conflicting authors', `<w:del w:author="Asystent" w15:author="${anna}" ${identity}/>`, true],
    ['assistant spelling variant', '<w:ins w:author="ASYSTENT"/>', true],
    ['foreign child of own deletion', `<w:del w:author="${lawyer}">${foreignDeletion}</w:del>`, true],
    ['non-resolvable child of own deletion', `<w:del w:author="Asystent"><w:cellIns w:author="Asystent" ${identity}/></w:del>`, true],
    ['foreign revision inside comment reference run', `<w:r ${identity}><w:rPr><w:rPrChange w:author="${anna}"><w:rPr/></w:rPrChange></w:rPr><w:commentReference w:id="1"/></w:r>`, true],
    ['foreign revision without assistant identity', `<w:del w:author="${anna}"/>`, false],
  ];
  const part = 'customXml/item1.xml';
  for (const [label, xml, redlineBlocked] of cases) {
    await t.test(label, async (t) => {
      const { hub, opened } = await openPackage(t, paragraph, { [part]: `<root ${ns}>${xml}</root>` });
      await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /customXml\/item1\.xml/);
      assert.equal(submitDisabled(opened.snapshot, 'redline'), redlineBlocked);
      assert.equal(submitDisabled(opened.snapshot, 'clean'), true);
      assert.ok(opened.snapshot.cleanExportBlockers?.some((message) => message.includes(part)));
    });
  }
});

test('W3 an own revision that is the only XML root blocks clean export before it is requested', async (t) => {
  const part = 'customXml/item1.xml';
  for (const identity of ['', ' w:initials="Asys&#173;tent"']) {
    await t.test(identity ? 'with assistant identity' : 'without assistant identity', async (t) => {
      const root = `<w:del ${ns} w:author="${lawyer}"${identity}/>`;
      const { hub, opened } = await openPackage(t, paragraph, { [part]: `<?xml version="1.0"?>\n<!-- retained comment -->${root}` });
      await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /customXml\/item1\.xml/);
      assert.equal(submitDisabled(opened.snapshot, 'redline'), Boolean(identity));
      assert.equal(submitDisabled(opened.snapshot, 'clean'), true);
      assert.ok(opened.snapshot.cleanExportBlockers?.some((message) => message.includes(part)));
    });
  }
});

test('W3 dropping own markup in a non-Word part leaves clean export available and retains text', async (t) => {
  const part = 'customXml/item1.xml';
  const xml = `<root ${ns}><w:del w:author="${lawyer}" w:initials="Asys&#173;tent"/><w:ins w:author="Asystent">Zachowany tekst</w:ins></root>`;
  const { hub, opened } = await openPackage(t, paragraph, { [part]: xml });
  assert.equal(submitDisabled(opened.snapshot, 'redline'), true);
  assert.equal(submitDisabled(opened.snapshot, 'clean'), false);
  const out = await hub.exportForClient(opened.docId, 'clean');
  assert.equal(out.leakAudit.passed, true);
  const zip = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
  assert.equal(await zip.file(part)?.async('string'), `<root ${ns}>Zachowany tekst</root>`);
});
