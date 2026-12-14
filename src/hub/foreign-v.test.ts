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
import { remapAssistantAuthorInDocxZip, scanDocxZipForLeaks } from '../core/export-layer';
import { isChangeActionAvailable, type DocumentSnapshot, type ExportMode } from '../core/types';
import { describeLeak, LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const lawyer = 'r.pr. Jan Kowalski';
const anna = 'Anna Nowak';
const paragraph = '<w:p><w:r><w:t>Postanowienie</w:t></w:r></w:p>';

async function openPackage(t: TestContext, body: string, extras: Record<string, string> = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-foreign-v-'));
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

const listedFor = (snapshot: DocumentSnapshot, author: string) =>
  snapshot.trackedChanges.filter((change) => change.author === author);

// ---- V1 (U1b): a foreign revision nested in an assistant section or table change ----

const foreignIns = `<w:ins w:id="12" w:author="${anna}" w:date="2026-01-02T10:00:00Z" w:rsidR="CCCC1111"/>`;
const foreignDel =
  `<w:del w:id="13" w:author="${anna}" w:date="2026-01-02T10:00:00Z" w:rsidDel="CCCC2222"><w:r><w:delText>Cudze</w:delText></w:r></w:del>`;
const foreignPPr = `<w:pPrChange w:id="14" w:author="${anna}" w:date="2026-01-02T10:00:00Z" w:rsidR="CCCC3333"><w:pPr/></w:pPrChange>`;
const foreignRPr = `<w:rPrChange w:id="15" w:author="${anna}" w:date="2026-01-02T10:00:00Z" w:rsidR="CCCC4444"><w:rPr/></w:rPrChange>`;

function tableCases(foreign: string): Array<[string, string]> {
  return [
    ['body-level sectPrChange',
      `${paragraph}<w:sectPr><w:sectPrChange w:id="10" w:author="Asystent"><w:sectPr>${foreign}</w:sectPr></w:sectPrChange></w:sectPr>`],
    ['tblPrChange',
      `<w:tbl><w:tblPr><w:tblPrChange w:id="10" w:author="Asystent"><w:tblPr>${foreign}</w:tblPr></w:tblPrChange></w:tblPr><w:tr><w:tc>${paragraph}</w:tc></w:tr></w:tbl>`],
    ['trPrChange',
      `<w:tbl><w:tr><w:trPr><w:trPrChange w:id="10" w:author="Asystent"><w:trPr>${foreign}</w:trPr></w:trPrChange></w:trPr><w:tc>${paragraph}</w:tc></w:tr></w:tbl>`],
    ['tcPrChange',
      `<w:tbl><w:tr><w:tc><w:tcPr><w:tcPrChange w:id="10" w:author="Asystent"><w:tcPr>${foreign}</w:tcPr></w:tcPrChange></w:tcPr>${paragraph}</w:tc></w:tr></w:tbl>`],
    ['tblPrExChange',
      `<w:tbl><w:tr><w:tblPrEx><w:tblPrExChange w:id="10" w:author="Asystent"><w:tblPrEx>${foreign}</w:tblPrEx></w:tblPrExChange></w:tblPrEx><w:tc>${paragraph}</w:tc></w:tr></w:tbl>`],
    ['tblGridChange',
      `<w:tbl><w:tblGrid><w:gridCol w:w="100"/><w:tblGridChange w:id="10" w:author="Asystent"><w:tblGrid>${foreign}</w:tblGrid></w:tblGridChange></w:tblGrid><w:tr><w:tc>${paragraph}</w:tc></w:tr></w:tbl>`],
  ];
}

// A nested insertion or deletion is explained through the assistant change that holds it; a nested
// property change is listed like any other property change that the clean export cannot resolve.
const nestedChangeMessage = new RegExp(`zmiana [^.]* Asystenta zawiera zmianę autora ${anna} \\((?:wstawienie|usunięcie)\\)|zmiana (?:formatu|właściwości akapitu)\\) blokuje plik \\.final\\.docx`);

for (const [kind, foreign] of [['w:ins', foreignIns], ['w:del', foreignDel], ['w:pPrChange', foreignPPr], ['w:rPrChange', foreignRPr]] as const) {
  test(`V1 a foreign ${kind} inside an assistant section or table change is listed before the clean export`, async (t) => {
    const failures: string[] = [];
    for (const [label, body] of tableCases(foreign)) {
      const { dir, hub, opened } = await openPackage(t, body);
      const listed = listedFor(opened.snapshot, anna);
      if (listed.length !== 1) failures.push(`${label}: listed ${listed.length} changes of ${anna}`);
      else if (!/^Eksport czysty \(\.final\.docx\) jest zablokowany\./.test(listed[0].resolutionMessage ?? '') ||
        !(nestedChangeMessage.test(listed[0].resolutionMessage ?? ''))) {
        failures.push(`${label}: message ${listed[0].resolutionMessage}`);
      }
      if (!submitDisabled(opened.snapshot, 'clean')) failures.push(`${label}: .final.docx button is enabled`);
      await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /./, label);
      assert.equal(fs.existsSync(path.join(dir, 'Umowa.final.docx')), false, label);
      // The redline keeps the foreign element byte for byte, including its rsid and date.
      assert.equal(submitDisabled(opened.snapshot, 'redline'), false, `${label}: redline stays available`);
      const out = await hub.exportForClient(opened.docId, 'redline');
      assert.ok((await readPart(out.outputPath, 'word/document.xml')).includes(foreign), `${label}: bytes of the foreign ${kind}`);
    }
    assert.deepEqual(failures, []);
  });
}

test('V1 the lawyer’s own revision inside an assistant section or table change does not block the clean export', async (t) => {
  const own = `<w:ins w:id="12" w:author="${lawyer}" w:date="2026-01-02T10:00:00Z"/>`;
  for (const [label, body] of tableCases(own)) {
    const { hub, opened } = await openPackage(t, body);
    assert.equal(submitDisabled(opened.snapshot, 'clean'), false, label);
    const out = await hub.exportForClient(opened.docId, 'clean');
    assert.equal(out.leakAudit.passed, true, label);
  }
});

// ---- V2 (U1c): story parts list a nested foreign change once, and the lawyer's own change not at all as a blocker ----

const storyParts = (inner: string): Array<[string, Record<string, string>]> => {
  const change = `<w:pPrChange w:id="10" w:author="Asystent"><w:pPr><w:rPr>${inner}</w:rPr></w:pPr></w:pPrChange>`;
  const paragraphXml = (text: string) => `<w:p><w:pPr>${change}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  return [
    ['header', { 'word/header1.xml': `<w:hdr ${ns}>${paragraphXml('Nagłówek')}</w:hdr>` }],
    ['footer', { 'word/footer1.xml': `<w:ftr ${ns}>${paragraphXml('Stopka')}</w:ftr>` }],
    ['footnote', { 'word/footnotes.xml': `<w:footnotes ${ns}><w:footnote w:id="1">${paragraphXml('Przypis')}</w:footnote></w:footnotes>` }],
    ['endnote', { 'word/endnotes.xml': `<w:endnotes ${ns}><w:endnote w:id="1">${paragraphXml('Przypis końcowy')}</w:endnote></w:endnotes>` }],
  ];
};

for (const [kind, foreign] of [['w:ins', foreignIns], ['w:del', foreignDel]] as const) {
  test(`V2 a foreign ${kind} inside an assistant paragraph-property change in a header, footer or note is listed once`, async (t) => {
    const failures: string[] = [];
    for (const [label, extras] of storyParts(foreign)) {
      const { hub, opened } = await openPackage(t, paragraph, extras);
      const listed = listedFor(opened.snapshot, anna);
      if (listed.length !== 1) failures.push(`${label}: listed ${listed.length} times ${JSON.stringify(listed.map((c) => c.changeId))}`);
      if (!submitDisabled(opened.snapshot, 'clean')) failures.push(`${label}: .final.docx button is enabled`);
      await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /./, label);
    }
    assert.deepEqual(failures, []);
  });
}

test('V2 the lawyer’s own insertion inside an assistant paragraph-property change in a header, footer or note does not block the .final.docx', async (t) => {
  const own = `<w:ins w:id="12" w:author="${lawyer}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>Własne</w:t></w:r></w:ins>`;
  const failures: string[] = [];
  for (const [label, extras] of storyParts(own)) {
    const { hub, opened } = await openPackage(t, paragraph, extras);
    const blocking = opened.snapshot.trackedChanges.filter((c) => c.resolutionMessage && !c.canAcceptOnCleanExport);
    if (blocking.length > 0) failures.push(`${label}: blocking ${JSON.stringify(blocking.map((c) => [c.changeId, c.author, c.resolutionMessage]))}`);
    if (submitDisabled(opened.snapshot, 'clean')) failures.push(`${label}: .final.docx button is disabled`);
    try {
      const out = await hub.exportForClient(opened.docId, 'clean');
      if (!out.leakAudit.passed) failures.push(`${label}: leak audit failed`);
    } catch (error) {
      failures.push(`${label}: clean export refused: ${(error as Error).message}`);
    }
  }
  assert.deepEqual(failures, []);
});

// ---- V3 (U1d): the message names the real owner of the enclosing property change ----

function ownedByLawyerCases(foreign: string): Array<[string, string, Record<string, string>]> {
  const pPr = (inner: string) => `<w:pPr><w:pPrChange w:id="10" w:author="${lawyer}"><w:pPr>${inner}</w:pPr></w:pPrChange></w:pPr>`;
  return [
    ['body pPrChange', `<w:p>${pPr(`<w:rPr>${foreign}</w:rPr>`)}<w:r><w:t>Klauzula</w:t></w:r></w:p>`, {}],
    ['body rPrChange',
      `<w:p><w:r><w:rPr><w:rPrChange w:id="10" w:author="${lawyer}"><w:rPr>${foreign}</w:rPr></w:rPrChange></w:rPr><w:t>Klauzula</w:t></w:r></w:p>`, {}],
    ['body tblPrChange',
      `<w:tbl><w:tblPr><w:tblPrChange w:id="10" w:author="${lawyer}"><w:tblPr>${foreign}</w:tblPr></w:tblPrChange></w:tblPr><w:tr><w:tc>${paragraph}</w:tc></w:tr></w:tbl>`, {}],
    ['body sectPrChange',
      `${paragraph}<w:sectPr><w:sectPrChange w:id="10" w:author="${lawyer}"><w:sectPr>${foreign}</w:sectPr></w:sectPrChange></w:sectPr>`, {}],
    ['header pPrChange', paragraph,
      { 'word/header1.xml': `<w:hdr ${ns}><w:p>${pPr(`<w:rPr>${foreign}</w:rPr>`)}<w:r><w:t>Nagłówek</w:t></w:r></w:p></w:hdr>` }],
  ];
}

for (const [kind, foreign] of [['w:ins', foreignIns], ['w:del', foreignDel]] as const) {
  test(`V3 a foreign ${kind} inside the lawyer’s own property change is explained through the lawyer, not the assistant`, async (t) => {
    const failures: string[] = [];
    for (const [label, body, extras] of ownedByLawyerCases(foreign)) {
      const { dir, hub, opened } = await openPackage(t, body, extras);
      const listed = listedFor(opened.snapshot, anna);
      if (listed.length !== 1) {
        failures.push(`${label}: listed ${listed.length} changes of ${anna}`);
        continue;
      }
      const message = listed[0].resolutionMessage ?? '';
      if (/Asystent/.test(message)) failures.push(`${label}: names the assistant: ${message}`);
      if (!message.includes(`autora ${lawyer}`)) failures.push(`${label}: does not name the owner ${lawyer}: ${message}`);
      if (!message.includes(`zmianę autora ${anna}`)) failures.push(`${label}: does not name the author ${anna}: ${message}`);
      if (!submitDisabled(opened.snapshot, 'clean')) failures.push(`${label}: .final.docx button is enabled`);
      await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /./, label);
      assert.equal(fs.existsSync(path.join(dir, 'Umowa.final.docx')), false, label);
    }
    assert.deepEqual(failures, []);
  });
}

// ---- V4 (U3a, U3b): the clean blocker list mirrors what the clean export refuses ----

test('V4 a foreign assistant identity below an own element that the clean export deletes is on the clean blocker list', async (t) => {
  const cases: Array<[string, string, Record<string, string>]> = [
    ['own w:del, plain run with the assistant author, foreign w:t with assistant initials',
      `<w:p><w:del w:id="1" w:author="${lawyer}"><w:r w:author="Asystent"><w:delText w:author="${anna}" w:initials="Asystent">X</w:delText></w:r></w:del><w:r><w:t>Zostaje</w:t></w:r></w:p>`, {}],
    ['assistant w:pPrChange, w:pPr with the assistant author, foreign w:rPr with assistant initials',
      `<w:p><w:pPr><w:pPrChange w:id="1" w:author="Asystent"><w:pPr w:author="Asystent"><w:rPr w:author="${anna}" w:initials="Asystent"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Zostaje</w:t></w:r></w:p>`, {}],
    ['own comment part, paragraph with assistant initials, foreign w:ins with assistant initials', paragraph, {
      'word/comments.xml':
        `<w:comments ${ns}><w:comment w:id="1" w:author="${lawyer}"><w:p w:author="${lawyer}" w:initials="Asystent">` +
        `<w:ins w:id="2" w:author="${anna}" w:initials="Asystent"><w:r><w:t>X</w:t></w:r></w:ins></w:p></w:comment></w:comments>`,
    }],
  ];
  const failures: string[] = [];
  for (const [label, body, extras] of cases) {
    const { dir, hub, opened } = await openPackage(t, body, extras);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /./, `${label}: the clean export must refuse`);
    assert.equal(fs.existsSync(path.join(dir, 'Umowa.final.docx')), false, label);
    const clean = opened.snapshot.cleanExportBlockers ?? [];
    if (clean.length === 0) failures.push(`${label}: cleanExportBlockers is empty`);
    if (!submitDisabled(opened.snapshot, 'clean')) failures.push(`${label}: .final.docx button is enabled`);
    if ((opened.snapshot.clientExportBlockers ?? []).length === 0) failures.push(`${label}: clientExportBlockers is empty`);
  }
  assert.deepEqual(failures, []);
});

test('V4 an own paired content-control insertion with assistant initials does not block the .final.docx that removes it', async (t) => {
  const marker = (extra: string) =>
    `<w:customXmlInsRangeStart w:id="1" w:author="${lawyer}" ${extra}/>` +
    `<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:r><w:t>Kontrolka</w:t></w:r></w:sdtContent></w:sdt>` +
    `<w:customXmlInsRangeEnd w:id="1"/>`;
  for (const [label, body, extras] of [
    ['body', `<w:p>${marker('w:initials="Asystent"')}</w:p>`, {}],
    ['header', paragraph, { 'word/header1.xml': `<w:hdr ${ns}><w:p>${marker('w:initials="Asystent"')}</w:p></w:hdr>` }],
  ] as Array<[string, string, Record<string, string>]>) {
    const { hub, opened } = await openPackage(t, body, extras);
    assert.equal(opened.snapshot.clientExportBlockers?.length, 1, `${label}: the redline still refuses an identity the export does not replace`);
    assert.deepEqual(opened.snapshot.cleanExportBlockers, [], `${label}: clean list`);
    assert.equal(submitDisabled(opened.snapshot, 'clean'), false, label);
    const out = await hub.exportForClient(opened.docId, 'clean');
    assert.equal(out.leakAudit.passed, true, label);
    const zip = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
    for (const name of Object.keys(zip.files)) {
      if (/\.xml$/.test(name)) assert.doesNotMatch(await zip.file(name)!.async('string'), /Asystent/, `${label}: ${name}`);
    }
    await assert.rejects(() => hub.exportForClient(opened.docId, 'redline'), /tożsamość „Asystent”/, label);
  }
});

test('V4 an own content-control insertion with assistant initials that the clean export keeps still blocks it', async (t) => {
  // The end marker is missing, so the clean export cannot remove the start marker.
  const body = `<w:p><w:customXmlInsRangeStart w:id="1" w:author="${lawyer}" w:initials="Asystent"/><w:r><w:t>Tekst</w:t></w:r></w:p>`;
  const { hub, opened } = await openPackage(t, body);
  assert.ok((opened.snapshot.cleanExportBlockers ?? []).length + opened.snapshot.trackedChanges.length > 0);
  assert.equal(submitDisabled(opened.snapshot, 'clean'), true);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'));
});

// ---- V5 (U4b): the engine itself refuses an invisible variant of the assistant name ----

const invisibleAssistantNames: Array<[string, string]> = [
  ['plain Asystent', 'Asystent'],
  ['lower case', 'asystent'],
  ['soft hyphen U+00AD', 'Asys\u00ADtent'],
  ['zero width space U+200B', 'Asystent\u200B'],
  ['combining grapheme joiner U+034F', 'Asys\u034Ftent'],
  ['variation selector U+FE0F', 'Asystent\uFE0F'],
  ['Hangul filler U+3164', 'Asys\u3164tent'],
  ['tag character U+E0061', 'Asys\u{E0061}tent'],
];

test('V5 exportDocxForClient called directly refuses the assistant name and its invisible variants in both modes', async (t) => {
  const { opened, bytes } = await openPackage(t, '<w:p><w:ins w:id="1" w:author="Asystent"><w:r><w:t>Zmiana</w:t></w:r></w:ins></w:p>');
  for (const [label, name] of invisibleAssistantNames) {
    for (const mode of ['redline', 'clean'] as const) {
      await assert.rejects(
        () => exportDocxForClient(opened.model, { mode, lawyerAuthor: name, baseZipBytes: bytes, originalZipBytes: bytes }),
        /pod nazwą „Asystent”/,
        `${label} ${mode}`,
      );
    }
    await assert.rejects(() => remapAssistantAuthorInDocxZip(bytes, 'Asystent', name), /pod nazwą „Asystent”/, `${label} remap`);
  }
});

test('V5 an invisible variant of Asystent in an identity attribute is an assistant identity for the leak scan and both blocker lists', async (t) => {
  const invisible = 'Asys\u00ADtent';
  const body = `<w:p><w:ins w:id="1" w:author="${invisible}"><w:r><w:t>Cudza</w:t></w:r></w:ins></w:p>`;
  const { hub, opened, bytes } = await openPackage(t, body);
  const scan = await scanDocxZipForLeaks(bytes, ['Asystent'], bytes, 'Asystent');
  assert.equal(scan.passed, false, JSON.stringify(scan.leaks));
  assert.equal(opened.snapshot.clientExportBlockers?.length, 1);
  // R4 (EKS-08): the clean list now starts with the sentence the clean export itself refuses with (the foreign
  // change), and keeps the identity sentence of the package analysis after it.
  assert.equal(opened.snapshot.cleanExportBlockers?.length, 2);
  assert.match(opened.snapshot.cleanExportBlockers?.[0] ?? '', /otwarte zmiany innych autorów/);
  assert.match(opened.snapshot.cleanExportBlockers?.[1] ?? '', /tożsamość „Asystent”/);
  assert.equal(submitDisabled(opened.snapshot, 'redline'), true);
  assert.equal(submitDisabled(opened.snapshot, 'clean'), true);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'redline'), /tożsamość „Asystent”/);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /otwarte zmiany innych autorów/);
});

// ---- V8 (V2-1): an unpaired own move inside a property change never enables the .final.docx ----

test('V8 an unpaired own w:moveFrom or w:moveTo inside a property change keeps the .final.docx disabled because the clean export refuses it', async (t) => {
  const cases: Array<[string, string, Record<string, string>]> = [];
  for (const author of [lawyer, 'Asystent']) {
    for (const tag of ['w:moveFrom', 'w:moveTo'] as const) {
      const unpaired = `<${tag} w:id="12" w:author="${author}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>Przeniesione</w:t></w:r></${tag}>`;
      const pPrWrapped = `<w:p><w:pPr><w:pPrChange w:id="10" w:author="Asystent"><w:pPr><w:rPr>${unpaired}</w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Tekst</w:t></w:r></w:p>`;
      cases.push([`body pPrChange ${author} ${tag}`, pPrWrapped, {}]);
      cases.push([
        `body sectPrChange ${author} ${tag}`,
        `${paragraph}<w:sectPr><w:sectPrChange w:id="10" w:author="Asystent"><w:sectPr>${unpaired}</w:sectPr></w:sectPrChange></w:sectPr>`,
        {},
      ]);
      cases.push([`header pPrChange ${author} ${tag}`, paragraph, { 'word/header1.xml': `<w:hdr ${ns}>${pPrWrapped}</w:hdr>` }]);
      cases.push([`footnote pPrChange ${author} ${tag}`, paragraph, { 'word/footnotes.xml': `<w:footnotes ${ns}><w:footnote w:id="1">${pPrWrapped}</w:footnote></w:footnotes>` }]);
    }
  }
  const failures: string[] = [];
  for (const [label, body, extras] of cases) {
    const { hub, opened } = await openPackage(t, body, extras);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /Eksport czysty \(\.final\.docx\) jest zablokowany/, `${label}: clean export must fail`);
    if (!submitDisabled(opened.snapshot, 'clean')) failures.push(`${label}: the .final.docx button is enabled although the clean export refuses`);
  }
  assert.deepEqual(failures, []);
});

// ---- V9 (V5-1): the blocker lists and the leak scan look at the same parts with the same identity test ----

const xmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const customProperties = 'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"';

test('V9 an assistant identity attribute outside word/ that the export does not replace is on both blocker lists and the refusal names the part', async (t) => {
  const cases: Array<[string, Record<string, string>, RegExp]> = [
    ['invisible variant in customXml', { 'customXml/item1.xml': `${xmlHead}<root author="Asys&#173;tent"/>` }, /customXml\/item1\.xml/],
    ['encoded character in customXml', { 'customXml/item1.xml': `${xmlHead}<root w:initials="Asys&#116;ent" xmlns:w="urn:w"/>` }, /customXml\/item1\.xml/],
    ['invisible variant in docProps/custom.xml', { 'docProps/custom.xml': `${xmlHead}<Properties ${customProperties} author="Asys&#173;tent"/>` }, /docProps\/custom\.xml/],
    ['plain Asystent in a docProps/custom.xml attribute', { 'docProps/custom.xml': `${xmlHead}<Properties ${customProperties} author="Asystent"/>` }, /docProps\/custom\.xml/],
    ['case variant in customXml', { 'customXml/item1.xml': `${xmlHead}<root author="ASYSTENT"/>` }, /customXml\/item1\.xml/],
  ];
  const failures: string[] = [];
  for (const [label, extras, where] of cases) {
    const { hub, opened } = await openPackage(t, paragraph, extras);
    for (const mode of ['redline', 'clean'] as const) {
      const disabled = submitDisabled(opened.snapshot, mode);
      let error: string | undefined;
      try {
        await hub.exportForClient(opened.docId, mode);
      } catch (err) {
        error = (err as Error).message;
      }
      if (!error) failures.push(`${label} [${mode}]: export succeeded although the identity is not replaced`);
      if (!disabled) failures.push(`${label} [${mode}]: the button is enabled`);
      if (error && !where.test(error)) failures.push(`${label} [${mode}]: the message does not name the part: ${error}`);
      if (error && /w eksporcie: 0/.test(error)) failures.push(`${label} [${mode}]: the message reports a count of zero: ${error}`);
    }
  }
  assert.deepEqual(failures, []);
});

test('V9 a literal Asystent in a customXml attribute, with or without a trailing invisible character, is replaced by the export and blocks nothing', async (t) => {
  for (const value of ['Asystent', 'Asystent&#8203;']) {
    const { hub, opened } = await openPackage(t, paragraph, { 'customXml/item1.xml': `${xmlHead}<root userId="${value}"/>` });
    for (const mode of ['redline', 'clean'] as const) {
      assert.equal(submitDisabled(opened.snapshot, mode), false, `${value} ${mode}`);
      const out = await hub.exportForClient(opened.docId, mode);
      assert.equal(out.leakAudit.passed, true, `${value} ${mode}`);
      assert.doesNotMatch(await readPart(out.outputPath, 'customXml/item1.xml'), /Asystent/, `${value} ${mode}`);
    }
  }
});

test('V9 the leak refusal says what was found: an assistant identity attribute is named with its own count, never as a zero count of the visible string', () => {
  const identity = describeLeak(
    { file: 'customXml/item1.xml', pattern: 'Asystent', positionClass: 'author', exportCount: 0, originalCount: 0, addedOccurrences: 0, forbiddenOccurrences: 2 },
    'doc_1',
    [],
  );
  assert.match(identity, /^customXml\/item1\.xml — atrybut author, initials lub userId o wartości „Asystent”/);
  assert.match(identity, /liczba takich atrybutów w eksporcie: 2\.$/);
  assert.doesNotMatch(identity, /wystąpień w eksporcie: 0/);

  const text = describeLeak(
    { file: 'word/document.xml', pattern: 'Asystent', positionClass: 'text', exportCount: 1, originalCount: 0, addedOccurrences: 1, forbiddenOccurrences: 0 },
    'doc_1',
    [],
  );
  assert.equal(text, 'word/document.xml — ciąg „Asystent” w tekście, liczba wystąpień w eksporcie: 1, liczba wystąpień w otwartym oryginale: 0.');

  const both = describeLeak(
    { file: 'docProps/custom.xml', pattern: 'Asystent', positionClass: 'author', exportCount: 3, originalCount: 1, addedOccurrences: 2, forbiddenOccurrences: 1 },
    'doc_1',
    [],
  );
  assert.match(both, /liczba takich atrybutów w eksporcie: 1\. docProps\/custom\.xml — ciąg „Asystent” w danych autora zmiany.*liczba wystąpień w eksporcie: 3, liczba wystąpień w otwartym oryginale: 1\./);
});

// ---- V10 (V3-1): a missing author is not a person called "Nieznany" ----

test('V10 an authorless revision nested in an assistant property change is described as having no recorded author, not as the author "Nieznany"', async (t) => {
  const authorlessIns = '<w:ins w:id="12"/>';
  const authorlessDel = '<w:del w:id="13"><w:r><w:delText>X</w:delText></w:r></w:del>';
  const cases: Array<[string, string]> = [
    ['body pPrChange w:ins', `<w:p><w:pPr><w:pPrChange w:id="10" w:author="Asystent"><w:pPr><w:rPr>${authorlessIns}</w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>T</w:t></w:r></w:p>`],
    ['body pPrChange w:del', `<w:p><w:pPr><w:pPrChange w:id="10" w:author="Asystent"><w:pPr><w:rPr>${authorlessDel}</w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>T</w:t></w:r></w:p>`],
    ['body sectPrChange w:ins', `${paragraph}<w:sectPr><w:sectPrChange w:id="10" w:author="Asystent"><w:sectPr>${authorlessIns}</w:sectPr></w:sectPrChange></w:sectPr>`],
    ['body tblPrChange w:ins', `<w:tbl><w:tblPr><w:tblPrChange w:id="10" w:author="Asystent"><w:tblPr>${authorlessIns}</w:tblPr></w:tblPrChange></w:tblPr><w:tr><w:tc>${paragraph}</w:tc></w:tr></w:tbl>`],
  ];
  const bad: string[] = [];
  for (const [label, body] of cases) {
    const { opened } = await openPackage(t, body);
    const listed = opened.snapshot.trackedChanges.find((change) => change.author === 'Nieznany');
    assert.ok(listed, `${label}: the authorless change must be listed`);
    const message = listed.resolutionMessage ?? '';
    if (/autora Nieznany/.test(message)) bad.push(`${label}: ${message}`);
    if (!/zawiera zmianę bez zapisanego autora/.test(message)) bad.push(`${label}: the message does not say the author is missing: ${message}`);
  }
  assert.deepEqual(bad, []);
});

test('V10 a real author called Nieznany, and an authorless outer property change, keep their own wording', async (t) => {
  const named = `<w:p><w:pPr><w:pPrChange w:id="10" w:author="Asystent"><w:pPr><w:rPr><w:ins w:id="12" w:author="Nieznany"/></w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>T</w:t></w:r></w:p>`;
  const first = await openPackage(t, named);
  assert.match(first.opened.snapshot.trackedChanges.find((change) => change.author === 'Nieznany')?.resolutionMessage ?? '', /zawiera zmianę autora Nieznany \(wstawienie\)/);

  const authorlessOuter = `<w:p><w:pPr><w:pPrChange w:id="10"><w:pPr><w:rPr><w:ins w:id="12" w:author="${anna}"/></w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>T</w:t></w:r></w:p>`;
  const second = await openPackage(t, authorlessOuter);
  assert.match(second.opened.snapshot.trackedChanges.find((change) => change.author === anna)?.resolutionMessage ?? '', /zmiana formatowania bez zapisanego autora zawiera zmianę autora Anna Nowak/);

  const realOuter = `<w:p><w:pPr><w:pPrChange w:id="10" w:author="Nieznany"><w:pPr><w:rPr><w:ins w:id="12" w:author="${anna}"/></w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>T</w:t></w:r></w:p>`;
  const third = await openPackage(t, realOuter);
  assert.match(third.opened.snapshot.trackedChanges.find((change) => change.author === anna)?.resolutionMessage ?? '', /zmiana formatowania autora Nieznany zawiera zmianę autora Anna Nowak/);
});

// ---- V11 (V2-2): a revision inside a table-grid change offers no action that would fail ----

test('V11 a foreign revision inside a foreign w:tblGridChange offers no Przyjmij or Odrzuć and says why', async (t) => {
  const piotr = 'Piotr Zieliński';
  const insertion = `<w:ins w:id="12" w:author="${piotr}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>X</w:t></w:r></w:ins>`;
  const deletion = `<w:del w:id="12" w:author="${piotr}" w:date="2026-01-02T10:00:00Z"><w:r><w:delText>X</w:delText></w:r></w:del>`;
  const grid = (inner: string) =>
    `<w:tbl><w:tblGrid><w:gridCol w:w="100"/><w:tblGridChange w:id="10" w:author="${anna}"><w:tblGrid>${inner}</w:tblGrid></w:tblGridChange></w:tblGrid><w:tr><w:tc>${paragraph}</w:tc></w:tr></w:tbl>`;
  const cases: Array<[string, Record<string, string>]> = [
    ['header w:ins', { 'word/header1.xml': `<w:hdr ${ns}>${grid(insertion)}</w:hdr>` }],
    ['header w:del', { 'word/header1.xml': `<w:hdr ${ns}>${grid(deletion)}</w:hdr>` }],
    ['footnote w:ins', { 'word/footnotes.xml': `<w:footnotes ${ns}><w:footnote w:id="1">${grid(insertion)}</w:footnote></w:footnotes>` }],
  ];
  const failures: string[] = [];
  for (const [label, extras] of cases) {
    const { hub, opened } = await openPackage(t, paragraph, extras);
    const nested = opened.snapshot.trackedChanges.find((change) => change.author === piotr);
    assert.ok(nested, `${label}: the nested change must be listed`);
    for (const action of ['accept', 'reject'] as const) {
      if (!isChangeActionAvailable(nested, action)) continue;
      const res = await hub.resolveChange(opened.docId, nested.changeId, action);
      failures.push(`${label}: ${action} is offered and ${res.result.status === 'applied' ? 'applied' : `fails: ${res.result.reason}`}`);
    }
    if (!/zmiana siatki tabeli autora Anna Nowak zawiera zmianę autora Piotr Zieliński/.test(nested.resolutionMessage ?? '')) {
      failures.push(`${label}: the message does not name the grid change and its owner: ${nested.resolutionMessage}`);
    }
  }
  assert.deepEqual(failures, []);
});

const relsNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const contentTypesNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/content-types"';
const relationshipType = (name: string) => `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${name}`;

test('V12 the .final.docx button agrees with the clean export for identities in content the clean export removes', async (t) => {
  const invisible = 'Asys&#173;tent';
  const cases: Array<[string, Record<string, string>]> = [
    ['comments.xml.rels, literal author', {
      'word/_rels/comments.xml.rels': `<Relationships ${relsNs}><Relationship Id="rId1" Type="${relationshipType('hyperlink')}" Target="https://example.com" TargetMode="External" author="Asystent"/></Relationships>`,
    }],
    ['comments.xml.rels, invisible author', {
      'word/_rels/comments.xml.rels': `<Relationships ${relsNs}><Relationship Id="rId1" Type="${relationshipType('hyperlink')}" Target="https://example.com" TargetMode="External" author="${invisible}"/></Relationships>`,
    }],
    ['document.xml.rels, comments Relationship', {
      'word/_rels/document.xml.rels': `<Relationships ${relsNs}><Relationship Id="rId9" Type="${relationshipType('comments')}" Target="comments.xml" author="${invisible}"/></Relationships>`,
    }],
    ['[Content_Types].xml, comments Override', {
      '[Content_Types].xml': `<Types ${contentTypesNs}><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml" author="${invisible}"/></Types>`,
    }],
    ['customXml, own w:del with invisible initials', {
      'customXml/item1.xml': `<root ${ns}><w:del w:id="1" w:author="Asystent" w:initials="${invisible}"><w:r><w:delText>X</w:delText></w:r></w:del></root>`,
    }],
    ['customXml, comment range with invisible author', {
      'customXml/item1.xml': `<root ${ns}><w:commentRangeStart w:id="2" author="${invisible}"/></root>`,
    }],
    ['customXml, own w:ins with invisible initials', {
      'customXml/item1.xml': `<root ${ns}><w:ins w:id="3" w:author="Asystent" w:initials="${invisible}"><w:r><w:t>X</w:t></w:r></w:ins></root>`,
    }],
    ['customXml, identity inside a removed w:del', {
      'customXml/item1.xml': `<root ${ns}><w:del w:id="1" w:author="Asystent"><w:r w:userId="${invisible}"><w:delText>X</w:delText></w:r></w:del></root>`,
    }],
  ];
  const failures: string[] = [];
  for (const [label, extras] of cases) {
    const { hub, opened } = await openPackage(t, paragraph, extras);
    if (!submitDisabled(opened.snapshot, 'redline')) failures.push(`${label}: the redline button must stay disabled`);
    const cleanDisabled = submitDisabled(opened.snapshot, 'clean');
    let cleanError: string | undefined;
    try {
      const out = await hub.exportForClient(opened.docId, 'clean');
      if (!out.leakAudit.passed) cleanError = 'the leak audit did not pass';
    } catch (error) {
      cleanError = (error as Error).message;
    }
    if (cleanDisabled !== Boolean(cleanError)) {
      failures.push(`${label}: the .final.docx button is ${cleanDisabled ? 'disabled' : 'enabled'} but the clean export ${cleanError ? `fails: ${cleanError}` : 'succeeds'}`);
    }
  }
  assert.deepEqual(failures, []);
});

test('V12 an identity in package content the clean export keeps still blocks both exports', async (t) => {
  const invisible = 'Asys&#173;tent';
  const cases: Array<[string, Record<string, string>]> = [
    ['document.xml.rels, hyperlink Relationship', {
      'word/_rels/document.xml.rels': `<Relationships ${relsNs}><Relationship Id="rId9" Type="${relationshipType('hyperlink')}" Target="https://example.com" TargetMode="External" author="${invisible}"/></Relationships>`,
    }],
    ['[Content_Types].xml, document Override', {
      '[Content_Types].xml': `<Types ${contentTypesNs}><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" author="${invisible}"/></Types>`,
    }],
    ['customXml, kept element', {
      'customXml/item1.xml': `<root ${ns}><w:p w:userId="${invisible}"/></root>`,
    }],
    ['docProps/core.xml', {
      'docProps/core.xml': `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" author="${invisible}"/>`,
    }],
  ];
  const failures: string[] = [];
  for (const [label, extras] of cases) {
    const { hub, opened } = await openPackage(t, paragraph, extras);
    for (const mode of ['redline', 'clean'] as const) {
      if (!submitDisabled(opened.snapshot, mode)) failures.push(`${label}: the ${mode} button must be disabled`);
      await assert.rejects(() => hub.exportForClient(opened.docId, mode), /\S/, `${label}: the ${mode} export must fail`);
    }
  }
  assert.deepEqual(failures, []);
});
