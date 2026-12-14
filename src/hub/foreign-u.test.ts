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
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const lawyer = 'r.pr. Jan Kowalski';
const anna = 'Anna Nowak';
const paragraph = '<w:p><w:r><w:t>Postanowienie</w:t></w:r></w:p>';

async function openPackage(t: TestContext, body: string, extras: Record<string, string> = {}) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-foreign-u-'));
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

function exportButtonDisabled(snapshot: DocumentSnapshot, initialMode: ExportMode): boolean {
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

// ---- U1 (S3): a foreign revision nested in an assistant property change ----

const foreignInside = (name: string) =>
  name === 'w:del'
    ? `<w:del w:id="12" w:author="${anna}" w:date="2026-01-02T10:00:00Z" w:rsidDel="CCCC1111"><w:r><w:delText>Cudze</w:delText></w:r></w:del>`
    : `<${name} w:id="12" w:author="${anna}" w:date="2026-01-02T10:00:00Z" w:rsidR="CCCC1111"/>`;

function nestedCases(name: string): Array<[string, string, string]> {
  const foreign = foreignInside(name);
  return [
    ['pPrChange depth 2',
      `<w:p><w:pPr><w:pPrChange w:id="10" w:author="Asystent"><w:pPr><w:rPr>${foreign}</w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Klauzula</w:t></w:r></w:p>`, foreign],
    ['pPrChange depth 3',
      `<w:p><w:pPr><w:pPrChange w:id="10" w:author="Asystent"><w:pPr>` +
      `<w:pPrChange w:id="11" w:author="Asystent"><w:pPr><w:rPr>${foreign}</w:rPr></w:pPr></w:pPrChange>` +
      `</w:pPr></w:pPrChange></w:pPr><w:r><w:t>Klauzula</w:t></w:r></w:p>`, foreign],
    ['rPrChange depth 2',
      `<w:p><w:r><w:rPr><w:rPrChange w:id="10" w:author="Asystent"><w:rPr>${foreign}</w:rPr></w:rPrChange></w:rPr><w:t>Klauzula</w:t></w:r></w:p>`, foreign],
    ['rPrChange depth 3',
      `<w:p><w:r><w:rPr><w:rPrChange w:id="10" w:author="Asystent"><w:rPr>` +
      `<w:rPrChange w:id="11" w:author="Asystent"><w:rPr>${foreign}</w:rPr></w:rPrChange>` +
      `</w:rPr></w:rPrChange></w:rPr><w:t>Klauzula</w:t></w:r></w:p>`, foreign],
  ];
}

for (const name of ['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo']) {
  test(`U1 a foreign ${name} inside an assistant property change is listed before the clean export`, async (t) => {
    for (const [label, body, foreign] of nestedCases(name)) {
      const { dir, hub, opened } = await openPackage(t, body);
      const listed = opened.snapshot.trackedChanges.filter(({ author }) => author === anna);
      assert.ok(listed.length >= 1, `${label}: listed ${JSON.stringify(opened.snapshot.trackedChanges.map((c) => [c.changeId, c.author]))}`);
      assert.equal(exportButtonDisabled(opened.snapshot, 'clean'), true, label);
      if (name === 'w:ins' || name === 'w:del') {
        // A move is listed by the move pairing check, with its own wording.
        assert.equal(listed.length, 1, label);
        assert.match(listed[0].resolutionMessage ?? '', /^Eksport czysty \(\.final\.docx\) jest zablokowany\./, label);
        assert.match(listed[0].resolutionMessage ?? '', /zmiana formatowania Asystenta/, label);
      }
      await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), name === 'w:ins' || name === 'w:del' ? /zmiana formatowania Asystenta/ : /./, label);
      assert.equal(fs.existsSync(path.join(dir, 'Umowa.final.docx')), false, label);
      // The redline keeps the foreign element byte for byte, including its rsid and date.
      assert.equal(exportButtonDisabled(opened.snapshot, 'redline'), false, label);
      const out = await hub.exportForClient(opened.docId, 'redline');
      assert.ok((await readPart(out.outputPath, 'word/document.xml')).includes(foreign), label);
    }
  });
}

test('U1 the lawyer’s own insertion inside an assistant property change does not block the clean export', async (t) => {
  const own = `<w:ins w:id="12" w:author="${lawyer}"><w:r><w:t>Własne</w:t></w:r></w:ins>`;
  const body = `<w:p><w:r><w:rPr><w:rPrChange w:id="10" w:author="Asystent"><w:rPr>${own}</w:rPr></w:rPrChange></w:rPr><w:t>Klauzula</w:t></w:r></w:p>`;
  const { hub, opened } = await openPackage(t, body);
  assert.equal(exportButtonDisabled(opened.snapshot, 'clean'), false);
  await hub.exportForClient(opened.docId, 'clean');
});

test('U1 a foreign insertion inside an assistant property change in a header is listed before the clean export', async (t) => {
  const header = `<w:hdr ${ns}><w:p><w:pPr><w:pPrChange w:id="10" w:author="Asystent"><w:pPr><w:rPr>${foreignInside('w:ins')}</w:rPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Nagłówek</w:t></w:r></w:p></w:hdr>`;
  const { hub, opened } = await openPackage(t, paragraph, { 'word/header1.xml': header });
  assert.equal(exportButtonDisabled(opened.snapshot, 'clean'), true);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'));
});

// ---- U2 (S4): structural and repeated revision ids do not depend on byte offsets ----

const storyIds = (snapshot: DocumentSnapshot) =>
  snapshot.trackedChanges.map(({ changeId }) => changeId).filter((id) => /^part:/.test(id)).sort();

const structureTable =
  `<w:tbl><w:tblPr><w:tblPrChange w:id="1" w:author="${anna}"><w:tblPr/></w:tblPrChange></w:tblPr>` +
  `<w:tblGrid><w:gridCol w:w="100"/><w:tblGridChange w:id="2" w:author="${anna}"><w:tblGrid/></w:tblGridChange></w:tblGrid>` +
  `<w:tr><w:trPr><w:trPrChange w:id="3" w:author="${anna}"><w:trPr/></w:trPrChange></w:trPr>` +
  `<w:tc><w:tcPr><w:tcPrChange w:id="4" w:author="${anna}"><w:tcPr/></w:tcPrChange><w:cellIns w:id="5" w:author="${anna}" w:date="2026-01-02T10:00:00Z"/></w:tcPr>` +
  `<w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;

test('U2 structural change ids stay the same when unrelated text before them grows', async (t) => {
  const short = await openPackage(t, `<w:p><w:r><w:t>A</w:t></w:r></w:p>${structureTable}`);
  const long = await openPackage(t, `<w:p><w:r><w:t>${'Dłuższy akapit. '.repeat(20)}</w:t></w:r></w:p>${structureTable}`);
  const before = storyIds(short.opened.snapshot);
  assert.equal(before.length, 5, JSON.stringify(before));
  assert.deepEqual(storyIds(long.opened.snapshot), before);
});

test('U2 a table cell insertion keeps its change id after an edit of an earlier paragraph', async (t) => {
  const body = `<w:p><w:r><w:t>Akapit pierwszy.</w:t></w:r></w:p>${structureTable}`;
  const { hub, opened } = await openPackage(t, body);
  const before = storyIds(opened.snapshot);
  const edited = await hub.executeMcpTool('propose_edit', {
    docId: opened.docId, anchorId: 'p_001', oldText: 'pierwszy', newText: 'zmieniony znacznie dłuższy', reason: 'Korekta',
  }) as { status: string };
  assert.equal(edited.status, 'applied');
  const after = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as DocumentSnapshot;
  assert.deepEqual(storyIds(after), before);
});

test('U2 a numbering change id does not depend on the numbering definitions before it', async (t) => {
  const numbering = (before: string) =>
    `<w:numbering ${ns}>${before}<w:num w:numId="1"><w:lvlOverride w:ilvl="0"><w:numberingChange w:id="9" w:author="${anna}"/></w:lvlOverride></w:num></w:numbering>`;
  const short = await openPackage(t, paragraph, { 'word/numbering.xml': numbering('') });
  const long = await openPackage(t, paragraph, { 'word/numbering.xml': numbering('<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/></w:abstractNum>') });
  const before = storyIds(short.opened.snapshot);
  assert.equal(before.length, 1, JSON.stringify(before));
  assert.deepEqual(storyIds(long.opened.snapshot), before);
});

test('U2 repeated header revision ids and an unpaired content-control marker do not depend on offsets', async (t) => {
  const header = (before: string) =>
    `<w:hdr ${ns}><w:p>${before}` +
    `<w:ins w:id="5" w:author="${lawyer}"><w:r><w:t>Pierwsza </w:t></w:r></w:ins>` +
    `<w:ins w:id="5" w:author="${anna}"><w:r><w:t>Druga</w:t></w:r></w:ins>` +
    `<w:customXmlInsRangeStart w:id="7" w:author="${anna}"/></w:p></w:hdr>`;
  const short = await openPackage(t, paragraph, { 'word/header1.xml': header('') });
  const long = await openPackage(t, paragraph, { 'word/header1.xml': header('<w:r><w:t>Dłuższy wstęp nagłówka, który przesuwa pozostałe elementy.</w:t></w:r>') });
  const before = storyIds(short.opened.snapshot);
  assert.ok(before.length >= 3, JSON.stringify(before));
  assert.deepEqual(storyIds(long.opened.snapshot), before);
});

// ---- U3 (T5-over): identity on markup the clean export deletes anyway ----

async function cleanCase(t: TestContext, label: string, body: string, extras: Record<string, string> = {}) {
  const { hub, opened } = await openPackage(t, body, extras);
  assert.equal(opened.snapshot.clientExportBlockers?.length, 1, `${label}: redline list`);
  assert.deepEqual(opened.snapshot.cleanExportBlockers, [], `${label}: clean list`);
  assert.equal(exportButtonDisabled(opened.snapshot, 'clean'), false, label);
  assert.equal(exportButtonDisabled(opened.snapshot, 'redline'), true, label);
  const out = await hub.exportForClient(opened.docId, 'clean');
  const zip = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
  for (const name of Object.keys(zip.files)) {
    if (/\.xml$/.test(name)) assert.doesNotMatch(await zip.file(name)!.async('string'), /Asystent/, `${label}: ${name}`);
  }
}

test('U3 an assistant identity on markup that the clean export deletes does not block the .final.docx', async (t) => {
  const initials = `w:author="${lawyer}" w:initials="Asystent"`;
  await cleanCase(t, 'initials on the lawyer’s paragraph-property change',
    `<w:p><w:pPr><w:pPrChange w:id="1" ${initials}><w:pPr><w:jc w:val="both"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Postanowienie</w:t></w:r></w:p>`);
  await cleanCase(t, 'initials on the lawyer’s run-property change in a footnote', paragraph, {
    'word/footnotes.xml': `<w:footnotes ${ns}><w:footnote w:id="1"><w:p><w:pPr><w:rPrChange w:id="2" ${initials}><w:rPr><w:b/></w:rPr></w:rPrChange></w:pPr><w:r><w:t>Przypis</w:t></w:r></w:p></w:footnote></w:footnotes>`,
  });
  await cleanCase(t, 'initials on the lawyer’s move-from marker in the glossary', paragraph, {
    'word/glossary/document.xml': `<w:glossaryDocument ${ns}><w:docParts><w:docPart><w:docPartBody><w:p><w:moveFromRangeStart w:id="3" w:name="m" ${initials}/><w:r><w:t>Glosa</w:t></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`,
  });
  await cleanCase(t, 'assistant author on a comment range in the header', paragraph, {
    'word/header1.xml': `<w:hdr ${ns}><w:p><w:commentRangeStart w:id="4" w:author="Asystent"/><w:r><w:t>Nagłówek</w:t></w:r></w:p></w:hdr>`,
  });
  await cleanCase(t, 'assistant author on a comment reference run',
    `<w:p><w:r w:author="Asystent"><w:commentReference w:id="5"/></w:r><w:r><w:t>Postanowienie</w:t></w:r></w:p>`);
  await cleanCase(t, 'initials on the lawyer’s insertion, which the clean export unwraps',
    `<w:p><w:ins w:id="6" ${initials}><w:r><w:t>Dopisek</w:t></w:r></w:ins></w:p>`);
});

test('U3 an identity that survives the clean export still blocks it, even inside markup the export unwraps', async (t) => {
  const cases: Array<[string, string]> = [
    ['plain run inside the lawyer’s insertion',
      `<w:p><w:ins w:id="1" w:author="${lawyer}" w:initials="Asystent"><w:r w:author="Asystent"><w:t>Tekst</w:t></w:r></w:ins></w:p>`],
    ['paragraph that holds a comment reference run and other text',
      `<w:p w:author="Asystent"><w:r><w:commentReference w:id="5"/></w:r><w:r><w:t>Tekst</w:t></w:r></w:p>`],
    ['run with text next to a comment reference',
      `<w:p><w:r w:author="Asystent"><w:commentReference w:id="5"/><w:t>Tekst</w:t></w:r></w:p>`],
  ];
  for (const [label, body] of cases) {
    const { hub, opened } = await openPackage(t, body);
    assert.equal(opened.snapshot.cleanExportBlockers?.length, 1, label);
    assert.equal(exportButtonDisabled(opened.snapshot, 'clean'), true, label);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), label);
  }
});

// ---- U4 (S1b, S6): invisible characters in author names ----

function modalHtmlFor(snapshot: DocumentSnapshot, defaultAuthor: string): string {
  return renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor,
    openVerificationFlags: 0,
    trackedChanges: snapshot.trackedChanges,
    clientExportBlockers: snapshot.clientExportBlockers,
    cleanExportBlockers: snapshot.cleanExportBlockers,
    initialMode: 'redline',
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('nie wywołano')),
    onAcceptChange: () => Promise.resolve(),
    onRejectChange: () => Promise.resolve(),
    onAcceptAllByAuthor: () => Promise.resolve(),
    onRejectAllByAuthor: () => Promise.resolve(),
  }));
}

for (const [label, name] of [
  ['plain Asystent', 'Asystent'],
  ['lower case', 'asystent'],
  ['soft hyphen U+00AD', 'Asys­tent'],
  ['zero width space U+200B', 'Asystent​'],
  ['combining grapheme joiner U+034F', 'Asys͏tent'],
  ['variation selector U+FE0F', 'Asystent️'],
  ['tag character U+E0061', 'Asys\u{E0061}tent'],
] as const) {
  test(`U4 the export name ${label} is refused as the assistant's name, in the export and on the screen`, async (t) => {
    const { dir, hub, opened } = await openPackage(t, '<w:p><w:ins w:id="1" w:author="Asystent"><w:r><w:t>Zmiana</w:t></w:r></w:ins></w:p>');
    for (const mode of ['redline', 'clean'] as const) {
      await assert.rejects(() => hub.exportForClient(opened.docId, mode, name), /pod nazwą „Asystent”/, mode);
    }
    assert.equal(fs.existsSync(path.join(dir, 'Umowa.klient.docx')), false);
    assert.equal(fs.existsSync(path.join(dir, 'Umowa.final.docx')), false);
    const html = modalHtmlFor(opened.snapshot, name);
    assert.match(html, /pod nazwą „Asystent”/);
    assert.equal(submitButtonDisabledHtml(html), true);
    assert.equal(submitButtonDisabledHtml(modalHtmlFor(opened.snapshot, lawyer)), false);
  });
}

function submitButtonDisabledHtml(html: string): boolean {
  const button = html.match(/<button(?=\s)[^>]*\stype="submit"[^>]*>/)?.[0] ?? '';
  return /\sdisabled(?=[=\s>])/.test(button.replace(/"[^"]*"|'[^']*'/g, ''));
}

for (const [label, character] of [
  ['U+034F combining grapheme joiner', '͏'],
  ['U+FE0F variation selector', '️'],
  ['U+180E Mongolian vowel separator', '᠎'],
  ['U+115F Hangul choseong filler', 'ᅟ'],
  ['U+3164 Hangul filler', 'ㅤ'],
] as const) {
  test(`U4 an author name with ${label} still reserves that name and keeps the stored bytes`, async (t) => {
    const target = 'r.pr. Łukasz Król';
    const stored = `r.pr. Łuk${character}asz Król`;
    const foreign = `<w:ins w:id="14" w:author="${stored}"><w:r><w:t>Cudza</w:t></w:r></w:ins>`;
    const own = '<w:ins w:id="15" w:author="Asystent"><w:r><w:t>Moja</w:t></w:r></w:ins>';
    const { dir, hub, opened } = await openPackage(t, `<w:p>${foreign}${own}</w:p>`);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', target), /nazwiskiem innego autora/);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', stored), /nazwiskiem innego autora/);
    assert.equal(fs.existsSync(path.join(dir, 'Umowa.klient.docx')), false);
    const out = await hub.exportForClient(opened.docId, 'redline', 'Ewa Lis');
    assert.ok((await readPart(out.outputPath, 'word/document.xml')).includes(foreign));
  });
}

// ---- U5 (S1a): "Asystent" that is already in the original is not a LexDocx leak ----

test('U5 Asystent spellings already in the original package neither block nor change on either export', async (t) => {
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const originals: Record<string, string> = {
    'docProps/core.xml': `${head}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>asystent</dc:creator><cp:lastModifiedBy>ASYSTENT</cp:lastModifiedBy></cp:coreProperties>`,
    'docProps/app.xml': `${head}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Manager>&#65;systent</Manager></Properties>`,
    'customXml/item1.xml': `${head}<meta><author>&#65;systent</author></meta>`,
    'word/people.xml': `${head}<w15:people ${ns}><w15:person w15:author="${anna}"><w15:presenceInfo w15:providerId="AD" w15:userId="S::Asystent@local"/></w15:person></w15:people>`,
  };
  for (const [part, xml] of Object.entries(originals)) {
    for (const mode of ['redline', 'clean'] as const) {
      const { hub, opened } = await openPackage(t, paragraph, { [part]: xml });
      assert.deepEqual(opened.snapshot.clientExportBlockers ?? [], [], `${part} ${mode}`);
      assert.deepEqual(opened.snapshot.cleanExportBlockers ?? [], [], `${part} ${mode}`);
      const out = await hub.exportForClient(opened.docId, mode);
      assert.equal(out.leakAudit.passed, true, `${part} ${mode}: ${JSON.stringify(out.leakAudit.leaks)}`);
      assert.equal(await readPart(out.outputPath, part), xml, `${part} ${mode}: bytes of the user's own file stay unchanged`);
    }
  }
});

test('U5 an Asystent that LexDocx adds to a package that had none is still replaced on both exports', async (t) => {
  const people = `<w15:people ${ns}><w15:person w15:author="Asystent"><w15:presenceInfo w15:providerId="None" w15:userId="Asystent"/></w15:person></w15:people>`;
  const body = '<w:p><w:ins w:id="1" w:author="Asystent"><w:r><w:t>Zmiana</w:t></w:r></w:ins></w:p>';
  const { hub, opened } = await openPackage(t, body, { 'word/people.xml': people });
  for (const mode of ['redline', 'clean'] as const) {
    const out = await hub.exportForClient(opened.docId, mode);
    assert.equal(out.leakAudit.passed, true, mode);
    const zip = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
    for (const name of Object.keys(zip.files)) {
      if (/\.xml$/.test(name)) assert.doesNotMatch(await zip.file(name)!.async('string'), /Asystent/, `${mode}: ${name}`);
    }
  }
});
