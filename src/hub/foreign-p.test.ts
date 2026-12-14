import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { ExportClientModal } from '../components/ExportClientModal';
import { foreignInvariantSentence } from '../core/foreign-invariant';
import type { TrackedChangeSummary } from '../core/types';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"';
const lawyer = 'r.pr. Jan Kowalski';
const anna = 'Anna Nowak';

async function openPackage(body: string, extras: Record<string, string> = {}, defaultAuthor = lawyer) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-p-'));
  const fileName = 'Umowa.docx';
  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body>${body}</w:body></w:document>`);
  for (const [name, xml] of Object.entries(extras)) zip.file(name, xml);
  fs.writeFileSync(path.join(dir, fileName), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, defaultAuthor);
  const opened = await hub.openDocument(fileName);
  const working = path.join(dir, 'Umowa.asystent.docx');
  const readCurrent = () => fs.readFileSync(fs.existsSync(working) ? working : path.join(dir, fileName));
  const partOf = async (bytes: Buffer, name: string) => (await JSZip.loadAsync(bytes)).file(name)?.async('string') ?? '';
  return {
    dir,
    hub,
    opened,
    readCurrent,
    partOf,
    close: () => fs.rmSync(dir, { recursive: true, force: true }),
  };
}

function modalHtml(trackedChanges: TrackedChangeSummary[], defaultAuthor = lawyer): string {
  return renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor,
    openVerificationFlags: 0,
    trackedChanges,
    initialMode: 'clean',
    onClose: () => undefined,
    onExport: () => Promise.reject(new Error('eksport nie powinien ruszyć')),
    onAcceptChange: () => Promise.resolve(),
    onRejectChange: () => Promise.resolve(),
    onAcceptAllByAuthor: () => Promise.resolve(),
    onRejectAllByAuthor: () => Promise.resolve(),
  }));
}

function finalButtonDisabled(html: string): boolean {
  const tag = html.match(/<button\b(?=[^>]*\btype="submit")[^>]*>/)?.[0] ?? '';
  const bare = tag.replace(/"[^"]*"/g, '').replace(/'[^']*'/g, '');
  return /\sdisabled(?:\s*=|\s|>|\/|$)/.test(bare);
}

test('P1 an open foreign table-exception change is listed and does not ship in the clean file', async () => {
  const body =
    `<w:tbl><w:tr><w:tblPrEx><w:tblPrExChange w:id="68" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:tblPrEx/></w:tblPrExChange></w:tblPrEx>` +
    `<w:tc><w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  const doc = await openPackage(body);
  try {
    const listed = doc.opened.snapshot.trackedChanges.filter((change) => change.resolutionMessage?.includes('wyjątków właściwości tabeli'));
    assert.equal(listed.length, 1);
    assert.match(listed[0]?.resolutionMessage ?? '', /blokuje plik \.final\.docx/);
    assert.doesNotMatch(listed[0]?.resolutionMessage ?? '', /w:[A-Za-z]/);
    assert.equal(finalButtonDisabled(modalHtml(doc.opened.snapshot.trackedChanges)), true);
    await assert.rejects(() => doc.hub.exportForClient(doc.opened.docId, 'clean'), /blokuje plik \.final\.docx|Eksport czysty \(\.final\.docx\) jest zablokowany/);
    assert.equal(fs.existsSync(path.join(doc.dir, 'Umowa.final.docx')), false);
  } finally {
    doc.close();
  }
});

test('P2 a revision with no author is explained up front and an empty author is not a blank name', async () => {
  const missing = `<w:p><w:ins w:id="28"><w:r><w:t>BezAutora</w:t></w:r></w:ins></w:p>`;
  const empty = `<w:p><w:ins w:id="33" w:author=""><w:r><w:t>PustyAutor</w:t></w:r></w:ins></w:p>`;
  for (const body of [missing, empty]) {
    const doc = await openPackage(body);
    try {
      const change = doc.opened.snapshot.trackedChanges[0];
      assert.match(change?.resolutionMessage ?? '', /nie ma zapisanego autora/);
      assert.match(change?.resolutionMessage ?? '', /blokuje plik \.final\.docx/);
      assert.match(change?.resolutionMessage ?? '', /Wordzie/);
      const html = modalHtml(doc.opened.snapshot.trackedChanges);
      assert.equal(html.includes('>Przyjmij<'), false);
      assert.equal(html.includes('>Odrzuć<'), false);
      assert.equal(html.includes('Przyjmij zmiany autora'), false);
      assert.equal(finalButtonDisabled(html), true);
    } finally {
      doc.close();
    }
  }

  assert.match(foreignInvariantSentence('', 'p_001'), /autor nieznany/);
  assert.doesNotMatch(foreignInvariantSentence('', 'p_001'), /\(\)/);

  const doc = await openPackage(empty);
  try {
    const result = await doc.hub.resolveChange(doc.opened.docId, 'chg_33', 'accept');
    assert.equal(result.result.status, 'rejected');
    assert.doesNotMatch(result.decisionMessage, /\(\)/);
    assert.match(await doc.partOf(doc.readCurrent(), 'word/document.xml'), /PustyAutor/);
  } finally {
    doc.close();
  }
});

test('P4 a case or spacing variant of the lawyer that belongs to another author is refused', async () => {
  const variant = 'R.PR. JAN KOWALSKI';
  const body =
    `<w:p><w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z"><w:r><w:t>Moje </w:t></w:r></w:ins>` +
    `<w:ins w:id="2" w:author="${variant}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>CudzeWielkie</w:t></w:r></w:ins></w:p>`;
  const doc = await openPackage(body);
  try {
    for (const name of [variant, 'r.pr.  Jan Kowalski']) {
      await assert.rejects(() => doc.hub.exportForClient(doc.opened.docId, 'redline', name), /nazwisk/, name);
      assert.equal(fs.existsSync(path.join(doc.dir, 'Umowa.klient.docx')), false, name);
    }
    const out = await doc.hub.exportForClient(doc.opened.docId, 'redline', lawyer);
    const xml = await doc.partOf(fs.readFileSync(out.outputPath), 'word/document.xml');
    assert.equal((xml.match(/w:author="R\.PR\. JAN KOWALSKI"/g) ?? []).length, 1);
    assert.match(xml, /w:author="r\.pr\. Jan Kowalski"/);
  } finally {
    doc.close();
  }
});

test('P5 a foreign format change and a revision outside the main story are listed before the clean export', async () => {
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${ns}><w:style w:type="paragraph" w:styleId="Normal"><w:rPr><w:rPrChange w:id="5" w:author="${anna}"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr></w:style></w:styles>`;
  const glossary = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:glossaryDocument ${ns}><w:docParts><w:docPart><w:docPartBody><w:p><w:ins w:id="6" w:author="${anna}"><w:r><w:t>Glos</w:t></w:r></w:ins></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`;
  const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${ns}><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:pPr><w:rPr><w:rPrChange w:id="88" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr></w:pPr></w:lvl></w:abstractNum></w:numbering>`;
  const plain = '<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>';
  const cases: Array<[string, string, Record<string, string>]> = [
    ['format', `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="50" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Klauzula</w:t></w:r></w:p>`, {}],
    ['authorless format', '<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="50"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Klauzula</w:t></w:r></w:p>', {}],
    ['paragraph', `<w:p><w:pPr><w:pPrChange w:id="51" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Klauzula</w:t></w:r></w:p>`, {}],
    ['section', `<w:p><w:r><w:t>Klauzula</w:t></w:r></w:p><w:sectPr><w:sectPrChange w:id="52" w:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:sectPr/></w:sectPrChange></w:sectPr>`, {}],
    ['styles', plain, { 'word/styles.xml': styles }],
    ['glossary', plain, { 'word/glossary/document.xml': glossary }],
    ['numbering', plain, { 'word/numbering.xml': numbering }],
  ];
  for (const [label, body, extras] of cases) {
    const doc = await openPackage(body, extras);
    try {
      const listed = doc.opened.snapshot.trackedChanges.filter((change) => change.resolutionMessage);
      assert.ok(listed.length >= 1, label);
      assert.match(listed[0]?.resolutionMessage ?? '', /Wordzie/, label);
      assert.doesNotMatch(listed[0]?.resolutionMessage ?? '', /w:[A-Za-z]/, label);
      const html = modalHtml(doc.opened.snapshot.trackedChanges);
      assert.equal(finalButtonDisabled(html), true, label);
      assert.equal(html.includes('>Przyjmij<'), false, label);
      assert.equal(html.includes('>Odrzuć<'), false, label);
    } finally {
      doc.close();
    }
  }

  const own = `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="90" w:author="${lawyer}" w:date="2026-01-02T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>Moja</w:t></w:r></w:p>`;
  const lawyerDoc = await openPackage(own);
  try {
    assert.equal(finalButtonDisabled(modalHtml(lawyerDoc.opened.snapshot.trackedChanges)), false);
    await lawyerDoc.hub.exportForClient(lawyerDoc.opened.docId, 'clean');
  } finally {
    lawyerDoc.close();
  }
});

test('P7 a namespaced revision author is the real author', async () => {
  const inserted = `<w:p><w:ins w:id="10" w15:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>WstawkaW15</w:t></w:r></w:ins></w:p>`;
  const doc = await openPackage(inserted);
  try {
    assert.equal(doc.opened.snapshot.trackedChanges[0]?.author, anna);
    const accepted = await doc.hub.resolveChange(doc.opened.docId, 'chg_10', 'accept');
    assert.equal(accepted.result.status, 'applied', accepted.result.reason);
  } finally {
    doc.close();
  }

  const moved = `<w:p><w:moveFrom w:id="11" w16cex:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>Przeniesienie</w:t></w:r></w:moveFrom></w:p>`;
  const move = await openPackage(moved);
  try {
    const paragraph = move.opened.model.blocks[0];
    assert.equal(paragraph?.kind === 'paragraph' ? paragraph.segments.find((segment) => segment.moveRevision)?.author : undefined, anna);
    assert.equal(move.opened.snapshot.trackedChanges.find((change) => change.author === anna)?.author, anna);
  } finally {
    move.close();
  }

  const header = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${ns}><w:p><w:ins w:id="12" w15:author="${anna}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>Naglowek</w:t></w:r></w:ins></w:p></w:hdr>`;
  const hdr = await openPackage('<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>', { 'word/header1.xml': header });
  try {
    assert.equal(hdr.opened.snapshot.trackedChanges.find((change) => change.partName === 'word/header1.xml')?.author, anna);
  } finally {
    hdr.close();
  }

  const control =
    `<w:customXmlInsRangeStart w:id="13" w15:author="${anna}" w:date="2026-01-02T10:00:00Z"/>` +
    '<w:sdt><w:sdtContent><w:p><w:r><w:t>Kontrolka</w:t></w:r></w:p></w:sdtContent></w:sdt>' +
    '<w:customXmlInsRangeEnd w:id="13"/>';
  const marked = await openPackage(control);
  try {
    const change = marked.opened.snapshot.trackedChanges.find((item) => item.changeId.includes('customXmlIns'));
    assert.equal(change?.author, anna);
  } finally {
    marked.close();
  }
});

test('P8 canonically equivalent letters and typographic spaces do not bypass the export author check', async (t) => {
  const composed = 'r.pr. Łukasz Król';
  const variants = [
    ['decomposed ó', 'r.pr. Łukasz Kro\u0301l'],
    ['non-breaking space', 'r.pr.\u00A0Łukasz Król'],
    ['narrow non-breaking space', 'r.pr.\u202FŁukasz Król'],
    ['thin space with an ASCII space', 'r.pr.\u2009 Łukasz Król'],
  ] as const;
  for (const [label, author] of variants) {
    await t.test(label, async () => {
      const body = `<w:p><w:ins w:id="14" w:author="${author}"><w:r><w:t>Cudza zmiana</w:t></w:r></w:ins></w:p>`;
      const doc = await openPackage(body);
      try {
        await assert.rejects(() => doc.hub.exportForClient(doc.opened.docId, 'redline', composed), /nazwiskiem innego autora/);
        assert.equal(fs.existsSync(path.join(doc.dir, 'Umowa.klient.docx')), false);
      } finally {
        doc.close();
      }
    });
  }
});

test('P8 app and custom metadata remap ASCII-padded authors and preserve non-breaking spaces byte for byte', async (t) => {
  const nonBreakingValue = '\u00A0Asystent\u00A0';
  const asciiPaddedValue = ' \tAsystent \n';
  const app = `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company>${nonBreakingValue}</Company><Manager>${asciiPaddedValue}</Manager></Properties>`;
  const custom = `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">` +
    `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Firma"><vt:lpwstr>${nonBreakingValue}</vt:lpwstr></property>` +
    `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Redaktor"><vt:lpwstr>${asciiPaddedValue}</vt:lpwstr></property></Properties>`;
  const extras = { 'docProps/app.xml': app, 'docProps/custom.xml': custom };
  const doc = await openPackage('<w:p><w:r><w:t>Tekst</w:t></w:r></w:p>', extras);
  try {
    const result = await doc.hub.exportForClient(doc.opened.docId, 'redline');
    const exported = await JSZip.loadAsync(fs.readFileSync(result.outputPath));
    for (const [name, xml] of Object.entries(extras)) {
      await t.test(name, async () => {
        const expected = xml.replace(asciiPaddedValue, ` \t${lawyer} \n`);
        assert.deepEqual(await exported.file(name)?.async('nodebuffer'), Buffer.from(expected));
      });
    }
  } finally {
    doc.close();
  }
});
