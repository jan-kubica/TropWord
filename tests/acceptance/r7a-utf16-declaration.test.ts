/**
 * R7a-C2: a part that the product writes must declare the encoding its bytes are in. A word/document.xml stored in UTF-16
 * and without paragraph ids was given its ids (src/core/para-ids.ts) as a UTF-8 string under the old declaration
 * encoding="UTF-16": the saved file then held UTF-8 bytes that a strict XML parser reads as UTF-16 and rejects.
 * Synthetic data: a LibreOffice fixture (no w14:paraId) with its word/*.xml parts rewritten in UTF-16.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, loadParts, occurrenceOf, openCase, partText } from './helpers';
import { checkPackage, describeFindings } from '../helpers/ooxml-integrity';

async function inUtf16(bytes: Uint8Array): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(zip.files)) {
    if (!/^word\/[^/]+\.xml$/.test(name)) continue;
    const xml = (await zip.file(name)!.async('string')).replace(/^﻿/, '').replace(/(<\?xml[^>]*encoding=["'])UTF-8(["'])/i, '$1UTF-16$2');
    zip.file(name, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(xml, 'utf16le')]));
  }
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

const mismatches = async (bytes: Uint8Array, label: string): Promise<string> =>
  describeFindings((await checkPackage(bytes)).filter((finding) => finding.code === 'encoding-declaration-mismatch')) || `${label}: none`;

for (const engine of ENGINES) {
  test(`[${engine}] R7a-C2 a UTF-16 document part without paragraph ids: every part the product writes declares the encoding of its bytes`, async (t) => {
    const source = await inUtf16(fixtureBytes('umowa-lo'));
    assert.doesNotMatch(partText(await loadParts(source), 'word/document.xml'), /paraId/, 'precondition: the file has no paragraph ids');
    assert.equal(await mismatches(source, 'source'), 'source: none', 'precondition: the source is consistent');
    const c = await openCase(engine, 'umowa-lo', LAWYER, source);
    t.after(c.cleanup);
    const { anchors } = await inspect(c);
    const anchor = anchors.find((candidate) => /Strony/.test(candidate.visibleText))!;
    const answer = await call(c, 'propose_edit', {
      anchorId: anchor.anchorId, ...occurrenceOf(anchor.visibleText, anchor.visibleText.indexOf('Strony'), 6), newText: 'Umawiające się strony', reason: 'Zmiana testowa.',
    });
    assert.equal(answer.status, 'applied', answer.reason);
    await c.hub.saveWorkingCopy(c.docId);
    assert.equal(await mismatches(fs.readFileSync(c.workingPath), 'working copy'), 'working copy: none', 'working copy');
    for (const [label, mode] of [['klient', 'redline'], ['final', 'clean']] as const) {
      const exported = await c.hub.exportForClient(c.docId, mode, 'mec. Anna Nowak', mode === 'clean' ? { confirmFlaggedAcceptance: true } as never : undefined);
      assert.equal(await mismatches(fs.readFileSync(exported.outputPath), label), `${label}: none`, label);
    }
  });
}

// Audit of the other writers after a UTF-16 view: comment parts (and their threading parts) rewritten by comments of the
// lawyer and of the assistant, the working copy, and both exports.
for (const engine of ENGINES) {
  test(`[${engine}] R7a-C2 UTF-16 comment parts: comments of the lawyer and the assistant, working copy and exports declare the encoding of their bytes`, async (t) => {
    const zip = await JSZip.loadAsync(fs.readFileSync(path.join(import.meta.dirname, '..', 'fixtures', 'word', 'komentarz-poi.docx')));
    for (const name of Object.keys(zip.files)) {
      if (!/^word\/comments[^/]*\.xml$/.test(name)) continue;
      const xml = (await zip.file(name)!.async('string')).replace(/^﻿/, '').replace(/(<\?xml[^>]*encoding=["'])UTF-8(["'])/i, '$1UTF-16$2');
      zip.file(name, Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(xml, 'utf16le')]));
    }
    const source = Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
    assert.equal(await mismatches(source, 'source'), 'source: none');
    const c = await openCase(engine, 'komentarz-poi', LAWYER, source);
    t.after(c.cleanup);
    const lawyer = await c.hub.applyLawyerProposal('propose_comment', { docId: c.docId, anchorId: 'p_001', quote: 'this', body: 'Uwaga prawnika.', category: 'risk' }) as { status: string; reason?: string };
    assert.equal(lawyer.status, 'applied', lawyer.reason);
    const assistant = await call(c, 'propose_comment', { anchorId: 'p_001', quote: 'paragraph', body: 'Uwaga testowa.', category: 'question' });
    assert.equal(assistant.status, 'applied', assistant.reason);
    await c.hub.saveWorkingCopy(c.docId);
    assert.equal(await mismatches(fs.readFileSync(c.workingPath), 'working copy'), 'working copy: none', 'working copy');
    const exported = await c.hub.exportForClient(c.docId, 'redline', 'mec. Anna Nowak', { assistantComments: 'include' } as never);
    assert.equal(await mismatches(fs.readFileSync(exported.outputPath), 'klient'), 'klient: none', 'klient');
  });
}

// R7a-D1: a declaration without encoding, and a literal XML example (CDATA) in the text: no write of the product may touch the example.
for (const engine of ENGINES) {
  test(`[${engine}] R7a-D1 an XML example in the text of a paragraph survives an unrelated edit, the working copy and both exports`, async (t) => {
    const zip = await JSZip.loadAsync(fixtureBytes('umowa-lo'));
    const xml = await zip.file('word/document.xml')!.async('string');
    const example = '<![CDATA[<?xml version="1.0" encoding="ISO-8859-2"?>]]>';
    const prepared = xml
      .replace(/<\?xml[^>]*\?>/, '<?xml version="1.0"?>')
      .replace(/<w:body>/, `<w:body><w:p><w:r><w:t>${example}</w:t></w:r></w:p>`);
    assert.notEqual(prepared, xml);
    zip.file('word/document.xml', prepared);
    const source = Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
    assert.doesNotMatch(partText(await loadParts(source), 'word/document.xml'), /paraId/, 'precondition: no paragraph ids, so the product writes the part');
    const c = await openCase(engine, 'umowa-lo', LAWYER, source);
    t.after(c.cleanup);
    const { anchors } = await inspect(c);
    const anchor = anchors.find((candidate) => /Strony/.test(candidate.visibleText))!;
    const answer = await call(c, 'propose_edit', {
      anchorId: anchor.anchorId, ...occurrenceOf(anchor.visibleText, anchor.visibleText.indexOf('Strony'), 6), newText: 'Umawiające się strony', reason: 'Zmiana testowa.',
    });
    assert.equal(answer.status, 'applied', answer.reason);
    await c.hub.saveWorkingCopy(c.docId);
    const documentOf = async (file: string) => partText(await loadParts(fs.readFileSync(file)), 'word/document.xml');
    assert.match(await documentOf(c.workingPath), /encoding="ISO-8859-2"/, 'working copy: the example is intact');
    assert.doesNotMatch(await documentOf(c.workingPath), /encoding="UTF-8"\?>\]\]>/, 'working copy: the example was not rewritten');
    for (const [label, mode] of [['klient', 'redline'], ['final', 'clean']] as const) {
      const exported = await c.hub.exportForClient(c.docId, mode, 'mec. Anna Nowak', mode === 'clean' ? { confirmFlaggedAcceptance: true } as never : undefined);
      assert.match(await documentOf(exported.outputPath), /encoding="ISO-8859-2"/, `${label}: the example is intact`);
    }
  });
}
