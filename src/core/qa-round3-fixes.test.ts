/**
 * QA Round 3 regression tests (P0 + P1 + quick P2):
 * - P0 ReDoS: "dalej" + 60 000 spaces completes runLegalAudit in < 50 ms (was 16-17 s).
 * - P1 O(N^2) definitions: 3 000 unique definitions completes runLegalAudit in < 500 ms (was 10.8 s).
 * - P1 author validation: rejects U+202E, bidi isolates, newlines, >200 chars, and "Prawnik" on unconfigured first export.
 * - P1 pre-export "Prawnik" edits adopted as own alias after first export remembers real name (clean export unblocked).
 * - P1 ZIP bomb guard: rejects 150 MB uncompressed XML inside a tiny ZIP before inflating into memory.
 * - P2: Alfa Sp. z o.o. masked before sentence split; Kodeksu cywilnego doesn't swallow "strony"; bidi rejected in reason/legalBasis;
 *   NewDocumentModal bidi message; TopBar offline indicator when wsConnected=false.
 */
import { windowEdit } from '../../tests/acceptance/window-sim';
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { detectLegalCitations, runLegalAudit } from './legal-audit';
import { buildSampleItContractModel } from './sample-contracts';
import { validateLawyerAuthorName, validateProposeEdit } from './anchor-validator';
import { assertSafeDocxZipSize } from '../hub/docx-validation';
import { LexDocxHubService } from '../hub/hub-service';
import { validateNewDocumentFileName } from '../components/NewDocumentModal';
import { TopBar } from '../components/TopBar';
import type { DocumentModel, ParagraphBlock, TextSegment } from './types';

function modelFromTexts(texts: string[]): DocumentModel {
  const model = buildSampleItContractModel();
  model.comments = [];
  model.blocks = texts.map(
    (text, i) =>
      ({
        kind: 'paragraph',
        anchorId: `p_${String(i + 1).padStart(3, '0')}`,
        style: 'Normal',
        segments: [{ id: `s_${i}`, type: 'text', text } as TextSegment],
      }) as ParagraphBlock,
  );
  return model;
}

test('QA R3 P0: ReDoS "dalej" + 60 000 spaces runs full audit in < 50 ms', () => {
  const model = modelFromTexts([`Umowa dalej${' '.repeat(60_000)}x`, `dalej jako${' '.repeat(30_000)}y`]);
  runLegalAudit(model); // JIT warm-up
  const t0 = performance.now();
  runLegalAudit(model);
  const elapsed = performance.now() - t0;
  assert.ok(elapsed < 50, `dalej + 60k spaces took ${elapsed.toFixed(1)} ms`);
});

test('QA R3 P1: 3 000 unique definitions audit stays linear (< 500 ms)', () => {
  const letters = (n: number) => {
    const a = String.fromCharCode(97 + Math.floor(n / 676) % 26);
    const b = String.fromCharCode(97 + Math.floor(n / 26) % 26);
    const c = String.fromCharCode(97 + (n % 26));
    return `${a}${b}${c}`;
  };
  const texts = Array.from({ length: 3000 }, (_, i) => `„Termin${letters(i)}” oznacza pojęcie numer ${i}.`);
  const model = modelFromTexts(texts);
  const t0 = performance.now();
  const report = runLegalAudit(model, ['definitions']);
  const elapsed = performance.now() - t0;
  assert.ok(elapsed < 500, `3000 definitions took ${elapsed.toFixed(1)} ms`);
  assert.ok(report.summary.definitions > 2000, `expected >2000 unused definitions, got ${report.summary.definitions}`);
});

test('QA R3 P2: "Alfa Sp. z o.o." masked before sentence split and "art. 471 Kodeksu cywilnego strony" does not swallow "strony"', () => {
  const model = modelFromTexts([
    '§ 1. Strony',
    'Umowa zawarta pomiędzy Alfa Sp. z o.o. a Beta S.A. zgodnie z art. 471 Kodeksu cywilnego strony ustalają warunki.',
  ]);
  const defTitles = runLegalAudit(model, ['definitions']).findings.map((f) => f.title).join('|');
  assert.ok(!defTitles.includes('Alfa'), defTitles);
  assert.ok(!defTitles.includes('Beta'), defTitles);

  const cites = detectLegalCitations('zgodnie z art. 471 Kodeksu cywilnego strony ustalają i art. 10 Kodeksu postępowania cywilnego oraz.');
  assert.ok(cites.includes('art. 471 Kodeksu cywilnego'), cites.join('|'));
  assert.ok(!cites.some((c) => c.includes('strony')), cites.join('|'));
  assert.ok(cites.includes('art. 10 Kodeksu postępowania cywilnego'), cites.join('|'));
});

test('QA R3 P1 / P2: author validation blocks bidi, newline, >200 chars, "Prawnik" on unconfigured export; bidi blocked in reason/legalBasis', async (t: TestContext) => {
  for (const bad of ['adw. Maria\u202ENowak', 'adw. \u2066Test\u2069', 'Jan\nKowalski', 'A'.repeat(201)]) {
    assert.ok(validateLawyerAuthorName(bad) !== null, `should reject ${JSON.stringify(bad.slice(0, 30))}`);
  }
  assert.equal(validateLawyerAuthorName('adw. Maria Nowak'), null);

  const model = modelFromTexts(['Kwota wynosi 1000 zł.']);
  const badReason = validateProposeEdit(model, {
    docId: model.docId, anchorId: 'p_001', oldText: '1000 zł', newText: '2000 zł', reason: 'Powód \u202Eukryty',
  });
  assert.equal(badReason.ok, false);
  const badBasis = validateProposeEdit(model, {
    docId: model.docId, anchorId: 'p_001', oldText: '1000 zł', newText: '2000 zł', reason: 'OK', legalBasis: ['art. 1 \u202E k.c.'],
  });
  assert.equal(badBasis.ok, false);

  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r3-author-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, '');
  t.after(() => hub.close());
  const fixture = path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx');
  fs.copyFileSync(fixture, path.join(dir, 'umowa.docx'));
  const opened = await hub.openDocument('umowa.docx', 'review');

  await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', 'Prawnik'), /prawdziwe imię i nazwisko/i);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', 'adw. \u202EAnna'), /kierunkiem tekstu|Trojan-Source/i);
  await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', 'adw. Anna\nNowak'), /nowej linii/i);

  // NewDocumentModal bidi message specifically mentions bidi instead of "< > : \" | ? *"
  const bidiNameErr = validateNewDocumentFileName('umowa\u202Etest.docx');
  assert.match(bidiNameErr ?? '', /bidi|kierunkiem tekstu/i);
});

test('QA R3 P1: pre-export "Prawnik" edits stay recognized as own after first export remembers real name (clean export unblocked)', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r3-prawnik-alias-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, '');
  t.after(() => hub.close());
  const fixture = path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx');
  fs.copyFileSync(fixture, path.join(dir, 'umowa.docx'));
  const opened = await hub.openDocument('umowa.docx', 'review');

  // Edit in the window while unconfigured -> authored as "Prawnik"
  const plainAnchor = opened.snapshot.anchors.find((a) => a.visibleText.includes('Termin płatności'))!.anchorId;
  const working = await hub.getWorkingCopy(opened.docId);
  const windowBytes = await windowEdit(working.bytes, plainAnchor, 'Termin', 'Okres', 'Prawnik');
  const saved = await hub.editorSave(opened.docId, working.docRevision, windowBytes);
  assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
  const listed = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { trackedChanges: Array<{ author: string }> };
  assert.ok(listed.trackedChanges.some((c) => c.author === 'Prawnik'));

  // First export enters real lawyer name -> remembers it and adopts "Prawnik" as own alias for this doc
  const redline = await hub.exportForClient(opened.docId, 'redline', 'r.pr. Anna Testowa');
  assert.equal(redline.outputFileName, 'umowa.klient.docx');

  // Clean export MUST NOT be blocked by the pre-export "Prawnik" edit!
  const clean = await hub.exportForClient(opened.docId, 'clean', 'r.pr. Anna Testowa');
  assert.equal(clean.outputFileName, 'umowa.final.docx');
  const exportInfo = await hub.getExportInfo(opened.docId);
  const blockers = exportInfo.cleanExportBlockers ?? [];
  assert.equal(blockers.length, 0, blockers.join(' | '));
});

test('QA R3 P1: ZIP bomb (>25 MB uncompressed XML inside small ZIP) is rejected fast before allocating huge strings', async () => {
  const zip = new JSZip();
  zip.file('word/document.xml', '<w:document/>');
  zip.file('customXml/item99.xml', `<x>${' '.repeat(30 * 1024 * 1024)}</x>`);
  const bomb = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 9 } });
  assert.ok(bomb.byteLength < 200_000, `compressed bomb should be tiny, got ${bomb.byteLength}`);
  const t0 = performance.now();
  await assert.rejects(() => assertSafeDocxZipSize(bomb), /przekracza dozwolony rozmiar po rozpakowaniu/i);
  assert.ok(performance.now() - t0 < 500, 'rejection must be fast');
});

test('QA R3 P2: TopBar shows disconnected status instead of calm "Zapisano" when wsConnected is false', () => {
  const noop = () => undefined;
  const html = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'umowa.docx',
    mode: 'review',
    wsConnected: false,
    folioSync: { status: 'saved', holding: false, installing: false, switching: false },
    isSaving: false,
    sidebarOpen: false,
    onOpenDocPicker: noop,
    onChangeMode: noop,
    onOpenMcpModal: noop,
    onSaveWorkingCopy: noop,
    onOpenExportModal: noop,
    onToggleSidebar: noop,
  }));
  assert.ok(html.includes('Brak połączenia z Hubem'), html);
  assert.ok(!html.includes('Poprawki zapisane w Hubie'));
});
