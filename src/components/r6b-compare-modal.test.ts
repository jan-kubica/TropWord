import assert from 'node:assert/strict';
import test from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { WorkspaceFileSummary } from '../core/types';
import { TopBar } from './TopBar';
import { CompareVersionsModal, type CompareVersionsModalProps } from './CompareVersionsModal';

const sampleFiles: WorkspaceFileSummary[] = [
  { fileName: 'umowa-v1.docx', relativePath: 'umowa-v1.docx', sizeBytes: 10240, hasWorkingCopy: false, modifiedAt: '2026-12-07T10:00:00Z' },
  { fileName: 'umowa-v2.docx', relativePath: 'umowa-v2.docx', sizeBytes: 11264, hasWorkingCopy: true, modifiedAt: '2026-12-07T11:00:00Z' },
];

function renderModal(overrides: Partial<CompareVersionsModalProps> = {}): string {
  const base: CompareVersionsModalProps = {
    files: sampleFiles,
    left: 'umowa-v1.docx',
    right: 'umowa-v2.docx',
    leftPolicy: null,
    rightPolicy: null,
    overwrite: false,
    isComparing: false,
    result: null,
    error: null,
    onChangeLeft: () => undefined,
    onChangeRight: () => undefined,
    onChangeLeftPolicy: () => undefined,
    onChangeRightPolicy: () => undefined,
    onChangeOverwrite: () => undefined,
    onSubmit: () => undefined,
    onClose: () => undefined,
    ...overrides,
  };
  return renderToStaticMarkup(createElement(CompareVersionsModal, base));
}

test('R6b-UI1 TopBar shows „Porównaj wersje” button and switches label to „Porównywanie…” while running', () => {
  const noop = () => undefined;
  const idle = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'Umowa.docx',
    mode: 'review',
    wsConnected: true,
    isSaving: false,
    sidebarOpen: true,
    onOpenDocPicker: noop,
    onChangeMode: noop,
    onOpenMcpModal: noop,
    onSaveWorkingCopy: noop,
    onOpenExportModal: noop,
    onOpenCompareModal: noop,
    isComparing: false,
    onToggleSidebar: noop,
  }));
  assert.match(idle, /aria-label="Porównaj wersje"/);
  assert.match(idle, />Porównaj</);

  const running = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'Umowa.docx',
    mode: 'review',
    wsConnected: true,
    isSaving: false,
    sidebarOpen: true,
    onOpenDocPicker: noop,
    onChangeMode: noop,
    onOpenMcpModal: noop,
    onSaveWorkingCopy: noop,
    onOpenExportModal: noop,
    onOpenCompareModal: noop,
    isComparing: true,
    onToggleSidebar: noop,
  }));
  assert.match(running, />Porównywanie…</);
});

test('R6b-UI2 CompareVersionsModal shows file pickers, output filename preview, and message when fewer than 2 files exist', () => {
  const html = renderModal();
  assert.match(html, /Porównaj wersje/);
  assert.match(html, /Wersja A \(starsza\)/);
  assert.match(html, /Wersja B \(nowsza\)/);
  assert.match(html, /umowa-v1\.docx/);
  assert.match(html, /umowa-v2\.docx/);
  assert.match(html, /Plik wynikowy:.*umowa-v2\.redline\.docx/);

  const tooFew = renderModal({ files: [sampleFiles[0]], left: 'umowa-v1.docx', right: '' });
  assert.match(tooFew, /W katalogu roboczym potrzebne są co najmniej dwa oryginalne pliki \.docx do porównania\./);
});

test('R6b-UI3 open_changes_refused shows exact core sentence and three Polish choices only for sides with open changes', () => {
  const coreSentence =
    'Wersja A ma 3 otwarte zmiany (Jan Kowalski). Wybierz: przyjąć je, odrzucić je albo zachować.';
  const html = renderModal({
    result: {
      ok: false,
      code: 'open_changes_refused',
      reason: coreSentence,
      leftOpenChanges: [
        { part: 'word/document.xml', kind: 'w:ins', id: '1', author: 'Jan Kowalski', date: null, text: 'a' },
      ],
      rightOpenChanges: [],
    },
  });
  assert.ok(html.includes(coreSentence), 'must display core refusal sentence unchanged');
  assert.match(html, /Wersja A \(umowa-v1\.docx\) — otwarte zmiany:/);
  assert.doesNotMatch(html, /Wersja B \(umowa-v2\.docx\) — otwarte zmiany:/);
  assert.match(html, /przyjmij je/);
  assert.match(html, /odrzuć je/);
  assert.match(html, /zachowaj je jako zmiany/);
});

test('R6b-UI4 output_exists shows refusal sentence and explicit overwrite checkbox; other refusals show sentence verbatim', () => {
  const existsSentence =
    'Plik „umowa-v2.redline.docx” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowe porównanie.';
  const existsHtml = renderModal({
    result: {
      ok: false,
      code: 'output_exists',
      outputFileName: 'umowa-v2.redline.docx',
      reason: existsSentence,
    },
  });
  assert.ok(existsHtml.includes(existsSentence));
  assert.match(existsHtml, /Nadpisz istniejący plik umowa-v2\.redline\.docx/);

  const otherSentence = 'Wersja A i Wersja B wskazują ten sam plik („umowa-v1.docx”). Wybierz dwie różne wersje dokumentu.';
  const otherHtml = renderModal({
    result: {
      ok: false,
      code: 'same_file',
      reason: otherSentence,
    },
  });
  assert.ok(otherHtml.includes(otherSentence));
});

test('R6b-UI5 running state shows progress sentence and keeps Close button enabled; success shows report sentences and download link', () => {
  const runningHtml = renderModal({ isComparing: true });
  assert.match(runningHtml, /Trwa porównywanie wersji… Możesz zamknąć to okno i dalej pracować z dokumentem\./);
  assert.match(runningHtml, /Porównywanie…/);
  // Close button is NOT disabled while comparing
  const closeBtn = runningHtml.match(/<button[^>]*aria-label="Zamknij okno porównania"[^>]*>/)?.[0] ?? '';
  assert.ok(closeBtn.length > 0);
  assert.doesNotMatch(closeBtn, /\sdisabled(?=[=\s>])/);

  const successHtml = renderModal({
    result: {
      ok: true,
      leftFileName: 'umowa-v1.docx',
      rightFileName: 'umowa-v2.docx',
      outputFileName: 'umowa-v2.redline.docx',
      outputPath: '/tmp/umowa-v2.redline.docx',
      sizeBytes: 15360,
      downloadUrl: '/api/compare/abc123-1/download',
      compareId: 'abc123-1',
      report: {
        author: 'Prawnik',
        generatedChangeCount: 2,
        generatedChanges: [],
        left: { policy: 'accept', inputCount: 3, byAuthor: [{ author: 'Jan Kowalski', count: 3 }], action: 'accepted', resolvedCount: 3, preservedCount: 0, sentence: 'Wersja A: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.', changes: [] },
        right: { policy: 'accept', inputCount: 3, byAuthor: [{ author: 'Jan Kowalski', count: 3 }], action: 'accepted', resolvedCount: 3, preservedCount: 0, sentence: 'Wersja B: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.', changes: [] },
        summary: [
          'Wersja A: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.',
          'Wersja B: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.',
          'Wygenerowano 2 zmiany autora: Prawnik.',
        ],
        checks: {
          validPackage: { passed: true, detail: 'ok' },
          reversibility: { passed: true, detail: 'ok', acceptMatchesRight: true, rejectMatchesLeft: true, checkedParts: ['word/document.xml'] },
          generatedAuthorOnly: { passed: true, detail: 'ok', expectedAuthor: 'Prawnik', unexpectedAuthors: [] },
          noAssistantTraces: { passed: true, detail: 'ok', addedTraces: [] },
          preservedInputChanges: { passed: true, detail: 'ok', expectedCount: 0, preservedCount: 0, missingCount: 0 },
        },
      },
    },
  });
  assert.match(successHtml, /Zapisano: umowa-v2\.redline\.docx/);
  assert.ok(successHtml.includes('Wersja A: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.'));
  assert.ok(successHtml.includes('Wersja B: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.'));
  assert.ok(successHtml.includes('Wygenerowano 2 zmiany autora: Prawnik.'));
  assert.match(successHtml, /href="\/api\/compare\/abc123-1\/download"/);
  assert.match(successHtml, /download="umowa-v2\.redline\.docx"/);
  assert.match(successHtml, /Pobierz umowa-v2\.redline\.docx/);
});

test('R6b-UI6 preserved_changes_lost keeps open-changes choices visible and useCompareFlow.ts announces background completion', async () => {
  const fs = await import('node:fs');
  const lostSentence =
    'Porównanie w trybie zachowania zmian utraciłoby 1 otwartą zmianę autora: Jan Kowalski. Wybierz przyjęcie albo odrzucenie otwartych zmian przed porównaniem.';
  const html = renderModal({
    result: {
      ok: false,
      code: 'preserved_changes_lost',
      reason: lostSentence,
      leftOpenChanges: [
        { part: 'word/document.xml', kind: 'w:ins', id: '1', author: 'Jan Kowalski', date: null, text: 'a' },
      ],
      rightOpenChanges: [
        { part: 'word/document.xml', kind: 'w:ins', id: '1', author: 'Jan Kowalski', date: null, text: 'a' },
      ],
    },
    leftPolicy: 'preserve',
    rightPolicy: 'preserve',
  });
  assert.ok(html.includes(lostSentence));
  assert.match(html, /Wersja A \(umowa-v1\.docx\) — otwarte zmiany:/);
  assert.match(html, /Wersja B \(umowa-v2\.docx\) — otwarte zmiany:/);
  assert.match(html, /Porównaj ponownie/);

  const appSrc = fs.readFileSync(new URL('../app/useCompareFlow.ts', import.meta.url), 'utf8');
  assert.match(appSrc, /Porównanie zakończone: zapisano \$\{res\.outputFileName\}\./);
});

test('QA R2 P2-14: CompareVersionsModal disables submit and shows hint when Version A and Version B are the same file', () => {
  const html = renderModal({ left: 'umowa-v1.docx', right: 'umowa-v1.docx' });
  assert.match(html, /data-testid="compare-same-file-hint"/);
  assert.match(html, /Wersja A i Wersja B wskazują ten sam plik/);
  const submitBtn = html.match(/<button[^>]*type="submit"[^>]*>/)?.[0] ?? '';
  assert.match(submitBtn, /\sdisabled(?=[=\s>])/);
  assert.doesNotMatch(html, /Plik wynikowy:/);
});
