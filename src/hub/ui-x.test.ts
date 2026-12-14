import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { TopBar } from '../components/TopBar';
import { InspectorPanel } from '../components/InspectorPanel';
import { ExportClientModal } from '../components/ExportClientModal';
import type { CommentThread, ExportMode, ExportResult, TrackedChangeSummary } from '../core/types';

import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

async function openPackage(t: TestContext, body: string, parts: Record<string, string> = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'lex-ui-x-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`);
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml);
  writeFileSync(join(dir, 'Umowa_z_uwagami.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const hub = new LexDocxHubService(dir, lawyer);
  return { hub, opened: await hub.openDocument('Umowa_z_uwagami.docx') };
}

const lawyer = 'r.pr. Jan Kowalski';
const noop = () => undefined;
const noopAsync = () => Promise.resolve();

function exportResult(mode: ExportMode, overrides: Partial<ExportResult> = {}): ExportResult {
  return {
    mode,
    outputFileName: mode === 'clean' ? 'Umowa_z_uwagami.final.docx' : 'Umowa_z_uwagami.klient.docx',
    outputPath: '/tmp/Umowa.docx',
    authorMappedFrom: 'Asystent',
    authorMappedTo: lawyer,
    exportDateMinute: '2026-12-02T17:30:00Z',
    authorRemappedCount: mode === 'redline' ? 1 : 0,
    revisionDateUpdatedCount: mode === 'redline' ? 1 : 0,
    rsidStrippedCount: 7,
    originalSha256: 'a'.repeat(64),
    originalIntact: true,
    assistantLeakCount: 0,
    leakAudit: { passed: true, scannedFiles: 12, leaks: [] },
    sizeBytes: 20480,
    downloadUrl: '/api/workspace/download/x.docx',
    ...overrides,
  };
}

function comment(id: string, author: string, extra: Partial<CommentThread> = {}): CommentThread {
  return {
    id,
    anchorId: 'p_001',
    quote: 'Umowa',
    author,
    initials: 'XX',
    date: '2026-01-01T00:00:00Z',
    body: 'Uwaga',
    category: 'question',
    replies: [],
    ...extra,
  };
}

function change(author: string, extra: Partial<TrackedChangeSummary> = {}): TrackedChangeSummary {
  return {
    changeId: `chg-${author}`,
    anchorId: 'p_001',
    locationLabel: 'Treść główna',
    kind: 'edit',
    author,
    date: '2026-01-01T00:00:00Z',
    oldText: '',
    newText: 'Klauzula',
    reason: '',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
    ...extra,
  };
}

function modal(overrides: Record<string, unknown> = {}): string {
  return renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: lawyer,
    openVerificationFlags: 0,
    trackedChanges: [] as TrackedChangeSummary[],
    onClose: noop,
    onExport: () => Promise.reject(new Error('eksport nie powinien ruszyć')),
    onAcceptChange: noopAsync,
    onRejectChange: noopAsync,
    onAcceptAllByAuthor: noopAsync,
    onRejectAllByAuthor: noopAsync,
    ...overrides,
  }));
}

test('X1 the success panel of a clean export says only what is true for a file without tracked changes', () => {
  const html = modal({ initialMode: 'clean', initialResult: exportResult('clean') });
  assert.equal(html.includes('Data zmian Asystenta'), false);
  assert.equal(/przemapowano/.test(html), false);
  assert.equal(html.includes('2026-12-02T17:30:00Z'), false);
  assert.match(html, /Plik nie zawiera śledzonych zmian ani komentarzy/);
  assert.match(html, /blokujących wyników skanu pakietu \(pary część–ciąg\): <strong>0<\/strong>/);
  assert.match(html, /dotyczących nazwy „Asystent”: <strong[^>]*>0<\/strong>/);
});

test('X1 the success panel of a redline export says the assistant name was replaced and is gone from the file', () => {
  const html = modal({ initialMode: 'redline', initialResult: exportResult('redline') });
  assert.equal(/przemapowano/.test(html), false);
  assert.match(html, /zamieniono na/);
  assert.match(html, /dotyczących nazwy „Asystent”: <strong[^>]*>0<\/strong>/);
  assert.match(html, /Data nadana zmianom tego autora/);
});

test('X11 the redline panel reports only remapping and dates written to the exported package', async (t) => {
  const cases: { label: string; count: number; dateCount: number; revision: string; parts: Record<string, string> }[] = [
    { label: 'no assistant author', count: 0, dateCount: 0, revision: '', parts: {} },
    {
      label: 'assistant in metadata only', count: 1, dateCount: 0, revision: '',
      parts: { 'docProps/core.xml': '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Asystent</dc:creator></cp:coreProperties>' },
    },
    {
      label: 'dated assistant revision', count: 1, dateCount: 1,
      revision: '<w:ins w:id="2" w:author="Asystent" w:date="2026-01-01T00:00:00Z"><w:r><w:t>Dodatek</w:t></w:r></w:ins>',
      parts: {},
    },
  ];
  for (const { label, count, dateCount, revision, parts } of cases) {
    await t.test(label, async (t) => {
      const { hub, opened } = await openPackage(t, `<w:p><w:r><w:t>Umowa</w:t></w:r>${revision}</w:p>`, parts);
      const result = await hub.exportForClient(opened.docId, 'redline');
      const zip = await JSZip.loadAsync(readFileSync(result.outputPath));
      const xml = await zip.file('word/document.xml')!.async('string');
      assert.doesNotMatch(xml, /Asystent/);
      assert.equal(xml.includes(result.exportDateMinute), dateCount > 0);
      assert.equal(xml.includes(lawyer), revision.length > 0);
      if ('docProps/core.xml' in parts) {
        const metadata = await zip.file('docProps/core.xml')!.async('string');
        assert.ok(metadata.includes(lawyer));
      }

      const html = modal({ initialMode: 'redline', initialResult: result });
      assert.deepEqual({
        remapClaim: html.includes('zamieniono na'),
        dateClaim: html.includes('Data nadana zmianom tego autora'),
        authorRemappedCount: result.authorRemappedCount,
        revisionDateUpdatedCount: result.revisionDateUpdatedCount,
      }, { remapClaim: count > 0, dateClaim: dateCount > 0, authorRemappedCount: count, revisionDateUpdatedCount: dateCount });
    });
  }
});

test('X2 clean export previews the comments it will remove, including replies and resolved threads', () => {
  const author = 'Biuro Prawne Zamawiającego';
  const single = [comment('c1', author)];
  assert.match(modal({ initialMode: 'clean', comments: single }), /Usunięte zostaną komentarze: 1 \(Biuro Prawne Zamawiającego\)/);
  assert.doesNotMatch(modal({ initialMode: 'redline', comments: single }), /Usunięte zostaną komentarze/);

  const withReply = [comment('c2', author, {
    resolved: true,
    replies: [{ id: 'r1', author: lawyer, initials: 'JK', date: '2026-01-01T00:00:00Z', body: 'Odpowiedź' }],
  }), ...single];
  assert.match(modal({ initialMode: 'clean', comments: withReply }), /Usunięte zostaną komentarze: 3 \(Biuro Prawne Zamawiającego: 2, r.pr. Jan Kowalski: 1\)/);
  assert.match(modal({ initialMode: 'clean' }), /Liczba komentarzy do usunięcia: 0/);
});

function inspector(trackedChanges: TrackedChangeSummary[]): string {
  return renderToStaticMarkup(createElement(InspectorPanel, {
    trackedChanges,
    comments: [],
    audit: null,
    activeTab: 'changes',
    activeChangeId: null,
    isAuditing: false,
    onChangeTab: noop,
    onJumpToAnchor: noop,
    onAcceptChange: noop,
    onRejectChange: noop,
    onAcceptAllAi: noop,
    onRunAudit: noop,
    onResolveComment: noop,
  }));
}

test('X3 bulk acceptance offers only actionable assistant changes without an open verification flag', () => {
  const foreign = change('Biuro Prawne Zamawiającego');
  const flagged = change('Asystent', { changeId: 'flagged', needsVerification: true });
  const blocked = change('Asystent', { changeId: 'blocked', resolutionMessage: 'Rozstrzygnij zmianę w Wordzie.' });
  const pending = [foreign, flagged, blocked];
  const bulkButton = (html: string) => html.match(/<button[^>]*>(?:(?!<button)[\s\S])*?Przyjmij zmiany Asystenta \(\d+\)<\/span><\/button>/)?.[0];
  // R-UX3: sticky bulk-accept footer is omitted when zero Assistant changes are eligible for bulk acceptance
  assert.equal(bulkButton(inspector(pending)), undefined);
  const enabled = bulkButton(inspector([...pending, change('Asystent')]));
  assert.ok(enabled);
  assert.match(enabled, /Przyjmij zmiany Asystenta \(1\)/);
  assert.doesNotMatch(enabled, /\sdisabled=""/);
});

test('disabled workspace actions render as native buttons and use Trop’s half-opacity state', () => {
  const css = readFileSync(new URL('../index.css', import.meta.url), 'utf8');
  assert.match(css, /button:disabled\s*\{[^}]*\bopacity:\s*0?\.5\s*;/);

  const redlineExportBtn = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'Umowa.docx', mode: 'review', wsConnected: true, isSaving: false, sidebarOpen: true,
    isRedlinePreview: true,
    onOpenDocPicker: noop, onChangeMode: noop, onOpenMcpModal: noop, onSaveWorkingCopy: noop,
    onOpenExportModal: noop, onToggleSidebar: noop,
  })).match(/<button[^>]*aria-label="Eksportuj dla klienta"[^>]*>/)?.[0];
  const exportButton = modal({ initialMode: 'redline', openVerificationFlags: 1 })
    .match(/<button[^>]*>(?:(?!<button)[\s\S])*?Generuj \.klient\.docx<\/span><\/button>/)?.[0];

  for (const button of [redlineExportBtn, exportButton]) {
    assert.ok(button);
    assert.match(button, /^<button[^>]*\sdisabled=""/);
  }
});

test('X12 bulk acceptance requires individual decisions for flagged changes of any author', async (t) => {
  for (const author of ['Anna Nowak', 'Asystent']) {
    await t.test(author, async (t) => {
      const { hub, opened } = await openPackage(t,
        `<w:p><w:ins w:id="2" w:author="${author}"><w:r><w:t>Do decyzji</w:t></w:r></w:ins></w:p>` +
        `<w:p><w:ins w:id="3" w:author="${author}"><w:r><w:t>Bez flagi</w:t></w:r></w:ins></w:p>`);
      const paragraph = opened.model.blocks[0];
      assert.ok(paragraph?.kind === 'paragraph');
      paragraph.needsVerification = true;
      const { snapshot } = await hub.openDocument('Umowa_z_uwagami.docx');
      const flagged = snapshot.trackedChanges.find((item) => item.needsVerification);
      assert.ok(flagged);
      assert.equal(flagged.author, author);
      assert.equal(snapshot.trackedChanges.length, 2);

      const bulk = await hub.acceptAllChanges(opened.docId, author);
      if (author === 'Anna Nowak') {
        const html = modal({ initialMode: 'clean', trackedChanges: snapshot.trackedChanges });
        const accept = html.match(/<button[^>]*>(?:(?!<button)[\s\S])*?Przyjmij zmiany autora Anna Nowak<\/span><\/button>/)?.[0];
        const reject = html.match(/<button[^>]*>(?:(?!<button)[\s\S])*?Odrzuć zmiany autora Anna Nowak<\/span><\/button>/)?.[0];
        assert.match(html, />Przyjmij</, 'a flagged change stays individually actionable');
        assert.ok(reject);
        assert.doesNotMatch(reject, /\sdisabled=""/);
        assert.deepEqual(
          { enabledBulk: Boolean(accept && !/\sdisabled=""/.test(accept)), acceptedCount: bulk.acceptedCount },
          { enabledBulk: false, acceptedCount: 0 },
        );
        assert.match(html, /Liczba zmian autora „Anna Nowak” oznaczonych jako „do sprawdzenia”: 1/);
        assert.match(html, />Do sprawdzenia</);
      } else {
        const html = inspector(snapshot.trackedChanges);
        assert.match(html, />Przyjmij</);
        assert.equal(bulk.acceptedCount, 0);
      }

      assert.match(bulk.decisionMessage, /Liczba zmian oznaczonych jako „do sprawdzenia”, które trzeba rozstrzygnąć pojedynczo: 1/);
      assert.equal(bulk.decision, undefined);
      assert.equal(bulk.snapshot.trackedChanges.length, 2);
      assert.ok(bulk.snapshot.trackedChanges.some((item) => item.changeId === flagged.changeId && item.needsVerification));
      assert.equal((await hub.acceptAllChanges(opened.docId)).acceptedCount, 0);

      const single = await hub.resolveChange(opened.docId, flagged.changeId, 'accept');
      assert.equal(single.result.status, 'applied');
      assert.equal((await hub.acceptAllChanges(opened.docId, author)).acceptedCount, 1);
    });
  }

  await t.test('bulk rejection still resolves flagged changes', async (t) => {
    const { hub, opened } = await openPackage(t,
      '<w:p><w:ins w:id="2" w:author="Anna Nowak"><w:r><w:t>Dodatek</w:t></w:r></w:ins></w:p>');
    const paragraph = opened.model.blocks[0];
    assert.ok(paragraph?.kind === 'paragraph');
    paragraph.needsVerification = true;
    const rejected = await hub.rejectAllChanges(opened.docId, 'Anna Nowak');
    assert.equal(rejected.rejectedCount, 1);
    assert.deepEqual(rejected.snapshot.trackedChanges, []);
  });
});

test('X4 the changes tab counts every author and the filter identifies the assistant subset', () => {
  const foreign = change('Biuro Prawne Zamawiającego', { newText: 'Treść zmiany drugiej strony' });
  const html = inspector([change('Asystent'), foreign]);
  assert.match(html, /<span>Zmiany<\/span><span[^>]*>\(2\)<\/span>/);
  assert.match(html, /Asystent \(1\)/);
  assert.match(html, /Wszystkie \(2\)/);
  assert.doesNotMatch(html, /Treść zmiany drugiej strony/);
  const noAssistantChanges = inspector([foreign]);
  assert.match(noAssistantChanges, /Brak otwartych zmian Asystenta/);
  assert.match(noAssistantChanges, /Wybierz „Wszystkie”, aby zobaczyć zmiany pozostałych autorów\./);
});

test('X5 the document, connection, decision and export use plain Polish labels', () => {
  const top = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'Umowa.docx', mode: 'review', wsConnected: true, isSaving: false, sidebarOpen: true,
    onOpenDocPicker: noop, onChangeMode: noop, onOpenMcpModal: noop, onSaveWorkingCopy: noop,
    onOpenExportModal: noop, onToggleSidebar: noop,
  }));
  assert.match(top, /Połączenie lokalne aktywne/);
  assert.doesNotMatch(top, /Hub MCP|połączony \(WS\)/);

  const exportHtml = modal({ initialResult: exportResult('redline') });
  assert.match(exportHtml, /Usunięto z pliku dane o edycji w Wordzie \(liczba wpisów: 7\)/);
  assert.doesNotMatch(exportHtml, /ukrytych znaczników rewizji/);
  const app = readFileSync(new URL('../App.tsx', import.meta.url), 'utf8');
  assert.match(app, /Przyjęto zmianę\. Decyzja została zapisana w historii dokumentu\./);
  assert.match(app, /Odrzucono zmianę\. Decyzja została zapisana w historii dokumentu\./);
});

test('X6 export and last-save dates use the same local Polish format', () => {
  const iso = '2026-12-02T17:30:00Z';
  const date = new Intl.DateTimeFormat('pl-PL', {
    day: '2-digit', month: '2-digit', year: 'numeric',
    hour: '2-digit', minute: '2-digit', second: '2-digit',
  }).format(new Date(iso));
  const html = modal({ initialResult: exportResult('redline', { exportDateMinute: iso }) });
  assert.ok(html.includes(`Data nadana zmianom tego autora: ${date}`));
  assert.doesNotMatch(html, /2026-12-02T17:30:00Z/);
});

test('X7 the export warning reports the actual open citation types and the number of marked places', () => {
  const assistant = change('Asystent', {
    needsVerification: true,
    verifications: [
      { citation: { kind: 'act', text: 'art. 5 k.c.' }, checks: [], words: '' },
      { citation: { kind: 'ruling', text: 'II CSK 35/21' }, checks: [
        { check: 'register', registry: 'SN', status: 'found' },
      ], words: '' },
    ],
  });
  const html = modal({ openVerificationFlags: 1, trackedChanges: [assistant] });
  assert.match(html, /Liczba miejsc oznaczonych jako „do sprawdzenia”: 1/);
  assert.match(html, /Rodzaje cytowań do sprawdzenia: przepisy prawa \(1\)/);
  assert.doesNotMatch(html, /orzeczenia/);

  const fallback = modal({ openVerificationFlags: 1 });
  assert.match(fallback, /Liczba miejsc oznaczonych jako „do sprawdzenia”: 1/);
  assert.doesNotMatch(fallback, /przepisy prawa|orzeczenia/);
});

test('X8 a successful export identifies the ready version in its mode description', () => {
  for (const mode of ['clean', 'redline'] as const) {
    const html = modal({ initialMode: mode, initialResult: exportResult(mode) });
    assert.match(html, /Ta wersja jest gotowa do pobrania\./);
    assert.doesNotMatch(html, /Eksport jest\s+zablokowany|Eksport czysty zablokowany/);
    assert.match(html, /Pobierz Umowa_z_uwagami\.(final|klient)\.docx/);
  }
  assert.doesNotMatch(modal({ initialMode: 'redline', initialResult: exportResult('clean') }), /Ta wersja jest gotowa do pobrania\.|Pobierz Umowa/);
  assert.doesNotMatch(modal({ initialMode: 'clean' }), /Eksport jest\s+zablokowany|Ta wersja jest gotowa/);
});

test('X9 the clean export block shows the before and after text before any decision controls', () => {
  const author = 'Biuro Prawne Zamawiającego';
  const trackedChanges = [change(author, { oldText: 'Termin wynosi 14 dni', newText: 'Termin wynosi 30 dni' })];
  const html = modal({ initialMode: 'clean', trackedChanges });
  assert.match(html, /Przed zmianą:.*Termin wynosi 14 dni/);
  assert.match(html, /Po zmianie:.*Termin wynosi 30 dni/);
  assert.match(html, /Termin wynosi 14 dni.*Termin wynosi 30 dni.*>Przyjmij<.*>Odrzuć<.*Przyjmij zmiany autora Biuro Prawne Zamawiającego/);
});

test('X10 the export keeps the Trop filenames and the procedure records the contract', () => {
  const fileName = 'Umowa_z_uwagami.docx';
  const procedure = new URL('../../docs/procedura-pracy.md', import.meta.url);
  for (const [mode, suffix] of [['clean', 'final'], ['redline', 'klient']] as const) {
    const expected = `Umowa_z_uwagami.${suffix}.docx`;
    assert.ok(modal({ fileName, initialMode: mode }).includes(expected));
    const exported = modal({ fileName, initialMode: mode, initialResult: exportResult(mode) });
    assert.ok(exported.includes(`download="${expected}"`));
  }
  const notes = readFileSync(procedure, 'utf8');
  assert.match(notes, /Trop/);
  assert.match(notes, /X\.final\.docx/);
  assert.match(notes, /X\.klient\.docx/);
});

test('X13 the connection button and the redline mode use plain Polish and describe the date exactly', () => {
  const top = renderToStaticMarkup(createElement(TopBar, {
    fileName: 'Umowa.docx', mode: 'review', wsConnected: true, isSaving: false, sidebarOpen: true,
    onOpenDocPicker: noop, onChangeMode: noop, onOpenMcpModal: noop, onSaveWorkingCopy: noop,
    onOpenExportModal: noop, onToggleSidebar: noop,
  }));
  const topSource = readFileSync(new URL('../components/TopBar.tsx', import.meta.url), 'utf8');
  assert.match(topSource, /Połączenie z asystentem/);
  assert.doesNotMatch(top, /MCP/);

  const html = modal({ initialMode: 'redline' });
  const text = html.replace(/<[^>]*>/g, ' ');
  assert.match(html, />Wersja ze śledzonymi zmianami \(dla drugiej strony\)</);
  assert.doesNotMatch(text, /redline/i);
  assert.doesNotMatch(text, /zaokrągl/);
  assert.match(html, /datę zmian Asystenta na czas eksportu do pełnej minuty, sekundy są pomijane/);
});
