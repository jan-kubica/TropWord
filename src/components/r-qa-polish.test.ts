import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import JSZip from 'jszip';
import { ExportClientModal } from './ExportClientModal';
import { buildMcpConfigs, buildPresetCalls, McpConnectModal } from './McpConnectModal';
import { formatCompareRefusalReason } from './CompareVersionsModal';
import { RedlinePreviewPanel, redlineChangePlaceholder } from './RedlinePreviewPanel';
import { ChangeCard } from './inspector/ChangeCard';
import { CommentsSummary } from './inspector/CommentsSummary';
import { InspectorTabsHeader, ScopeFilterRow } from './inspector/InspectorTabsHeader';
import { AuditTab } from './inspector/AuditTab';
import { NoticeHost } from './NoticeHost';
import { pushNotice, resetNoticeStoreForTests } from '../app/notice-store';
import { formatCompareEngineError } from '../core/compare-versions';
import { generateSampleDocxBytes } from '../core/sample-contracts';
import type { CommentThread, ExportPdfResult, SnapshotAnchor, TrackedChangeSummary } from '../core/types';

const noop = () => undefined;

test('QA-1 ExportClientModal pins single „Zapisz mimo to” button in footer when PDF warning requires confirmation', () => {
  const warningResult: ExportPdfResult = {
    ok: false,
    code: 'font_warnings',
    reason: 'Ostrzeżenie: dokument używa czcionki spoza zestawu PDF: „Georgia” → Tinos.',
    warnings: ['Ostrzeżenie: dokument używa czcionki spoza zestawu PDF: „Georgia” → Tinos.'],
    warningConfirmation: {
      fingerprint: 'a'.repeat(64),
      docRevision: 1,
      docId: 'doc_1',
      cleanContentSha256: 'b'.repeat(64),
    },
  };
  const html = renderToStaticMarkup(
    createElement(ExportClientModal, {
      fileName: 'Umowa.docx',
      defaultAuthor: 'r.pr. Jan Kowalski',
      openVerificationFlags: 0,
      trackedChanges: [],
      docRevision: 1,
      initialMode: 'clean',
      initialPdfResult: warningResult,
      initialPdfResultRevision: 1,
      onClose: noop,
      onExport: async () => { throw new Error('unused'); },
      onExportPdf: async () => warningResult,
      onAcceptChange: async () => undefined,
      onRejectChange: async () => undefined,
      onAcceptAllByAuthor: async () => undefined,
      onRejectAllByAuthor: async () => undefined,
    }),
  );

  // Exactly one „Zapisz mimo to” button, located inside the pinned footer (after Zamknij / Generuj .final.docx)
  const matches = html.match(/Zapisz mimo to/g) ?? [];
  assert.equal(matches.length, 1, 'Expected exactly one „Zapisz mimo to” button');
  assert.ok(html.indexOf('Generuj .final.docx') < html.indexOf('Zapisz mimo to'), '„Zapisz mimo to” must sit in the pinned footer');
  assert.doesNotMatch(html, />Zapisz PDF</, 'Idle „Zapisz PDF” button is replaced by „Zapisz mimo to” while warning is active');
});

test('QA-3 formatCompareEngineError translates raw DocxDiff empty-result error to actionable Polish', () => {
  const msg = formatCompareEngineError(new Error('DocxDiff comparison failed - empty result'));
  assert.doesNotMatch(msg, /DocxDiff/i);
  assert.doesNotMatch(msg, /empty result/i);
  assert.match(msg, /przyjmij je/);
  assert.match(msg, /odrzuć je/);

  const generic = formatCompareEngineError(new Error('DocxDiff comparison failed: unexpected token'));
  assert.doesNotMatch(generic, /DocxDiff/i);
  assert.match(generic, /przyjmij je/);
});

test('QA-4 RedlinePreviewPanel renders Polish placeholders instead of blank cards for empty-text revisions', () => {
  const emptyInsert: TrackedChangeSummary = {
    changeId: 'chg_empty_1',
    anchorId: 'p_011',
    locationLabel: 'p_011',
    author: 'r.pr. Jan Kowalski',
    date: '2026-12-09T12:00:00Z',
    kind: 'edit',
    oldText: '',
    newText: '',
    reason: '',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
  };
  const emptyParagraph: TrackedChangeSummary = {
    ...emptyInsert,
    changeId: 'chg_empty_2',
    kind: 'insert_paragraph',
  };

  assert.equal(redlineChangePlaceholder(emptyInsert), 'Zmiana znacznika akapitu lub formatowania');
  assert.equal(redlineChangePlaceholder(emptyParagraph), 'Wstawienie nowego akapitu');

  const html = renderToStaticMarkup(
    createElement(RedlinePreviewPanel, {
      fileName: 'umowa.redline.docx',
      trackedChanges: [emptyInsert, emptyParagraph],
      comments: [],
      activeChangeId: null,
      onJumpToAnchor: noop,
    }),
  );
  assert.match(html, /Zmiana znacznika akapitu lub formatowania/);
  assert.match(html, /Wstawienie nowego akapitu/);
});

test('QA-6 Demo IT contract stores threaded reply via commentsExtended.xml with zero [reply:] text markers', async () => {
  const samples = await generateSampleDocxBytes();
  const itSample = samples.find((s) => s.fileName === 'Umowa_wspolpracy_IT_2026.docx');
  assert.ok(itSample, 'Umowa_wspolpracy_IT_2026.docx must be generated');

  const zip = await JSZip.loadAsync(itSample.bytes);
  const commentsXml = await zip.file('word/comments.xml')?.async('string');
  const extendedXml = await zip.file('word/commentsExtended.xml')?.async('string');
  const relsXml = await zip.file('word/_rels/document.xml.rels')?.async('string');
  const ctXml = await zip.file('[Content_Types].xml')?.async('string');

  assert.ok(commentsXml, 'word/comments.xml must exist');
  assert.ok(extendedXml, 'word/commentsExtended.xml must exist');
  assert.equal(commentsXml.includes('[reply:'), false, 'No literal [reply:] prefix in word/comments.xml');
  assert.match(commentsXml, /w14:paraId="10000001"/);
  assert.match(commentsXml, /w14:paraId="10000002"/);
  assert.match(extendedXml, /w15:paraId="10000002"\s+w15:paraIdParent="10000001"/);
  assert.ok(relsXml?.includes('commentsExtended.xml'), 'document.xml.rels must link commentsExtended.xml');
  assert.ok(ctXml?.includes('/word/commentsExtended.xml'), '[Content_Types].xml must declare commentsExtended.xml');
});

test('QA-7 McpConnectModal uses plain Polish headings without FIFO or EADDRINUSE jargon', () => {
  for (const initialTab of ['runner', 'config'] as const) {
    const html = renderToStaticMarkup(
      createElement(McpConnectModal, {
        docId: 'doc_1',
        workspaceDir: '/sprawy/2026',
        defaultAuthor: 'r.pr. Jan Kowalski',
        logs: [],
        initialTab,
        onClose: noop,
        onExecuteTool: async () => ({}),
      }),
    );
    assert.match(html, /Połączenie z asystentem AI \(MCP\)/);
    assert.doesNotMatch(html, /FIFO/);
    assert.doesNotMatch(html, /EADDRINUSE/);
  }
});

test('QA-Grok P1-3: McpConnectModal presets dynamically target open document anchors and include propose_batch', () => {
  const anchors: SnapshotAnchor[] = [
    {
      anchorId: 'p_001',
      stableId: 'pid_10000001',
      kind: 'paragraph',
      style: 'Heading1',
      locationLabel: 'p_001',
      visibleText: 'UMOWA O ŚWIADCZENIE USŁUG',
      hasTrackedChanges: false,
    },
    {
      anchorId: 'p_002',
      stableId: 'pid_10000002',
      kind: 'paragraph',
      style: 'Normal',
      locationLabel: 'p_002',
      visibleText: 'Strony ustalają, że Wykonawca wykona prace w terminie 14 dni.',
      hasTrackedChanges: false,
    },
    {
      anchorId: 'p_003',
      stableId: 'pid_10000003',
      kind: 'paragraph',
      style: 'Normal',
      locationLabel: 'p_003',
      visibleText: 'Umowę sporządzono w dwóch jednobrzmiących egzemplarzach.',
      hasTrackedChanges: false,
    },
  ];
  const presets = buildPresetCalls({ anchors, trackedChanges: [], defaultAuthor: 'r.pr. Jan Kowalski', workMode: 'review' });
  assert.ok(presets.some((p) => p.tool === 'inspect_document'), 'must include inspect_document');
  assert.ok(presets.some((p) => p.tool === 'propose_batch'), 'must include propose_batch');
  assert.ok(presets.some((p) => p.tool === 'run_legal_audit'), 'must include run_legal_audit');

  const serialized = JSON.stringify(presets.map((p) => ({ label: p.label, description: p.description, args: p.args('doc_live') })));
  assert.doesNotMatch(serialized, /tbl_0\.r_1\.c_3\.p_0|65 000 zł|Anna Nowak|265 000 zł/, 'must not hardcode legacy sample contract anchors');

  const batch = presets.find((p) => p.tool === 'propose_batch')!;
  const batchArgs = batch.args('doc_live') as { steps: Array<{ tool: string; args: Record<string, unknown> }> };
  assert.equal(batchArgs.steps.length, 2);
  assert.equal(batchArgs.steps[0]!.tool, 'propose_comment');
  assert.equal(batchArgs.steps[0]!.args.anchorId, 'pid_10000001');
  assert.equal(batchArgs.steps[1]!.tool, 'propose_insert_paragraph');
  assert.equal(batchArgs.steps[1]!.args.afterAnchorId, 'pid_10000003');
});

test('QA-Grok P1-4: buildMcpConfigs uses live hubPort, real mcpBinPath, and --no-open in Claude Desktop, Codex, and T3 Code', () => {
  const cfg = buildMcpConfigs({
    workspaceDir: '/sprawy/2026',
    defaultAuthor: 'r.pr. Jan Kowalski',
    hubPort: 4512,
    mcpBinPath: '/opt/tropword/bin/lex-docx-mcp.mjs',
  });
  assert.equal(cfg.port, '4512');
  assert.equal(cfg.binPath, '/opt/tropword/bin/lex-docx-mcp.mjs');
  for (const snippet of [cfg.claudeConfig, cfg.codexConfig, cfg.t3CodeCmd]) {
    assert.ok(snippet.includes('/opt/tropword/bin/lex-docx-mcp.mjs'));
    assert.ok(snippet.includes('4512'));
    assert.ok(!snippet.includes('43123'));
    assert.ok(snippet.includes('--no-open'));
  }
});

test('QA-Grok P1-5: formatCompareRefusalReason translates reversibility_mismatch into lawyer Polish without raw word/*.xml paths', () => {
  const formatted = formatCompareRefusalReason({
    ok: false,
    code: 'reversibility_mismatch',
    reason:
      'Odwracalność porównania nie zgadza się: odrzucenie zmian w word/document.xml nie zgadza się z Wersją A; ' +
      'odrzucenie zmian w word/endnotes.xml nie zgadza się z Wersją A; ' +
      'przyjęcie zmian w word/footer1.xml nie zgadza się z Wersją B; ' +
      'przyjęcie zmian w word/header4.xml nie zgadza się z Wersją B.',
  });
  assert.doesNotMatch(formatted, /word\/[a-z0-9_.-]+\.xml/i);
  assert.match(formatted, /treść główna/);
  assert.match(formatted, /nagłówki/);
  assert.match(formatted, /stopki/);
  assert.match(formatted, /przypisy końcowe/);
  assert.match(formatted, /przyjmij je/);
});

test('QA-Grok P2-1/P2-2/P2-3: human tooltips on change/comment cards, Assistant internal-by-default note, and bottom-left info toast', () => {
  const change: TrackedChangeSummary = {
    changeId: 'chg_1',
    anchorId: 'p_013',
    locationLabel: 'p_013',
    author: 'Asystent',
    date: '2026-12-16T09:00:00Z',
    kind: 'edit',
    oldText: 'stary',
    newText: 'nowy',
    reason: 'Powód.',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
  };
  const cardHtml = renderToStaticMarkup(
    createElement(ChangeCard, {
      change,
      isSelected: false,
      editorHasFocus: false,
      onJumpToAnchor: noop,
      onAcceptChange: noop,
      onRejectChange: noop,
    }),
  );
  assert.doesNotMatch(cardHtml, /title="p_013"/);
  assert.match(cardHtml, /title="akapit 13"/);
  assert.match(cardHtml, /data-anchor-id="p_013"/);

  const assistantComment: CommentThread = {
    id: 'c_1',
    anchorId: 'p_011',
    author: 'Asystent',
    initials: 'AS',
    date: '2026-12-16T09:00:00Z',
    quote: 'Termin płatności',
    body: 'Uwaga wewnętrzna.',
    category: 'question',
    resolved: false,
    replies: [],
    needsVerification: false,
  };
  const commentsHtml = renderToStaticMarkup(
    createElement(CommentsSummary, {
      comments: [assistantComment],
      visibleComments: [assistantComment],
      openCommentsCount: 1,
      hasTextOrAuthorFilter: false,
      scope: 'all',
      lawyerAuthor: 'r.pr. Jan Kowalski',
      onJumpToAnchor: noop,
      onResolveComment: noop,
    }),
  );
  assert.doesNotMatch(commentsHtml, /title="p_011"/);
  assert.match(commentsHtml, /title="akapit 11"/);
  assert.match(commentsHtml, /Komentarz Asystenta — domyślnie wewnętrzny/);

  resetNoticeStoreForTests();
  try {
    pushNotice('Zapisano kopię roboczą.', 'info');
    const toastHtml = renderToStaticMarkup(createElement(NoticeHost, { variant: 'toast' }));
    assert.match(toastHtml, /bottom-3 left-3/);
    assert.doesNotMatch(toastHtml, /left-1\/2/);
  } finally {
    resetNoticeStoreForTests();
  }
});

test('Hydrogen QA P2-3: McpConnectModal does not treat placeholder Prawnik edit as foreign when author is unconfigured', () => {
  const prawnikChange: TrackedChangeSummary = {
    changeId: 'chg_prawnik_1',
    kind: 'edit',
    anchorId: 'p_002',
    locationLabel: 'p_002',
    author: 'Prawnik',
    date: '2026-12-16T12:00:00Z',
    oldText: '14 dni',
    newText: '21 dni',
    reason: '',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
  };
  const presets = buildPresetCalls({
    anchors: [],
    trackedChanges: [prawnikChange],
    defaultAuthor: '',
    workMode: 'review',
  });
  assert.equal(presets.some((p) => p.id === 'foreign_track_change_guard'), false);
  assert.equal(presets.some((p) => p.id === 'typography_guard'), true);
});

test('ScopeFilterRow wraps cleanly so 3-digit change counts never overlap the < 1 / N > stepper', () => {
  const html = renderToStaticMarkup(
    createElement(ScopeFilterRow, {
      scope: 'assistant',
      assistantCount: 1,
      attentionTotalCount: 64,
      trackedChangesCount: 223,
      visibleChangesCount: 1,
      activeChangeIndex: 0,
      onSetScope: noop,
      onStepChange: noop,
    }),
  );
  assert.match(html, /flex flex-wrap items-center justify-between/);
  assert.match(html, /ml-auto/);
  assert.match(html, /Wszystkie.*223/);
  assert.match(html, /1 \/ 1/);
});

test('InspectorTabsHeader keeps Audit refresh compact on narrow widths so Audyt (N) never overlaps Odśwież', () => {
  const html = renderToStaticMarkup(
    createElement(InspectorTabsHeader, {
      activeTab: 'audit',
      trackedChangesCount: 223,
      auditTotalCount: 81,
      isFilterDrawerOpen: false,
      hasTextOrAuthorFilter: false,
      onToggleFilterDrawer: noop,
      onRefreshAudit: noop,
      isAuditing: false,
      panelMenuRef: { current: null },
      panelMenuOpen: false,
      onTogglePanelMenu: noop,
      autoAdvance: true,
      onChangeAutoAdvance: noop,
      onClosePanelMenu: noop,
      onClearFilters: noop,
      onCloseFilterDrawer: noop,
      onChangeTab: noop,
    }),
  );
  assert.match(html, /overflow-hidden/);
  assert.match(html, /hidden xl:inline[^>]*>Odśwież<\/span>/);
  assert.match(html, /w-7 h-7 xl:w-auto/);
});

test('AuditTab filter pills use clean focus offset, gap, and actionable counts summing to Audyt badge', () => {
  const sampleFindings = [
    {
      id: 'f1', category: 'definitions' as const, severity: 'warning' as const, ruleId: 'def_variant' as const,
      title: 'Niespójne role', description: 'Opis', anchorId: 'p_001', locationLabel: 'akapit 1', excerpt: '…',
    },
    {
      id: 'f2', category: 'definitions' as const, severity: 'info' as const, ruleId: 'def_undefined' as const,
      title: 'Niezdefiniowany termin', description: 'Opis', anchorId: 'p_002', locationLabel: 'akapit 2', excerpt: '…',
    },
    {
      id: 'f3', category: 'cross_refs' as const, severity: 'info' as const, ruleId: 'xref_unchecked' as const,
      title: 'Odesłanie niesprawdzone', description: 'Opis', anchorId: 'p_003', locationLabel: 'akapit 3', excerpt: '…',
    },
    {
      id: 'f4', category: 'pre_send' as const, severity: 'warning' as const, ruleId: 'placeholder' as const,
      title: 'Puste pole', description: 'Opis', anchorId: 'p_004', locationLabel: 'akapit 4', excerpt: '…',
    },
  ];
  const html = renderToStaticMarkup(
    createElement(AuditTab, {
      audit: null,
      allAuditFindings: sampleFindings,
      visibleFindings: sampleFindings,
      auditFilter: 'cross_refs',
      onChangeAuditFilter: noop,
      auditIncludeOrphanSpaces: false,
      onChangeAuditIncludeOrphanSpaces: noop,
      onRunAudit: noop,
      onJumpToAnchor: noop,
    }),
  );
  assert.match(html, /flex flex-wrap items-center gap-1\.5/);
  assert.match(html, /focus-visible:outline-\[1\.5px\] focus-visible:outline-offset-1/);
  // Actionable counts match top Audyt badge: 1 + 0 + 0 + 1 = 2 (info items stay in collapsed Informacyjne i typografia drawer)
  assert.match(html, /Wszystkie \(2\)/);
  assert.match(html, /Definicje \(1\)/);
  assert.match(html, /Odesłania \(0\)/);
  assert.match(html, /Przed wysłaniem \(1\)/);
  assert.match(html, /Informacyjne i typografia \(2\)/);
});
