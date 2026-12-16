import assert from 'node:assert/strict';
import test from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type {
  CommentThread,
  ExportPdfResult,
  LegalAuditFinding,
  LegalAuditReport,
  TrackedChangeSummary,
} from '../core/types';
import { ExportClientModal, stripStalePdfConfirmationPrompt } from './ExportClientModal';
import { InspectorPanel, type ReviewHandoffExportInfo } from './InspectorPanel';
import { buildHandoffExportNotices, withOrphanSpaceVisibility } from './inspector/inspector-format';

const noop = () => undefined;
const lawyer = 'r.pr. Jan Kowalski';
const STALE = 'Potwierdź zapis mimo to, aby utworzyć plik PDF.';

function change(id: string, author: string): TrackedChangeSummary {
  return {
    changeId: id, anchorId: `p_${id}`, locationLabel: `§ 1 (${id})`, kind: 'edit', author,
    date: '2026-12-10T10:00:00Z', oldText: '14 dni', newText: '21 dni', reason: 'Test.',
    legalBasis: [], needsVerification: false, detectedCitations: [], verifications: [],
  };
}

function finding(id: string, ruleId?: LegalAuditFinding['ruleId']): LegalAuditFinding {
  return {
    id, category: 'pre_send', severity: 'info', ruleId, title: `Uwaga ${id}`, description: 'Opis.',
    anchorId: 'p_001', locationLabel: 'p_001', excerpt: 'Fragment.',
  } as LegalAuditFinding;
}

function audit(findings: LegalAuditFinding[], includeOrphanSpaces?: boolean): LegalAuditReport {
  return {
    docId: 'doc_1', docRevision: 1, generatedAt: '2026-12-10T10:00:00Z',
    checksRun: ['definitions', 'cross_refs', 'citations', 'pre_send'],
    ...(includeOrphanSpaces === undefined ? {} : { includeOrphanSpaces }),
    crossRefSummary: {
      totalReferencesFound: 0, checkedReferences: 0, brokenReferences: 0, uncheckedReferences: 0,
      uncheckedAutoNumberedCount: 0, summarySentence: 'Brak odesłań.',
    },
    summary: { total: findings.length, definitions: 0, crossRefs: 0, citations: 0, preSend: findings.length, openVerificationFlags: 0 },
    findings,
  };
}

const baseProps = {
  comments: [] as CommentThread[],
  activeTab: 'changes' as const,
  activeChangeId: null as string | null,
  isAuditing: false,
  lawyerAuthor: lawyer,
  onChangeTab: noop, onJumpToAnchor: noop, onAcceptChange: noop, onRejectChange: noop,
  onAcceptAllAi: noop, onRunAudit: noop, onResolveComment: noop, onOpenExportModal: noop,
};

function renderInspector(overrides: Record<string, unknown>): string {
  return renderToStaticMarkup(createElement(InspectorPanel, { ...baseProps, ...overrides } as never));
}

test('P1-7a: remaining changes of the lawyer himself are never called "changes of other authors"', () => {
  const html = renderInspector({
    trackedChanges: [change('o1', lawyer), change('o2', lawyer)],
    audit: audit([]),
    exportInfo: { ready: true, openVerificationFlags: 0, cleanExportBlockers: ['Zmiana własna bez rozstrzygnięcia.'] } as ReviewHandoffExportInfo,
  });
  assert.ok(html.includes('data-testid="review-handoff-card"'));
  assert.ok(html.includes('zostało: 2 własne zmiany'), html);
  assert.ok(!html.includes('innych autorów'), 'own changes must not be labelled as other authors');
  assert.ok(!html.includes('zmian pozostałych autorów'));
  assert.ok(!html.includes('Eksport czysty zablokowany (zmiany innych autorów)'));
});

test('P1-7a: a confirmed alias counts as the lawyer; other authors keep the old wording; mixed names both', () => {
  const alias = 'Jan K.';
  const aliasHtml = renderInspector({
    trackedChanges: [change('a1', alias)],
    audit: audit([]),
    confirmedAuthorAliases: [alias],
    exportInfo: { ready: true, openVerificationFlags: 0 } as ReviewHandoffExportInfo,
  });
  assert.ok(aliasHtml.includes('zostało: 1 własna zmiana'), aliasHtml);
  assert.ok(!aliasHtml.includes('innych autorów'));

  const foreignHtml = renderInspector({
    trackedChanges: [change('f1', 'Kontrahent'), change('f2', 'Kontrahent')],
    audit: audit([]),
    exportInfo: { ready: true, openVerificationFlags: 0, cleanExportBlockers: ['x'] } as ReviewHandoffExportInfo,
  });
  assert.ok(foreignHtml.includes('zostało: 2 zmiany innych autorów'));
  assert.ok(foreignHtml.includes('Eksport czysty zablokowany (zmiany innych autorów)'));

  const mixedHtml = renderInspector({
    trackedChanges: [change('m1', 'Kontrahent'), change('m2', lawyer)],
    audit: audit([]),
    exportInfo: { ready: true, openVerificationFlags: 0, cleanExportBlockers: ['x'] } as ReviewHandoffExportInfo,
  });
  assert.ok(mixedHtml.includes('zostało: 1 zmiana innego autora i 1 własna zmiana'), mixedHtml);
  assert.ok(mixedHtml.includes('Eksport czysty zablokowany (zmiany innych autorów)'));
});

test('P1-7a: buildHandoffExportNotices names the blocker honestly', () => {
  assert.deepEqual(buildHandoffExportNotices(undefined, 0, 'own'), ['Eksport czysty zablokowany (nierozstrzygnięte zmiany własne)']);
  assert.deepEqual(buildHandoffExportNotices(undefined, 0, true), ['Eksport czysty zablokowany (zmiany innych autorów)']);
  assert.deepEqual(buildHandoffExportNotices(undefined, 0, 'foreign'), ['Eksport czysty zablokowany (zmiany innych autorów)']);
  assert.match(buildHandoffExportNotices(undefined, 0, 'mixed')[0], /innych autorów i nierozstrzygnięte zmiany własne/);
});

test('P1-6e: the orphan-space checkbox follows the audit report and hides orphan findings when off', () => {
  const orphan = finding('o1', 'typography_orphans');
  const other = finding('x1', 'typography_dash');

  // Report with orphan findings (e.g. after remount): checkbox is on, both info items counted in accordion while actionable pills stay at (0).
  const onHtml = renderInspector({ activeTab: 'audit', trackedChanges: [], audit: audit([orphan, other], true) });
  assert.match(onHtml, /data-testid="audit-orphan-spaces-toggle"[^>]*checked|checked=""[^>]*data-testid="audit-orphan-spaces-toggle"/);
  assert.ok(onHtml.includes('Wszystkie (0)'), onHtml);
  assert.ok(onHtml.includes('Informacyjne i typografia (2)'), onHtml);
  assert.ok(onHtml.includes('audit-typo-group-typography_orphans'), onHtml);

  // Same findings without the flag recorded: still inferred as on (old Hub).
  const inferred = renderInspector({ activeTab: 'audit', trackedChanges: [], audit: audit([orphan, other]) });
  assert.ok(inferred.includes('Informacyjne i typografia (2)'), inferred);
  assert.match(inferred, /checked/);

  // Report says the check was off: orphan findings are not shown as active and counters agree.
  const offHtml = renderInspector({ activeTab: 'audit', trackedChanges: [], audit: audit([orphan, other], false) });
  assert.ok(!offHtml.includes('audit-typo-group-typography_orphans'), 'orphan finding must be hidden when the check is off');
  assert.ok(!/data-testid="audit-orphan-spaces-toggle"[^>]*checked/.test(offHtml));
  assert.ok(offHtml.includes('Wszystkie (0)'), offHtml);
  assert.ok(offHtml.includes('Informacyjne i typografia (1)'), offHtml);

  const trimmed = withOrphanSpaceVisibility(audit([orphan, other], false), false);
  assert.equal(trimmed.summary.total, 1);
  assert.equal(trimmed.summary.preSend, 1);
  assert.equal(withOrphanSpaceVisibility(audit([orphan], true), true).findings.length, 1);
});

test('P1-7b: the green PDF success view drops the stale "Potwierdź zapis mimo to" sentence but keeps the warning', () => {
  const warning = `Ostrzeżenie: czcionki PDF nie obsługują znaku „∑” (U+2211) (w PDF zostanie zastąpiony symbolem zastępczym). ${STALE}`;
  assert.equal(
    stripStalePdfConfirmationPrompt(warning),
    'Ostrzeżenie: czcionki PDF nie obsługują znaku „∑” (U+2211) (w PDF zostanie zastąpiony symbolem zastępczym).',
  );
  assert.equal(stripStalePdfConfirmationPrompt('Bez zdania.'), 'Bez zdania.');

  const render = (result: ExportPdfResult) => renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx', defaultAuthor: lawyer, openVerificationFlags: 0, trackedChanges: [],
    initialMode: 'clean', docRevision: 2, initialPdfResult: result, initialPdfResultRevision: 2,
    onClose: noop, onExport: () => Promise.reject(new Error('unused')), onExportPdf: () => Promise.reject(new Error('unused')),
    onAcceptChange: async () => undefined, onRejectChange: async () => undefined,
    onAcceptAllByAuthor: async () => undefined, onRejectAllByAuthor: async () => undefined,
  } as Parameters<typeof ExportClientModal>[0]));

  const successHtml = render({
    ok: true, outputFileName: 'Umowa.final.pdf', outputPath: '/tmp/Umowa.final.pdf', sizeBytes: 2048, pageCount: 2,
    downloadUrl: '/d', exportId: 'e1', originalSha256: 'a'.repeat(64), originalIntact: true,
    warnings: [warning], unencodable: [], unsupported: [], overlapPages: [],
  } as ExportPdfResult);
  assert.match(successHtml, /Zapisano: Umowa\.final\.pdf/);
  assert.ok(successHtml.includes('czcionki PDF nie obsługują znaku'));
  assert.ok(!successHtml.includes(STALE), 'stale confirmation sentence must not appear after the PDF was saved');

  // Before saving, the confirmation step keeps the full warning.
  const warnHtml = render({
    ok: false, code: 'needs_confirmation', reason: warning, warnings: [warning], requiresGlyphConfirmation: true,
    warningConfirmation: { fingerprint: 'a'.repeat(64), docRevision: 2, docId: 'doc1', cleanContentSha256: 'b'.repeat(64) },
    overlapPages: [],
  } as unknown as ExportPdfResult);
  assert.ok(warnHtml.includes(STALE));
});
