import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { CommentThread, LegalAuditFinding, TrackedChangeSummary } from '../core/types';
import { InspectorPanel } from './InspectorPanel';
import {
  AUTO_ADVANCE_STORAGE_KEY,
  classifyChangeSignal,
  collectReviewAuthors,
  filterAuditFindings,
  filterCommentThreads,
  filterTrackedChanges,
  FOREIGN_AUTHOR_FILTER,
  groupChangesByParagraph,
  isAuditFindingNeedsAttention,
  isEditableTarget,
  orderChangesForVisualReview,
  pickDefaultReviewScope,
  pickNextChangeAfterDecision,
  readAutoAdvancePref,
  resolveReviewShortcut,
  stepSelectedChange,
  writeAutoAdvancePref,
} from './review-flow';

function makeChange(id: string, overrides: Partial<TrackedChangeSummary> = {}): TrackedChangeSummary {
  return {
    changeId: id,
    anchorId: `p_${id}`,
    locationLabel: `p_${id}`,
    kind: 'edit',
    author: 'Asystent',
    date: '2026-12-08T10:00:00Z',
    oldText: '14 dni',
    newText: '21 dni',
    reason: 'Wydłużenie terminu płatności.',
    legalBasis: [],
    needsVerification: false,
    detectedCitations: [],
    verifications: [],
    ...overrides,
  };
}

function makeComment(id: string, overrides: Partial<CommentThread> = {}): CommentThread {
  return {
    id,
    anchorId: 'p_002',
    quote: 'kara umowna',
    author: 'Recenzent Testowy',
    initials: 'RT',
    date: '2026-12-08T10:00:00Z',
    body: 'Czy 10% to właściwa wysokość kary?',
    category: 'question',
    resolved: false,
    replies: [],
    ...overrides,
  };
}

function makeFinding(id: string, overrides: Partial<LegalAuditFinding> = {}): LegalAuditFinding {
  return {
    id,
    category: 'citations',
    severity: 'warning',
    title: 'Cytowanie prawne: art. 488 § 1 k.c.',
    description: 'do sprawdzenia: nic nie sprawdzono',
    anchorId: 'p_004',
    locationLabel: 'p_004',
    excerpt: 'Termin płatności',
    needsVerification: true,
    ...overrides,
  };
}

test('pickNextChangeAfterDecision advances in document order, wraps at end, and returns null when empty', () => {
  const c1 = makeChange('1');
  const c2 = makeChange('2');
  const c3 = makeChange('3');
  const before = [c1, c2, c3];

  // Decide first -> picks second
  assert.equal(pickNextChangeAfterDecision(before, '1', [c2, c3])?.changeId, '2');

  // Decide middle -> picks third
  assert.equal(pickNextChangeAfterDecision(before, '2', [c1, c3])?.changeId, '3');

  // Decide last while earlier remain -> wraps to first remaining open change
  assert.equal(pickNextChangeAfterDecision(before, '3', [c1, c2])?.changeId, '1');

  // Decide last remaining -> null (shows existing empty state)
  assert.equal(pickNextChangeAfterDecision([c1], '1', []), null);

  // Re-indexed IDs after reload -> picks item now at decidedIndex
  const c1Reindexed = makeChange('new_1');
  const c3Reindexed = makeChange('new_3');
  assert.equal(
    pickNextChangeAfterDecision(before, '2', [c1Reindexed, c3Reindexed])?.changeId,
    'new_3',
  );
});

test('stepSelectedChange moves forward and backward with wrap-around', () => {
  const list = [makeChange('1'), makeChange('2'), makeChange('3')];
  assert.equal(stepSelectedChange(list, null, 'next')?.changeId, '1');
  assert.equal(stepSelectedChange(list, null, 'prev')?.changeId, '3');
  assert.equal(stepSelectedChange(list, '1', 'next')?.changeId, '2');
  assert.equal(stepSelectedChange(list, '3', 'next')?.changeId, '1');
  assert.equal(stepSelectedChange(list, '1', 'prev')?.changeId, '3');
  assert.equal(stepSelectedChange([], null, 'next'), null);
});

test('auto-advance preference defaults to true and safely handles localStorage errors', () => {
  const mem = new Map<string, string>();
  const storage = {
    getItem: (k: string) => mem.get(k) ?? null,
    setItem: (k: string, v: string) => { mem.set(k, v); },
  };
  assert.equal(readAutoAdvancePref(storage), true);
  writeAutoAdvancePref(false, storage);
  assert.equal(mem.get(AUTO_ADVANCE_STORAGE_KEY), 'false');
  assert.equal(readAutoAdvancePref(storage), false);
  writeAutoAdvancePref(true, storage);
  assert.equal(readAutoAdvancePref(storage), true);

  const brokenStorage = {
    getItem: () => { throw new Error('SecurityError'); },
    setItem: () => { throw new Error('QuotaExceededError'); },
  };
  assert.equal(readAutoAdvancePref(brokenStorage), true);
  assert.doesNotThrow(() => writeAutoAdvancePref(false, brokenStorage));
});

test('shortcut guard blocks typing in inputs, textareas, selects, contenteditable, and ProseMirror', () => {
  const baseCtx = {
    activeElement: null,
    modalOpen: false,
    shortcutsHelpOpen: false,
    sidebarOpen: true,
    activeTab: 'changes' as const,
  };

  const fakeEl = (
    tagName: string,
    opts: { isContentEditable?: boolean; role?: string; closestMatches?: boolean } = {},
  ) => ({
    tagName,
    isContentEditable: opts.isContentEditable ?? false,
    getAttribute: (name: string) => {
      if (name === 'role') return opts.role ?? null;
      if (name === 'contenteditable') return opts.isContentEditable ? 'true' : null;
      return null;
    },
    closest: () => (opts.closestMatches ? {} : null),
  });

  const inputEl = fakeEl('INPUT');
  const textareaEl = fakeEl('TEXTAREA');
  const selectEl = fakeEl('SELECT');
  const proseMirrorChild = fakeEl('P', { closestMatches: true });
  const editableDiv = fakeEl('DIV', { isContentEditable: true });
  const textboxDiv = fakeEl('DIV', { role: 'textbox' });
  const panelButton = fakeEl('BUTTON');

  // Editable targets must be blocked
  for (const el of [inputEl, textareaEl, selectEl, proseMirrorChild, editableDiv, textboxDiv]) {
    assert.equal(isEditableTarget(el as unknown as EventTarget, null), true);
    assert.equal(resolveReviewShortcut({ key: 'a', target: el as unknown as EventTarget }, baseCtx), null);
    assert.equal(resolveReviewShortcut({ key: 'j', target: el as unknown as EventTarget }, baseCtx), null);
    assert.equal(resolveReviewShortcut({ key: '?', target: el as unknown as EventTarget }, baseCtx), null);
    // Also blocked when activeElement is editable even if event.target is body
    assert.equal(
      resolveReviewShortcut(
        { key: 'a', target: fakeEl('BODY') as unknown as EventTarget },
        { ...baseCtx, activeElement: el as unknown as Element },
      ),
      null,
    );
  }

  // Modifiers (Ctrl, Meta, Alt / AltGr) and IME composition must be blocked
  assert.equal(resolveReviewShortcut({ key: 'a', ctrlKey: true, target: panelButton as unknown as EventTarget }, baseCtx), null);
  assert.equal(resolveReviewShortcut({ key: 'a', metaKey: true, target: panelButton as unknown as EventTarget }, baseCtx), null);
  assert.equal(resolveReviewShortcut({ key: 'a', altKey: true, target: panelButton as unknown as EventTarget }, baseCtx), null);
  assert.equal(resolveReviewShortcut({ key: 'a', isComposing: true, target: panelButton as unknown as EventTarget }, baseCtx), null);
  assert.equal(resolveReviewShortcut({ key: 'a', repeat: true, target: panelButton as unknown as EventTarget }, baseCtx), null);

  // Another modal open blocks all shortcuts
  assert.equal(
    resolveReviewShortcut({ key: 'a', target: panelButton as unknown as EventTarget }, { ...baseCtx, modalOpen: true }),
    null,
  );
  assert.equal(
    resolveReviewShortcut({ key: '?', target: panelButton as unknown as EventTarget }, { ...baseCtx, modalOpen: true }),
    null,
  );

  // Audit tab or closed sidebar blocks J/K/A/R, still allows ?
  assert.equal(
    resolveReviewShortcut({ key: 'a', target: panelButton as unknown as EventTarget }, { ...baseCtx, activeTab: 'audit' }),
    null,
  );
  assert.equal(
    resolveReviewShortcut({ key: '?', target: panelButton as unknown as EventTarget }, { ...baseCtx, activeTab: 'audit' }),
    'help',
  );
  assert.equal(
    resolveReviewShortcut({ key: 'j', target: panelButton as unknown as EventTarget }, { ...baseCtx, sidebarOpen: false }),
    null,
  );

  // Non-editable panel button allows review shortcuts (both lower and upper case)
  assert.equal(resolveReviewShortcut({ key: 'j', target: panelButton as unknown as EventTarget }, baseCtx), 'next');
  assert.equal(resolveReviewShortcut({ key: 'K', shiftKey: true, target: panelButton as unknown as EventTarget }, baseCtx), 'prev');
  assert.equal(resolveReviewShortcut({ key: 'a', target: panelButton as unknown as EventTarget }, baseCtx), 'accept');
  assert.equal(resolveReviewShortcut({ key: 'A', shiftKey: true, target: panelButton as unknown as EventTarget }, baseCtx), 'accept');
  assert.equal(resolveReviewShortcut({ key: 'r', target: panelButton as unknown as EventTarget }, baseCtx), 'reject');
  assert.equal(resolveReviewShortcut({ key: '?', shiftKey: true, target: panelButton as unknown as EventTarget }, baseCtx), 'help');
});

test('search, author filter, and Do sprawdzenia filter work across changes, comments, and audit findings', () => {
  const changes = [
    makeChange('1', { author: 'Asystent', oldText: '14 dni', newText: '21 dni', reason: 'Termin zapłaty faktury' }),
    makeChange('2', { author: 'Jan Kowalski', oldText: '5%', newText: '10%', reason: 'Kara umowna', needsVerification: false }),
    makeChange('3', { author: 'Jan Kowalski', oldText: 'sąd', newText: 'sąd gospodarczy', needsVerification: true }),
  ];

  const comments = [
    makeComment('cm1', { author: 'Recenzent Testowy', body: 'Czy 10% to właściwa wysokość kary?', resolved: false }),
    makeComment('cm2', { author: 'Asystent', body: 'Doprecyzować odbiór dzieła.', resolved: false }),
    makeComment('cm3', { author: 'Asystent', body: 'Stara uwaga już zamknięta.', resolved: true }),
    makeComment('cm4', {
      author: 'Anna Nowak',
      body: 'Pytanie o gwarancję.',
      resolved: false,
      replies: [
        { id: 'r1', author: 'Jan Kowalski', initials: 'JK', date: '2026-12-08T11:00:00Z', body: 'Odpowiedź o rękojmi.' },
      ],
    }),
  ];

  const findings = [
    makeFinding('f1', { severity: 'warning', needsVerification: true, title: 'Cytowanie: art. 488 k.c.' }),
    makeFinding('f2', { severity: 'error', needsVerification: false, title: 'Błędne odesłanie do § 9' }),
    makeFinding('f3', { severity: 'info', needsVerification: false, isAutoNumberedUnchecked: true, title: 'Odesłanie automatyczne' }),
    makeFinding('f4', { severity: 'info', needsVerification: false, isAutoNumberedUnchecked: false, title: 'Cytowanie zweryfikowane' }),
  ];

  // Authors list puts Asystent first and includes reply authors
  assert.deepEqual(collectReviewAuthors(changes, comments), [
    'Asystent',
    'Anna Nowak',
    'Jan Kowalski',
    'Recenzent Testowy',
  ]);

  // Text search across changes (Polish case-insensitive)
  const searchChanges = filterTrackedChanges(changes, { scope: 'all', author: '', query: 'Faktury' });
  assert.deepEqual(searchChanges.map((c) => c.changeId), ['1']);

  // Author filter on changes
  const byJan = filterTrackedChanges(changes, { scope: 'all', author: 'Jan Kowalski', query: '' });
  assert.deepEqual(byJan.map((c) => c.changeId), ['2', '3']);

  // Text search across comments (matches reply text too)
  const searchComments = filterCommentThreads(comments, { scope: 'all', author: '', query: 'rękojmi' });
  assert.deepEqual(searchComments.map((c) => c.id), ['cm4']);

  // Author filter on comments (matches thread author or reply author)
  const commentsByJan = filterCommentThreads(comments, { scope: 'all', author: 'Jan Kowalski', query: '' });
  assert.deepEqual(commentsByJan.map((c) => c.id), ['cm4']);

  // "Asystent" scope filters comments too (no counterparty comments leaking under Asystent)
  const assistantComments = filterCommentThreads(comments, { scope: 'assistant', author: '', query: '' });
  assert.deepEqual(assistantComments.map((c) => c.id), ['cm2', 'cm3']);

  // Foreign author filter isolates counterparty changes & comments
  const foreignChanges = filterTrackedChanges(changes, {
    scope: 'all',
    author: FOREIGN_AUTHOR_FILTER,
    query: '',
    ownAuthors: new Set(['Asystent']),
  });
  assert.deepEqual(foreignChanges.map((c) => c.changeId), ['2', '3']);

  // "Do sprawdzenia" (Uwaga) filter: strictly flagged/blocked changes and flagged unresolved comments (no unflagged Asystent or audit leaks)
  const attentionChanges = filterTrackedChanges(changes, { scope: 'needs_attention', author: '', query: '' });
  assert.deepEqual(attentionChanges.map((c) => c.changeId), ['3']);

  const flaggedComments = [
    ...comments,
    makeComment('cm5', { author: 'Asystent', body: 'Zob. art. 471 k.c.', resolved: false, needsVerification: true }),
  ];
  const attentionComments = filterCommentThreads(flaggedComments, { scope: 'needs_attention', author: '', query: '' });
  assert.deepEqual(attentionComments.map((c) => c.id), ['cm5']);

  // Actionable audit findings: errors and warnings only (excludes auto-numbered info and verified info)
  assert.equal(isAuditFindingNeedsAttention(findings[0]), true);
  assert.equal(isAuditFindingNeedsAttention(findings[1]), true);
  assert.equal(isAuditFindingNeedsAttention(findings[2]), false);
  assert.equal(isAuditFindingNeedsAttention(findings[3]), false);

  const attentionAudit = filterAuditFindings(findings, { onlyNeedsAttention: true, query: '' });
  assert.deepEqual(attentionAudit.map((f) => f.id), ['f1', 'f2']);

  // Deterministic per-change classifier: empty marks & whitespace are technical; punctuation stays substantive
  assert.deepEqual(
    classifyChangeSignal(makeChange('t1', { author: 'Jan', oldText: '', newText: '', reason: '' })),
    { visualKind: 'technical', signalKind: 'empty_mark' },
  );
  assert.deepEqual(
    classifyChangeSignal(makeChange('t2', { author: 'Jan', oldText: 'a  b', newText: 'a b', reason: '' })),
    { visualKind: 'technical', signalKind: 'whitespace' },
  );
  assert.deepEqual(
    classifyChangeSignal(makeChange('t3', { author: 'Jan', oldText: ',', newText: ';', reason: '' })),
    { visualKind: 'substantive', signalKind: 'text' },
  );
  assert.deepEqual(
    classifyChangeSignal(makeChange('t4', { author: 'Jan', oldText: '14 dni', newText: '7 dni', reason: '' })),
    { visualKind: 'substantive', signalKind: 'numeric' },
  );
  assert.deepEqual(
    classifyChangeSignal(makeChange('t5', { author: 'Jan', oldText: 'może', newText: 'musi', reason: '' })),
    { visualKind: 'substantive', signalKind: 'negation_modality' },
  );

  // Paragraph grouping & smart default scope
  const grouped = groupChangesByParagraph([
    makeChange('g1', { anchorId: 'p_001' }),
    makeChange('g2', { anchorId: 'p_001' }),
    makeChange('g3', { anchorId: 'p_002' }),
  ]);
  assert.deepEqual(grouped.map((g) => g.changes.map((c) => c.changeId)), [['g1', 'g2'], ['g3']]);
  assert.equal(pickDefaultReviewScope([makeChange('c1', { author: 'Kontrahent' })], []), 'all');
  assert.equal(pickDefaultReviewScope([makeChange('c2', { author: 'Asystent' })], []), 'assistant');
});

test('InspectorPanel keeps Uwaga strictly free of Audyt leakage and shows actionable Audyt badge', () => {
  const noop = () => undefined;
  const baseProps = {
    trackedChanges: [makeChange('1', { needsVerification: true }), makeChange('2', { needsVerification: false })],
    comments: [makeComment('cm1', { author: 'Asystent', body: 'Sprawdź klauzulę poufności.', needsVerification: true })],
    audit: {
      docId: 'doc_1',
      docRevision: 1,
      generatedAt: '2026-12-08T10:00:00Z',
      checksRun: ['citations'] as Array<'citations'>,
      crossRefSummary: {
        totalReferencesFound: 0,
        checkedReferences: 0,
        brokenReferences: 0,
        uncheckedReferences: 0,
        uncheckedAutoNumberedCount: 0,
        summarySentence: 'Nie znaleziono odesłań.',
      },
      summary: { total: 2, definitions: 0, crossRefs: 0, citations: 2, openVerificationFlags: 1, errors: 0, warnings: 1, info: 1, actionable: 1 },
      findings: [
        makeFinding('f1', { severity: 'warning' }),
        makeFinding('f2', { severity: 'info', needsVerification: false, title: 'Informacja poboczna' }),
      ],
    },
    activeTab: 'changes' as const,
    activeChangeId: '1',
    isAuditing: false,
    reviewScope: 'needs_attention' as const,
    onChangeTab: noop,
    onJumpToAnchor: noop,
    onAcceptChange: noop,
    onRejectChange: noop,
    onAcceptAllAi: noop,
    onRunAudit: noop,
    onResolveComment: noop,
    onOpenShortcutsHelp: noop,
  };

  // Default calm render: Uwaga counts ONLY flagged change + flagged comment (2), NEVER audit findings; Audyt badge counts actionable only (1)
  const html = renderToStaticMarkup(createElement(InspectorPanel, baseProps));
  assert.ok(html.includes('data-testid="inspector-filter-toggle"'));
  assert.ok(html.includes('data-testid="inspector-more-btn"'));
  assert.ok(html.includes('aria-label="Do sprawdzenia (2)"'), html);
  assert.ok(html.includes('aria-label="Audyt prawniczy (1)"'), html);
  assert.ok(!html.includes('data-testid="attention-audit-section"'), 'Zmiany must NEVER render audit rows');

  // When a search or author filter is active, the filter drawer renders search input and author selector automatically
  const filteredHtml = renderToStaticMarkup(createElement(InspectorPanel, { ...baseProps, reviewSearch: 'termin' }));
  assert.ok(filteredHtml.includes('data-testid="review-search-input"'));
  assert.ok(filteredHtml.includes('data-testid="review-author-filter"'));
  assert.ok(filteredHtml.includes('data-testid="inspector-filter-active-dot"'));

  // Grok P1-1: Zmiany search query NEVER secretly empties Audyt cards while search bar is hidden on Audyt tab
  const auditWithZmianySearch = renderToStaticMarkup(
    createElement(InspectorPanel, { ...baseProps, activeTab: 'audit', reviewSearch: 'qqqxqznomatch' }),
  );
  assert.ok(auditWithZmianySearch.includes('data-audit-finding-id="f1"'), 'Audyt finding must remain visible');

  // Grok P1-2: orderChangesForVisualReview keeps substantive edits first, technical edits at tail (monotonic J/K)
  const ordered = orderChangesForVisualReview([
    makeChange('s1', { author: 'Kontrahent', oldText: '14 dni', newText: '7 dni', reason: '' }),
    makeChange('t1', { author: 'Kontrahent', oldText: 'a  b', newText: 'a b', reason: '' }),
    makeChange('s2', { author: 'Kontrahent', oldText: 'może', newText: 'musi', reason: '' }),
    makeChange('t2', { author: 'Kontrahent', oldText: '', newText: '', reason: '' }),
  ]);
  assert.deepEqual(ordered.map((c) => c.changeId), ['s1', 's2', 't1', 't2']);

  // Grok P1-3: Asystent scope comment header shows visible subset (1 z 2), never total open count across foreign threads
  const assistantCommentsHtml = renderToStaticMarkup(
    createElement(InspectorPanel, {
      ...baseProps,
      reviewScope: 'assistant',
      comments: [
        makeComment('cm_ai', { author: 'Asystent', body: 'Uwaga AI' }),
        makeComment('cm_other', { author: 'Kontrahent', body: 'Uwaga drugiej strony' }),
      ],
    }),
  );
  assert.ok(assistantCommentsHtml.includes('Komentarze (1 z 2)'), assistantCommentsHtml);

  // Grok P2-1: Polish pluralization in review-mode typography note (2 uwagi, 1 uwagę, 5 uwag)
  for (const [count, expected] of [
    [1, '1 uwagę typograficzną'],
    [2, '2 uwagi typograficzne'],
    [5, '5 uwag typograficznych'],
  ] as const) {
    const noteHtml = renderToStaticMarkup(
      createElement(InspectorPanel, {
        ...baseProps,
        activeTab: 'audit',
        audit: {
          ...baseProps.audit,
          mode: 'review',
          summary: { ...baseProps.audit.summary, reviewSuppressed: count },
        },
      }),
    );
    assert.ok(noteHtml.includes(expected), `expected "${expected}" for reviewSuppressed=${count}`);
  }
});
