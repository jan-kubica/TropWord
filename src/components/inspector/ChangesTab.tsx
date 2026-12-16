import { humanLocationLabel, useAnchorLabeler } from '../para-label';
import type { RefObject } from 'react';
import { ArrowUpRight, CheckCheck, Scale } from 'lucide-react';
import type { LegalAuditFinding, CommentThread, TrackedChangeSummary } from '../../core/types';
import type { ReviewScope } from '../review-flow';
import { ChangeCard } from './ChangeCard';
import { CommentsSummary } from './CommentsSummary';
import { HandoffSteps } from './HandoffSteps';
import { describeRemainingChanges, type ReviewHandoffExportInfo } from './inspector-format';
import { ScopeFilterRow, SearchFilterDrawer } from './InspectorTabsHeader';

interface ChangesTabProps {
  scope: ReviewScope;
  trackedChanges: TrackedChangeSummary[];
  visibleChanges: TrackedChangeSummary[];
  assistantChanges: TrackedChangeSummary[];
  eligibleAssistantIds: string[];
  attentionTotalCount: number;
  activeChangeId: string | null;
  activeChangeIndex: number;
  activeChange: TrackedChangeSummary | null;
  editorHasFocus: boolean;
  comments: CommentThread[];
  visibleComments: CommentThread[];
  openCommentsCount: number;
  visibleAttentionAuditFindings: LegalAuditFinding[];
  hasTextOrAuthorFilter: boolean;
  isFilterDrawerOpen: boolean;
  isAcceptingAllAi: boolean;
  auditTotalCount: number;
  auditPreSendCount: number;
  exportInfo?: ReviewHandoffExportInfo;
  handoffExportNotices: readonly string[];
  lostInternalMarks?: Array<{ stableId: string; preview: string }>;
  lawyerAuthor?: string;
  confirmedAuthorAliases?: readonly string[];
  scrollContainerRef: RefObject<HTMLDivElement | null>;
  // filter drawer
  searchInputRef: RefObject<HTMLInputElement | null>;
  search: string;
  onSetSearch: (query: string) => void;
  onCloseFilterDrawer: () => void;
  authorMenuRef: RefObject<HTMLDivElement | null>;
  author: string;
  authorMenuOpen: boolean;
  onToggleAuthorMenu: () => void;
  onCloseAuthorMenu: () => void;
  availableAuthors: readonly string[];
  onSetAuthor: (author: string) => void;
  onClearFilters: () => void;
  onSetScope: (scope: ReviewScope) => void;
  onOpenAuditFromHandoff: () => void;
  onOpenExportModal?: () => void;
  onStepChange?: (direction: 'next' | 'prev') => void;
  onChangeTab: (tab: 'changes' | 'audit') => void;
  onJumpToAnchor: (anchorId: string, changeId?: string) => void;
  onAcceptChange: (changeId: string) => void;
  onRejectChange: (changeId: string) => void;
  onAcceptAllAi: (changeIds: string[]) => void;
  onResolveComment: (commentId: string, resolved: boolean) => void;
  onReplyComment?: (commentId: string, body: string) => Promise<void | boolean>;
  onDeleteAssistantThread?: (comment: CommentThread) => void;
  onSetCommentInternal?: (commentId: string, internal: boolean) => void;
}

/** Changes tab body: scope row, filter drawer, change cards, comments, bulk-accept footer. */
export function ChangesTab({
  scope,
  trackedChanges,
  visibleChanges,
  assistantChanges,
  eligibleAssistantIds,
  attentionTotalCount,
  activeChangeId,
  activeChangeIndex,
  activeChange,
  editorHasFocus,
  comments,
  visibleComments,
  openCommentsCount,
  visibleAttentionAuditFindings,
  hasTextOrAuthorFilter,
  isFilterDrawerOpen,
  isAcceptingAllAi,
  auditTotalCount,
  auditPreSendCount,
  exportInfo,
  handoffExportNotices,
  lostInternalMarks,
  lawyerAuthor,
  confirmedAuthorAliases,
  scrollContainerRef,
  searchInputRef,
  search,
  onSetSearch,
  onCloseFilterDrawer,
  authorMenuRef,
  author,
  authorMenuOpen,
  onToggleAuthorMenu,
  onCloseAuthorMenu,
  availableAuthors,
  onSetAuthor,
  onClearFilters,
  onSetScope,
  onOpenAuditFromHandoff,
  onOpenExportModal,
  onStepChange,
  onChangeTab,
  onJumpToAnchor,
  onAcceptChange,
  onRejectChange,
  onAcceptAllAi,
  onResolveComment,
  onReplyComment,
  onDeleteAssistantThread,
  onSetCommentInternal,
}: ChangesTabProps) {
  const anchorLabel = useAnchorLabeler();
  const ownRemainingCount = trackedChanges.filter(
    (change) =>
      change.author === 'Asystent' ||
      (Boolean(lawyerAuthor) && change.author === lawyerAuthor) ||
      Boolean(confirmedAuthorAliases?.includes(change.author)),
  ).length;
  return (
        <div role="tabpanel" className="flex-1 flex flex-col overflow-hidden">
          <ScopeFilterRow
            scope={scope}
            assistantCount={assistantChanges.length}
            attentionTotalCount={attentionTotalCount}
            trackedChangesCount={trackedChanges.length}
            visibleChangesCount={visibleChanges.length}
            activeChangeIndex={activeChangeIndex}
            onSetScope={onSetScope}
            onStepChange={onStepChange}
          />

          {/* Collapsible Filter Drawer (Search + Author) */}
          {isFilterDrawerOpen && (
            <SearchFilterDrawer
              searchInputRef={searchInputRef}
              search={search}
              onSetSearch={onSetSearch}
              onCloseDrawer={onCloseFilterDrawer}
              authorMenuRef={authorMenuRef}
              author={author}
              authorMenuOpen={authorMenuOpen}
              onToggleAuthorMenu={onToggleAuthorMenu}
              onCloseAuthorMenu={onCloseAuthorMenu}
              availableAuthors={availableAuthors}
              onSetAuthor={onSetAuthor}
              hasTextOrAuthorFilter={hasTextOrAuthorFilter}
              onClearFilters={onClearFilters}
            />
          )}

          {/* Screen-reader status for active change selection */}
          <div className="sr-only" aria-live="polite" aria-atomic="true">
            {activeChange
              ? `Wybrana zmiana ${activeChangeIndex + 1} z ${visibleChanges.length}: ${humanLocationLabel(activeChange.locationLabel, activeChange.anchorId, anchorLabel)}, ${activeChange.author}.`
              : ''}
          </div>


          <div ref={scrollContainerRef} className="flex-1 overflow-y-auto px-2.5 py-2 space-y-2">
            {/* Pinned lostInternalMarks alert at TOP of Changes stream so export blockers are never buried */}
            {lostInternalMarks && lostInternalMarks.length > 0 && onSetCommentInternal && (
              <div
                id="lost-internal-marks"
                role="alert"
                className="p-3 bg-gap-soft border border-gap-strong rounded-ui space-y-2 text-label"
              >
                <p className="font-medium text-gap flex items-start gap-2">
                  <span className="trop-dot bg-gap-dot mt-1.5" aria-hidden="true" />
                  <span>{`Nie znaleziono w pliku komentarzy oznaczonych jako wewnętrzne (liczba: ${lostInternalMarks.length}). Eksport dla drugiej strony jest zablokowany, dopóki nie zdejmiesz starego oznaczenia i nie oznaczysz komentarza jeszcze raz.`}</span>
                </p>
                {lostInternalMarks.map((mark) => (
                  <div key={mark.stableId} className="flex items-center justify-between gap-3">
                    <span className="text-muted truncate">{`„${mark.preview || '(bez tekstu)'}”`}</span>
                    <button
                      type="button"
                      onClick={() => onSetCommentInternal(mark.stableId, false)}
                      className="text-ink font-medium hover:underline shrink-0"
                    >
                      Zdejmij oznaczenie
                    </button>
                  </div>
                ))}
              </div>
            )}

            {visibleChanges.length === 0 ? (
              hasTextOrAuthorFilter ? (
                <div className="px-4 py-8 text-center space-y-2">
                  <p className="text-ui font-medium text-heading">
                    Brak zmian pasujących do filtrów
                  </p>
                  <p className="text-label text-muted leading-relaxed">
                    Zmień szukaną frazę albo wybór autora, aby zobaczyć pozostałe zmiany.
                  </p>
                  <button
                    type="button"
                    onClick={onClearFilters}
                    className="px-2.5 py-1 text-meta font-medium action-secondary transition-colors"
                  >
                    Wyczyść filtry
                  </button>
                </div>
              ) : scope === 'assistant' ? (
                <HandoffSteps
                  trackedChangesCount={trackedChanges.length}
                  ownChangesCount={ownRemainingCount}
                  auditTotalCount={auditTotalCount}
                  auditPreSendCount={auditPreSendCount}
                  exportInfo={exportInfo}
                  handoffExportNotices={handoffExportNotices}
                  onShowAll={() => onSetScope('all')}
                  onOpenAudit={onOpenAuditFromHandoff}
                  onOpenExportModal={onOpenExportModal}
                />
              ) : scope === 'needs_attention' && visibleAttentionAuditFindings.length > 0 ? (
                <div className="px-4 py-5 text-center space-y-1">
                  <p className="text-label font-medium text-heading">
                    Brak otwartych propozycji zmian do sprawdzenia
                  </p>
                  <p className="text-meta text-muted leading-relaxed">
                    Poniżej pozostały nierozstrzygnięte uwagi audytu prawniczego.
                  </p>
                </div>
              ) : (
                <div className="px-4 py-10 text-center space-y-2">
                  <p className="text-ui font-medium text-heading">
                    {trackedChanges.length > 0 ? 'Brak otwartych zmian Asystenta' : 'Brak otwartych propozycji zmian'}
                  </p>
                  <p className="text-label text-muted leading-relaxed">
                    {trackedChanges.length > 0
                      ? describeRemainingChanges({ own: ownRemainingCount, foreign: trackedChanges.length - ownRemainingCount }).hint
                      : 'Wszystkie zmiany zostały rozstrzygnięte albo nowa propozycja jeszcze nie wpłynęła.'}
                  </p>
                </div>
              )
            ) : (
              visibleChanges.map((change) => (
                <ChangeCard
                  key={change.changeId}
                  change={change}
                  isSelected={activeChangeId === change.changeId}
                  editorHasFocus={editorHasFocus}
                  onJumpToAnchor={onJumpToAnchor}
                  onAcceptChange={onAcceptChange}
                  onRejectChange={onRejectChange}
                />
              ))
            )}

            {/* Open Comments Summary inside Changes tab */}
            {comments.length > 0 && (
              <CommentsSummary
                comments={comments}
                visibleComments={visibleComments}
                openCommentsCount={openCommentsCount}
                hasTextOrAuthorFilter={hasTextOrAuthorFilter}
                scope={scope}
                lawyerAuthor={lawyerAuthor}
                confirmedAuthorAliases={confirmedAuthorAliases}
                onJumpToAnchor={onJumpToAnchor}
                onResolveComment={onResolveComment}
                onReplyComment={onReplyComment}
                onDeleteAssistantThread={onDeleteAssistantThread}
                onSetCommentInternal={onSetCommentInternal}
              />
            )}

            {/* Unhandled audit findings inside "Do sprawdzenia" scope */}
            {scope === 'needs_attention' && visibleAttentionAuditFindings.length > 0 && (
              <div data-testid="attention-audit-section" className="pt-2 space-y-2">
                <div className="px-1 flex items-center justify-between gap-2">
                  <span className="text-meta font-medium text-heading flex items-center gap-1.5">
                    <Scale className="w-3.5 h-3.5 text-muted" aria-hidden="true" />
                    <span>Uwagi audytu do sprawdzenia ({visibleAttentionAuditFindings.length})</span>
                  </span>
                  <button
                    type="button"
                    onClick={() => onChangeTab('audit')}
                    className="text-meta font-medium text-ink hover:underline shrink-0"
                  >
                    Otwórz audyt
                  </button>
                </div>
                <div className="space-y-1.5">
                  {visibleAttentionAuditFindings.map((finding) => {
                    const isGap = Boolean(finding.isAutoNumberedUnchecked) || finding.id.startsWith('def_undef_');
                    const isProblem = !isGap && finding.severity === 'error';
                    const dotClass = isGap ? 'bg-gap-dot' : isProblem ? 'bg-danger-dot' : 'bg-check-dot';
                    return (
                      <button
                        key={finding.id}
                        type="button"
                        data-attention-finding-id={finding.id}
                        onClick={() => onJumpToAnchor(finding.anchorId)}
                        className="w-full text-left p-2.5 bg-card hover:bg-selected border border-rule rounded-ui text-label space-y-1 transition-colors block"
                      >
                        <div className="flex items-center justify-between gap-2 text-meta">
                          <span className="inline-flex items-center gap-1.5 min-w-0">
                            <span className={`trop-dot ${dotClass}`} aria-hidden="true" />
                            <span className="font-mono text-muted truncate" title={humanLocationLabel(finding.locationLabel, finding.anchorId, anchorLabel)} data-anchor-id={finding.anchorId}>{humanLocationLabel(finding.locationLabel, finding.anchorId, anchorLabel)}</span>
                          </span>
                          <ArrowUpRight className="w-3.5 h-3.5 text-muted shrink-0" aria-hidden="true" />
                        </div>
                        <p className="font-medium text-heading leading-snug">{finding.title}</p>
                        <p className="text-meta text-muted leading-relaxed line-clamp-2">{finding.description}</p>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>

          {/* Sticky bottom footer bar for Bulk Assistant Accept (rendered only when eligibleAssistantIds > 0) */}
          {eligibleAssistantIds.length > 0 && (
            <div
              data-testid="bulk-accept-footer"
              className="shrink-0 px-3 py-2 bg-bar border-t border-rule"
            >
              <button
                type="button"
                onClick={() => onAcceptAllAi(eligibleAssistantIds)}
                disabled={isAcceptingAllAi}
                title="Zmiany oznaczone jako „do sprawdzenia” rozstrzygnij osobno."
                className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-meta font-medium action-secondary transition-colors whitespace-nowrap"
              >
                <CheckCheck className="w-3.5 h-3.5 text-confirm shrink-0" aria-hidden="true" />
                <span>Przyjmij zmiany Asystenta ({eligibleAssistantIds.length})</span>
              </button>
              {assistantChanges.length > eligibleAssistantIds.length && (
                <p
                  data-testid="bulk-accept-caption"
                  className="mt-1 text-center text-[11px] leading-4 text-muted tabular-nums"
                >
                  {eligibleAssistantIds.length} z {assistantChanges.length} gotowych ·{' '}
                  {assistantChanges.length - eligibleAssistantIds.length} wymaga ręcznej decyzji
                </p>
              )}
            </div>
          )}
        </div>
  );
}
