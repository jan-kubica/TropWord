import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { isChangeActionAvailable, type CommentThread, type TrackedChangeSummary } from '../core/types';
import {
  filterTrackedChanges,
  orderChangesForVisualReview,
  pickDefaultReviewScope,
  pickNextChangeAfterDecision,
  readAutoAdvancePref,
  resolveReviewShortcut,
  stepSelectedChange,
  writeAutoAdvancePref,
  type ReviewScope,
} from './review-flow';

interface UseReviewFlowOptions {
  docId: string | null;
  trackedChanges: TrackedChangeSummary[];
  comments?: CommentThread[];
  ownAuthors?: ReadonlySet<string>;
  activeChangeId: string | null;
  setActiveChangeId: (changeId: string | null) => void;
  sidebarOpen: boolean;
  inspectorTab: 'changes' | 'audit';
  otherModalOpen: boolean;
  isAcceptingAllAi: boolean;
  onJumpToAnchor: (anchorId: string, changeId?: string, options?: { silent?: boolean }) => void;
  onAcceptChange: (changeId: string) => Promise<void> | void;
  onRejectChange: (changeId: string) => Promise<void> | void;
  onNotify: (message: string, kind?: 'info' | 'error') => void;
}

export function useReviewFlow({
  docId,
  trackedChanges,
  comments = [],
  ownAuthors,
  activeChangeId,
  setActiveChangeId,
  sidebarOpen,
  inspectorTab,
  otherModalOpen,
  isAcceptingAllAi,
  onJumpToAnchor,
  onAcceptChange,
  onRejectChange,
  onNotify,
}: UseReviewFlowOptions) {
  const [autoAdvance, setAutoAdvanceState] = useState<boolean>(() => readAutoAdvancePref());
  const [reviewScope, setReviewScope] = useState<ReviewScope>(() => pickDefaultReviewScope(trackedChanges, comments));
  const [reviewAuthor, setReviewAuthor] = useState<string>('');
  const [reviewSearch, setReviewSearch] = useState<string>('');
  const [showShortcutsHelp, setShowShortcutsHelp] = useState(false);

  const isResolvingRef = useRef(false);
  const pendingDecisionIdRef = useRef<string | null>(null);
  const initializedDocRef = useRef<string | null>(null);
  const scopeInitializedDocRef = useRef<string | null>(null);
  const suppressedAutoSelectRef = useRef(false);

  const setAutoAdvance = useCallback((next: boolean) => {
    setAutoAdvanceState(next);
    writeAutoAdvancePref(next);
  }, []);

  const visibleChanges = useMemo(
    () =>
      orderChangesForVisualReview(
        filterTrackedChanges(trackedChanges, {
          scope: reviewScope,
          author: reviewAuthor,
          query: reviewSearch,
          ownAuthors,
        }),
      ),
    [trackedChanges, reviewScope, reviewAuthor, reviewSearch, ownAuthors],
  );

  // Reset per-document selection and pick smart initial scope once per loaded document.
  useEffect(() => {
    initializedDocRef.current = null;
    scopeInitializedDocRef.current = null;
    suppressedAutoSelectRef.current = false;
    pendingDecisionIdRef.current = null;
  }, [docId]);

  useEffect(() => {
    if (!docId || scopeInitializedDocRef.current === docId) return;
    scopeInitializedDocRef.current = docId;
    setReviewScope(pickDefaultReviewScope(trackedChanges, comments));
    setReviewAuthor('');
    setReviewSearch('');
  }, [docId, trackedChanges, comments]);

  // Select the first visible change once per document load (without scrolling) so keyboard review (`A`/`R`/`J`/`K`)
  // acts on a clearly highlighted card right away. Never interferes with an in-flight decision or an explicit
  // non-advancing decision.
  useEffect(() => {
    if (!docId || pendingDecisionIdRef.current !== null) return;
    if (visibleChanges.length === 0) {
      if (activeChangeId !== null) setActiveChangeId(null);
      return;
    }
    const stillVisible = activeChangeId !== null && visibleChanges.some((c) => c.changeId === activeChangeId);
    if (stillVisible) {
      initializedDocRef.current = docId;
      return;
    }
    if (activeChangeId !== null && !stillVisible) {
      setActiveChangeId(visibleChanges[0].changeId);
      return;
    }
    if (initializedDocRef.current !== docId && !suppressedAutoSelectRef.current) {
      initializedDocRef.current = docId;
      setActiveChangeId(visibleChanges[0].changeId);
    }
  }, [docId, visibleChanges, activeChangeId, setActiveChangeId]);

  const handleSelectChange = useCallback(
    (change: TrackedChangeSummary | null, options?: { silent?: boolean }) => {
      if (!change) {
        setActiveChangeId(null);
        return;
      }
      suppressedAutoSelectRef.current = false;
      if (change.anchorId) {
        onJumpToAnchor(change.anchorId, change.changeId, options);
      } else {
        setActiveChangeId(change.changeId);
      }
    },
    [onJumpToAnchor, setActiveChangeId],
  );

  const beginChangeDecision = useCallback(
    (changeId: string) => {
      pendingDecisionIdRef.current = changeId;
      return [...visibleChanges];
    },
    [visibleChanges],
  );

  const cancelPendingDecision = useCallback(() => {
    pendingDecisionIdRef.current = null;
  }, []);

  const afterChangeDecision = useCallback(
    (
      decidedChangeId: string,
      status: 'applied' | 'rejected',
      beforeVisible: readonly TrackedChangeSummary[],
      updatedAllChanges: readonly TrackedChangeSummary[],
      options?: { skipAutoAdvance?: boolean },
    ) => {
      pendingDecisionIdRef.current = null;
      if (status !== 'applied') return;
      if (options?.skipAutoAdvance || !autoAdvance) {
        suppressedAutoSelectRef.current = true;
        if (activeChangeId === decidedChangeId) {
          setActiveChangeId(null);
        }
        return;
      }
      const afterVisible = orderChangesForVisualReview(
        filterTrackedChanges(updatedAllChanges, {
          scope: reviewScope,
          author: reviewAuthor,
          query: reviewSearch,
          ownAuthors,
        }),
      );
      const next = pickNextChangeAfterDecision(beforeVisible, decidedChangeId, afterVisible);
      handleSelectChange(next, { silent: true });
    },
    [autoAdvance, activeChangeId, setActiveChangeId, reviewScope, reviewAuthor, reviewSearch, ownAuthors, handleSelectChange],
  );

  const runDecision = useCallback(
    async (action: 'accept' | 'reject', changeId: string) => {
      if (isResolvingRef.current || isAcceptingAllAi) return;
      isResolvingRef.current = true;
      try {
        if (action === 'accept') {
          await onAcceptChange(changeId);
        } else {
          await onRejectChange(changeId);
        }
      } finally {
        isResolvingRef.current = false;
      }
    },
    [isAcceptingAllAi, onAcceptChange, onRejectChange],
  );

  const stepChange = useCallback(
    (direction: 'next' | 'prev') => {
      const target = stepSelectedChange(visibleChanges, activeChangeId, direction);
      if (target) handleSelectChange(target);
    },
    [visibleChanges, activeChangeId, handleSelectChange],
  );

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape' && showShortcutsHelp) {
        event.preventDefault();
        setShowShortcutsHelp(false);
        return;
      }

      const action = resolveReviewShortcut(event, {
        activeElement: document.activeElement,
        modalOpen: otherModalOpen,
        shortcutsHelpOpen: showShortcutsHelp,
        sidebarOpen,
        activeTab: inspectorTab,
      });
      if (!action) return;

      if (action === 'help') {
        event.preventDefault();
        setShowShortcutsHelp((open) => !open);
        return;
      }

      if (action === 'next' || action === 'prev') {
        if (visibleChanges.length === 0) return;
        event.preventDefault();
        stepChange(action);
        return;
      }

      if (action === 'accept' || action === 'reject') {
        if (!activeChangeId) return;
        const selected = visibleChanges.find((c) => c.changeId === activeChangeId);
        if (!selected) return;
        event.preventDefault();
        if (!isChangeActionAvailable(selected, action)) {
          if (selected.resolutionMessage) {
            onNotify(selected.resolutionMessage, 'error');
          }
          return;
        }
        void runDecision(action, selected.changeId);
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    showShortcutsHelp,
    otherModalOpen,
    sidebarOpen,
    inspectorTab,
    visibleChanges,
    activeChangeId,
    stepChange,
    runDecision,
    onNotify,
  ]);

  const handleScopeChange = useCallback((nextScope: ReviewScope) => {
    setReviewScope(nextScope);
    if (nextScope === 'assistant' || nextScope === 'all' || nextScope === 'needs_attention') {
      setReviewAuthor('');
    }
  }, []);

  const handleAuthorChange = useCallback((nextAuthor: string) => {
    setReviewAuthor(nextAuthor);
    if (nextAuthor && nextAuthor !== 'Asystent' && reviewScope === 'assistant') {
      setReviewScope('all');
    }
  }, [reviewScope]);

  const clearFilters = useCallback(() => {
    setReviewSearch('');
    setReviewAuthor('');
  }, []);

  const openShortcutsHelp = useCallback(() => setShowShortcutsHelp(true), []);
  const closeShortcutsHelp = useCallback(() => setShowShortcutsHelp(false), []);

  return {
    autoAdvance,
    setAutoAdvance,
    showShortcutsHelp,
    openShortcutsHelp,
    closeShortcutsHelp,
    beginChangeDecision,
    cancelPendingDecision,
    afterChangeDecision,
    inspectorProps: {
      reviewScope,
      onChangeReviewScope: handleScopeChange,
      reviewAuthor,
      onChangeReviewAuthor: handleAuthorChange,
      reviewSearch,
      onChangeReviewSearch: setReviewSearch,
      onClearReviewFilters: clearFilters,
      autoAdvance,
      onChangeAutoAdvance: setAutoAdvance,
      onOpenShortcutsHelp: openShortcutsHelp,
      onStepChange: stepChange,
    },
  };
}
