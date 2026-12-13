import type {
  CommentThread,
  LegalAuditFinding,
  TrackedChangeSummary,
} from '../core/types';

export type ReviewScope = 'assistant' | 'needs_attention' | 'all';

export type ReviewShortcutAction = 'next' | 'prev' | 'accept' | 'reject' | 'help';

export interface ReviewFilterOptions {
  scope: ReviewScope;
  author: string;
  query: string;
}

export interface KeyboardEventLike {
  key: string;
  ctrlKey?: boolean;
  metaKey?: boolean;
  altKey?: boolean;
  shiftKey?: boolean;
  isComposing?: boolean;
  defaultPrevented?: boolean;
  repeat?: boolean;
  target?: EventTarget | null;
}

export interface ReviewShortcutContext {
  activeElement?: Element | null;
  modalOpen: boolean;
  shortcutsHelpOpen: boolean;
  sidebarOpen: boolean;
  activeTab: 'changes' | 'audit';
}

export const AUTO_ADVANCE_STORAGE_KEY = 'lexdocx.review.autoAdvance';

export function readAutoAdvancePref(storage?: Pick<Storage, 'getItem'> | null): boolean {
  try {
    const store = storage === undefined ? (typeof window !== 'undefined' ? window.localStorage : null) : storage;
    if (!store) return true;
    const raw = store.getItem(AUTO_ADVANCE_STORAGE_KEY);
    if (raw === 'false' || raw === '0') return false;
    if (raw === 'true' || raw === '1') return true;
    return true;
  } catch {
    return true;
  }
}

export function writeAutoAdvancePref(
  enabled: boolean,
  storage?: Pick<Storage, 'setItem'> | null,
): void {
  try {
    const store = storage === undefined ? (typeof window !== 'undefined' ? window.localStorage : null) : storage;
    if (!store) return;
    store.setItem(AUTO_ADVANCE_STORAGE_KEY, enabled ? 'true' : 'false');
  } catch {
    // Ignore storage quota or private browsing errors; React state keeps the choice for this session.
  }
}

/**
 * Picks the next open change in document order after `decidedChangeId` was accepted or rejected.
 *
 * Strategy:
 * 1. If nothing remains in `orderedAfter`, return `null` (so the empty state is shown).
 * 2. Look for the first change that followed `decidedChangeId` in `orderedBefore` and still exists in `orderedAfter`.
 * 3. If IDs were re-indexed after a reload, fall back to the item now occupying `decidedIndex` in `orderedAfter`
 *    provided it was not one of the items strictly preceding `decidedChangeId`.
 * 4. If `decidedChangeId` was the last item in document order, wrap around to the first remaining open change.
 */
export function pickNextChangeAfterDecision(
  orderedBefore: readonly TrackedChangeSummary[],
  decidedChangeId: string,
  orderedAfter: readonly TrackedChangeSummary[],
): TrackedChangeSummary | null {
  if (orderedAfter.length === 0) return null;

  const afterById = new Map<string, TrackedChangeSummary>();
  for (const change of orderedAfter) {
    afterById.set(change.changeId, change);
  }

  const decidedIndex = orderedBefore.findIndex((c) => c.changeId === decidedChangeId);
  if (decidedIndex === -1) {
    return orderedAfter[0] ?? null;
  }

  for (let i = decidedIndex + 1; i < orderedBefore.length; i += 1) {
    const candidate = afterById.get(orderedBefore[i].changeId);
    if (candidate) return candidate;
  }

  if (decidedIndex < orderedAfter.length) {
    const precedingIds = new Set(orderedBefore.slice(0, decidedIndex).map((c) => c.changeId));
    const atSameSlot = orderedAfter[decidedIndex];
    if (atSameSlot && !precedingIds.has(atSameSlot.changeId)) {
      return atSameSlot;
    }
  }

  for (let i = 0; i < decidedIndex; i += 1) {
    const wrapped = afterById.get(orderedBefore[i].changeId);
    if (wrapped) return wrapped;
  }

  return orderedAfter[0] ?? null;
}

/**
 * Moves selection forward (`next`) or backward (`prev`) across the currently visible changes in document order.
 */
export function stepSelectedChange(
  orderedChanges: readonly TrackedChangeSummary[],
  activeChangeId: string | null,
  direction: 'next' | 'prev',
): TrackedChangeSummary | null {
  if (orderedChanges.length === 0) return null;
  const currentIndex = activeChangeId
    ? orderedChanges.findIndex((c) => c.changeId === activeChangeId)
    : -1;

  if (currentIndex === -1) {
    return direction === 'next'
      ? orderedChanges[0]
      : orderedChanges[orderedChanges.length - 1];
  }

  const delta = direction === 'next' ? 1 : -1;
  const nextIndex = (currentIndex + delta + orderedChanges.length) % orderedChanges.length;
  return orderedChanges[nextIndex] ?? null;
}

interface ElementLike {
  tagName?: string;
  isContentEditable?: boolean;
  getAttribute?: (name: string) => string | null;
  closest?: (selector: string) => unknown;
  parentElement?: ElementLike | null;
}

const EDITABLE_TAGS = new Set(['INPUT', 'TEXTAREA', 'SELECT', 'OPTION']);
const EDITABLE_ANCESTOR_SELECTOR =
  'input, textarea, select, [contenteditable="true"], [contenteditable=""], [contenteditable="plaintext-only"], [role="textbox"], .ProseMirror';

function asElementLike(node: unknown): ElementLike | null {
  if (!node || typeof node !== 'object') return null;
  const candidate = node as ElementLike;
  if (typeof candidate.tagName === 'string') return candidate;
  if (candidate.parentElement && typeof candidate.parentElement === 'object') {
    return candidate.parentElement;
  }
  return null;
}

/**
 * Returns true when keyboard focus or event target is inside an input/textarea/select,
 * any contenteditable surface, a role="textbox", or the Folio ProseMirror document editor.
 */
export function isEditableTarget(
  target: EventTarget | null | undefined,
  activeElement?: Element | ElementLike | null,
): boolean {
  const candidates = [asElementLike(target), asElementLike(activeElement)];
  for (const el of candidates) {
    if (!el) continue;
    const tag = el.tagName?.toUpperCase();
    if (tag && EDITABLE_TAGS.has(tag)) return true;
    if (el.isContentEditable) return true;
    const ce = el.getAttribute?.('contenteditable');
    if (ce !== null && ce !== undefined && ce !== 'false') return true;
    if (el.getAttribute?.('role') === 'textbox') return true;
    if (el.closest?.(EDITABLE_ANCESTOR_SELECTOR)) return true;
  }
  return false;
}

/**
 * Maps a keydown event to a review shortcut action, or `null` when guarded.
 *
 * Keys:
 * - `J` / `K`: next / previous visible change
 * - `A` / `R`: accept / reject selected change
 * - `?`: toggle shortcuts help modal
 *
 * Guards:
 * - Never fires when composing (IME), defaultPrevented, or with Ctrl / Meta / Alt modifiers
 *   (preserves Ctrl/Cmd+A/R and Polish AltGr characters).
 * - Never fires when focus or target is inside document text (ProseMirror / contenteditable) or any form input.
 * - Never fires while another modal dialog is open.
 * - `J`, `K`, `A`, `R` only fire when the sidebar is open on the Changes tab.
 * - `A`, `R`, `?` ignore key auto-repeat.
 */
export function resolveReviewShortcut(
  event: KeyboardEventLike,
  context: ReviewShortcutContext,
): ReviewShortcutAction | null {
  if (event.defaultPrevented || event.isComposing) return null;
  if (event.ctrlKey || event.metaKey || event.altKey) return null;
  if (context.modalOpen) return null;

  const activeEl =
    context.activeElement !== undefined
      ? context.activeElement
      : (typeof document !== 'undefined' ? document.activeElement : null);

  if (isEditableTarget(event.target, activeEl)) return null;

  if (event.key === '?') {
    if (event.repeat) return null;
    return 'help';
  }

  if (context.shortcutsHelpOpen) return null;
  if (!context.sidebarOpen || context.activeTab !== 'changes') return null;

  const lower = event.key.toLowerCase();
  if (lower === 'j') return 'next';
  if (lower === 'k') return 'prev';
  if (lower === 'a') return event.repeat ? null : 'accept';
  if (lower === 'r') return event.repeat ? null : 'reject';
  return null;
}

/**
 * Reuses existing hub/snapshot status fields:
 * - Open Assistant proposals (`author === 'Asystent'`)
 * - Any open change carrying an open verification flag (`needsVerification === true`)
 */
export function isChangeNeedsAttention(change: TrackedChangeSummary): boolean {
  // QA R4 P0: approved by the lawyer (kept tracked for the client); a flag "do sprawdzenia" still needs attention.
  if (change.approved) return Boolean(change.needsVerification);
  return change.author === 'Asystent' || Boolean(change.needsVerification);
}

/**
 * Reuses existing comment status fields:
 * - Unresolved comments by Assistant, or unresolved threads carrying `needsVerification`.
 */
export function isCommentNeedsAttention(comment: CommentThread): boolean {
  if (comment.resolved) return false;
  if (comment.author === 'Asystent') return true;
  if (comment.needsVerification) return true;
  return comment.replies.some((reply) => Boolean(reply.needsVerification));
}

/**
 * Reuses existing deterministic audit finding status fields:
 * - Errors and warnings (broken cross-refs, undefined terms, terminology conflicts, unverified citations)
 * - Explicit `needsVerification` or `isAutoNumberedUnchecked` findings.
 * Excludes purely informational / already verified findings (`severity === 'info'` without unchecked/verification flags).
 */
export function isAuditFindingNeedsAttention(finding: LegalAuditFinding): boolean {
  if (finding.needsVerification) return true;
  if (finding.isAutoNumberedUnchecked) return true;
  return finding.severity === 'error' || finding.severity === 'warning';
}

export function normalizeSearchQuery(query: string): string {
  return query.trim().toLocaleLowerCase('pl');
}

function matchesNeedle(needle: string, parts: Array<string | undefined | null>): boolean {
  if (!needle) return true;
  for (const part of parts) {
    if (part && part.toLocaleLowerCase('pl').includes(needle)) return true;
  }
  return false;
}

export function collectReviewAuthors(
  changes: readonly TrackedChangeSummary[],
  comments: readonly CommentThread[],
): string[] {
  const seen = new Set<string>();
  for (const change of changes) {
    if (change.author.trim()) seen.add(change.author);
  }
  for (const comment of comments) {
    if (comment.author.trim()) seen.add(comment.author);
    for (const reply of comment.replies) {
      if (reply.author.trim()) seen.add(reply.author);
    }
  }
  return [...seen].sort((a, b) => {
    if (a === 'Asystent') return -1;
    if (b === 'Asystent') return 1;
    return a.localeCompare(b, 'pl');
  });
}

const BODY_INSERTED_MARK_RE = /^part:word\/document\.xml:w:ins:\d+$/;
/** QA R4: any empty paragraph-mark card owned by a listed change (an inserted or a deleted paragraph). */
const BODY_MARK_RE = /^part:word\/document\.xml:w:(?:ins|del):\d+$/;

/**
 * Hides redundant empty paragraph-mark cards (`part:word/document.xml:w:ins:<id>`) when
 * their owning `insert_paragraph` card is already listed — either explicitly via
 * `companionChangeIds` (catches marks that sit on the preceding paragraph like `p_001`)
 * or by matching `anchorId` + `author` for raw `.docx` files without session metadata
 * (accepting or rejecting the paragraph card resolves both revisions atomically).
 */
export function collapseCompanionParagraphMarks(
  changes: readonly TrackedChangeSummary[],
): TrackedChangeSummary[] {
  const insertedParagraphKeys = new Set<string>();
  const companionIds = new Set<string>();
  for (const ch of changes) {
    if (ch.changeId.startsWith('part:')) continue;
    if (ch.kind === 'insert_paragraph' && ch.anchorId) insertedParagraphKeys.add(`${ch.anchorId}\0${ch.author}`);
    if (ch.companionChangeIds) {
      for (const cid of ch.companionChangeIds) companionIds.add(cid);
    }
  }
  if (insertedParagraphKeys.size === 0 && companionIds.size === 0) return [...changes];
  return changes.filter((ch) => {
    if (!BODY_MARK_RE.test(ch.changeId)) return true;
    if (ch.oldText.trim() || ch.newText.trim() || ch.resolutionMessage) return true;
    if (companionIds.has(ch.changeId)) return false;
    if (!BODY_INSERTED_MARK_RE.test(ch.changeId)) return true;
    return !insertedParagraphKeys.has(`${ch.anchorId}\0${ch.author}`);
  });
}

export function filterTrackedChanges(
  changes: readonly TrackedChangeSummary[],
  options: ReviewFilterOptions,
): TrackedChangeSummary[] {
  const needle = normalizeSearchQuery(options.query);
  return collapseCompanionParagraphMarks(changes).filter((change) => {
    if (options.scope === 'assistant' && (change.author !== 'Asystent' || change.approved)) return false;
    if (options.scope === 'needs_attention' && !isChangeNeedsAttention(change)) return false;
    if (options.author && change.author !== options.author) return false;
    if (!needle) return true;
    return matchesNeedle(needle, [
      change.oldText,
      change.newText,
      change.reason,
      change.author,
      change.locationLabel,
      change.anchorId,
      change.legalBasis.join(' '),
      change.detectedCitations.join(' '),
      change.verifications.map((v) => `${v.citation.text} ${v.words}`).join(' '),
    ]);
  });
}

export function filterCommentThreads(
  comments: readonly CommentThread[],
  options: ReviewFilterOptions,
): CommentThread[] {
  const needle = normalizeSearchQuery(options.query);
  return comments.filter((comment) => {
    if (options.scope === 'needs_attention' && !isCommentNeedsAttention(comment)) return false;
    if (options.author) {
      const hasAuthor =
        comment.author === options.author ||
        comment.replies.some((reply) => reply.author === options.author);
      if (!hasAuthor) return false;
    }
    if (!needle) return true;
    return matchesNeedle(needle, [
      comment.body,
      comment.quote,
      comment.author,
      comment.anchorId,
      comment.legalBasis?.join(' '),
      comment.detectedCitations?.join(' '),
      comment.replies.map((reply) => `${reply.author} ${reply.body}`).join(' '),
    ]);
  });
}

export function filterAuditFindings(
  findings: readonly LegalAuditFinding[],
  options: { onlyNeedsAttention: boolean; query: string },
): LegalAuditFinding[] {
  const needle = normalizeSearchQuery(options.query);
  return findings.filter((finding) => {
    if (options.onlyNeedsAttention && !isAuditFindingNeedsAttention(finding)) return false;
    if (!needle) return true;
    return matchesNeedle(needle, [
      finding.title,
      finding.description,
      finding.why,
      finding.excerpt,
      finding.locationLabel,
      finding.anchorId,
      finding.verification?.citation.text,
      finding.verification?.words,
    ]);
  });
}
