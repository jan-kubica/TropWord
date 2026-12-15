import { isVerificationOpen } from './legal-audit';
import type { CitationVerification, ExportMode, ExportOptions } from './types';

/**
 * DEC-04: the changes of the assistant or the lawyer that still carry an open verification flag. The clean export
 * accepts them only on the lawyer's confirmation, and the hub and the export screen read this list with this function.
 */
export function flaggedChangeIds(
  changes: ReadonlyArray<{ changeId: string; author: string; needsVerification?: boolean; verifications?: CitationVerification[] }>,
  own: ReadonlySet<string>,
): string[] {
  return [...new Set(changes
    .filter((change) => own.has(change.author) && (change.verifications?.length ? change.verifications.some(isVerificationOpen) : change.needsVerification))
    .map((change) => change.changeId))].sort();
}

/** R4c: the fingerprint (the hub sends it with each change) of every flagged change, by change id. */
export function flaggedFingerprints(
  changes: ReadonlyArray<{ changeId: string; author: string; fingerprint?: string; needsVerification?: boolean; verifications?: CitationVerification[] }>,
  own: ReadonlySet<string>,
): Record<string, string> {
  const ids = new Set(flaggedChangeIds(changes, own));
  return Object.fromEntries(changes.filter((change) => ids.has(change.changeId)).map((change) => [change.changeId, change.fingerprint ?? '']).sort());
}

/** What the lawyer confirmed on the export screen: these flagged changes, with this content, in this revision of the document. */
export interface FlagConfirmation {
  changeIds: string[];
  docRevision: number;
  /** R4c: the fingerprint of the content of each change, by change id. */
  fingerprints?: Record<string, string>;
}

/**
 * EKS-12 / A30, DEC-04: the confirmation covers exactly the flagged changes and the revision the lawyer saw. Another
 * change in place of one (the same count), one more change or another revision make it void.
 */
export function flagConfirmationStillHolds(confirmed: FlagConfirmation | null, now: FlagConfirmation): boolean {
  if (confirmed === null || confirmed.docRevision !== now.docRevision) return false;
  const confirmedIds = new Set(confirmed.changeIds);
  if (confirmedIds.size !== now.changeIds.length || !now.changeIds.every((id) => confirmedIds.has(id))) return false;
  if (now.fingerprints === undefined) return true;
  // R4c: the same ids in the same revision are not enough; the content of every change must be the one that was confirmed.
  const seen = confirmed.fingerprints;
  return seen !== undefined && now.changeIds.every((id) => seen[id] !== undefined && seen[id] === now.fingerprints?.[id]);
}

/**
 * What the export screen sends to the hub (KOM-05, DEC-04). The choices are explicit values, never an absent field:
 * the redline says whether the assistant comments go out; the clean export sends what the lawyer confirmed (the ids
 * and the revision of the confirmation, not the current ones), so the hub can compare it with the document.
 */
export function exportOptionsWithConfirmation(input: {
  mode: ExportMode;
  /** R4g B4: what the lawyer decided about hidden text (with the fingerprint of what they saw); absent: no decision. */
  hiddenText?: ExportOptions['hiddenText'];
  includeAssistantComments: boolean;
  /** R4g D6: the threads of the assistant the lawyer picked one by one (ignored when all are included). */
  includeThreadIds?: readonly string[];
  /** R4h A: the fingerprint of each picked thread, as the screen showed it. */
  includeThreadFingerprints?: Readonly<Record<string, string>>;
  flagged: FlagConfirmation;
  confirmation: FlagConfirmation | null;
}): ExportOptions {
  const options = exportOptionsWithoutHiddenText(input);
  return input.hiddenText ? { ...options, hiddenText: input.hiddenText } : options;
}

function exportOptionsWithoutHiddenText(input: {
  mode: ExportMode;
  includeAssistantComments: boolean;
  includeThreadIds?: readonly string[];
  /** R4h A: the fingerprint of each picked thread, as the screen showed it. */
  includeThreadFingerprints?: Readonly<Record<string, string>>;
  flagged: FlagConfirmation;
  confirmation: FlagConfirmation | null;
}): ExportOptions {
  if (input.mode === 'redline') {
    // Break-it 1.1: the redline goes to the other side with the same unverified citations, so the hub asks for the same confirmation.
    const confirmed = input.flagged.changeIds.length > 0 && input.confirmation !== null ? confirmationOptions(input.confirmation) : {};
    if (!input.includeAssistantComments && input.includeThreadIds && input.includeThreadIds.length > 0) return { includeAssistantCommentIds: [...input.includeThreadIds], includeAssistantCommentFingerprints: { ...(input.includeThreadFingerprints ?? {}) }, ...confirmed };
    return { assistantComments: input.includeAssistantComments ? 'include' : 'exclude', ...confirmed };
  }
  if (input.flagged.changeIds.length === 0 || input.confirmation === null) return { confirmFlaggedAcceptance: false };
  return confirmationOptions(input.confirmation);
}

function confirmationOptions(confirmation: FlagConfirmation): ExportOptions {
  return {
    confirmFlaggedAcceptance: true,
    confirmedChangeIds: [...confirmation.changeIds].sort(),
    confirmedDocRevision: confirmation.docRevision,
    ...(confirmation.fingerprints ? { confirmedFingerprints: { ...confirmation.fingerprints } } : {}),
  };
}

/**
 * R4j E: what is chosen of the threads of the assistant. A tick keeps the fingerprint the lawyer saw when ticking (`seen`); a
 * thread whose fingerprint is another now (a reply arrived while the dialog was open) is not chosen and is reported as changed,
 * so the lawyer has to read it and tick it again. The fingerprints returned are the seen ones, never the refreshed ones.
 */
export function threadSelection(
  seen: Readonly<Record<string, string>>,
  threads: ReadonlyArray<{ id: string; fingerprint: string }>,
): { chosen: string[]; changed: string[]; fingerprints: Record<string, string> } {
  const chosen: string[] = [];
  const changed: string[] = [];
  const fingerprints: Record<string, string> = {};
  for (const thread of threads) {
    if (!Object.prototype.hasOwnProperty.call(seen, thread.id)) continue;
    if (seen[thread.id] === thread.fingerprint) {
      chosen.push(thread.id);
      fingerprints[thread.id] = seen[thread.id];
    } else {
      changed.push(thread.id);
    }
  }
  return { chosen, changed, fingerprints };
}
