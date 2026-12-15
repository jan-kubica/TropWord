import type {
  ApplyResult,
  BatchStepResult,
  CitationVerification,
  DocumentModel,
  DocumentSnapshot,
  TrackedChangeSummary,
  TypographyScope,
  ValidatedBatchStep,
  ValidatedCommentCommand,
  ValidatedEditCommand,
  ValidatedInsertParagraphCommand,
  WorkMode,
} from './types';
import type { TypographyApplyResult } from './legal-audit';
import type { ForeignChangeKey } from './ooxml-structure';
import type { OperationEdit } from './foreign-invariant';

/**
 * The seam between the hub and the .docx engine.
 *
 * The hub owns the queue, the guards (scope of change, other authors' changes, XML validity,
 * leak scan), the decision journal and the case files. An EngineSession owns ONE open document:
 * it opens from bytes, answers reads through a projection (the DocumentModel that the validators,
 * the legal audit, the inspector and the MCP answers already use), applies the operations in
 * memory, serialises to bytes and can return to the last good bytes.
 *
 * Contract every implementation keeps:
 * - operations change the session in memory only; nothing is durable until the hub has written the
 *   bytes and called markSaved;
 * - after ANY failure (a refused write, a violated guard, an exception) the hub calls rollback(),
 *   and the session is again exactly what it was at the last markSaved (or at open);
 * - the bytes of the last good state never change except through markSaved.
 */

/** P3000: what a raw snapshot may leave out because its caller does not read it. */
export interface SnapshotOptions {
  /** false: no `clientExportBlockers`/`cleanExportBlockers` (the hub's export lists replace or drop them). Default true. */
  exportBlockers?: boolean;
}

export interface EngineOpenMeta {
  docId: string;
  fileName: string;
  originalPath: string;
  workingPath: string;
  sessionPath: string;
  originalSha256: string;
  mode: WorkMode;
  docRevision: number;
  lastCheckpointAt: string | null;
}

/** What the case file (`X.asystent.session.json`) keeps next to the bytes; the shape is part of the Trop contract. */
export interface SessionMetadata {
  changeReasons: Record<
    string,
    {
      reason: string;
      legalBasis: string[];
      needsVerification: boolean;
      detectedCitations: string[];
      verifications?: CitationVerification[];
      /**
       * R2d (additive, optional): every change id one proposal created (a replacement can be several revisions).
       * A decision on any of them resolves exactly this set. Readers that do not know the field ignore it.
       */
      proposalChangeIds?: string[];
      /**
       * R2f (additive, optional): the kind and text of each revision the proposal made, as the engine listed them
       * when it was made, updated after a window save that keeps or splits those revisions. A decision resolves this set.
       */
      proposalRevisions?: Array<{ kind: string; text: string }>;
    }
  >;
  commentMeta: Record<
    string,
    {
      quote: string;
      category: 'risk' | 'question' | 'drafting';
      legalBasis: string[];
      needsVerification: boolean;
      detectedCitations: string[];
      verifications?: CitationVerification[];
      resolved?: boolean;
      replies?: Record<
        string,
        {
          legalBasis: string[];
          needsVerification: boolean;
          detectedCitations: string[];
          verifications?: CitationVerification[];
        }
      >;
    }
  >;
}

/** Proof that written bytes were read back and parsed by the engine; only the engine can make one. */
export interface VerifiedBytes {
  readonly bytes: Uint8Array;
}

export interface ResolveByAuthorOutcome {
  targets: readonly TrackedChangeSummary[];
  changeIds: string[];
  flaggedChangeIds: string[];
}

export type BatchSessionOutcome =
  | {
      status: 'applied';
      docRevision: number;
      steps: Array<BatchStepResult & { status: 'applied'; anchorId: string; afterAnchorId?: string }>;
      /** Draft-mode OperationEdits for the foreign-invariant guard. */
      draftEdits?: OperationEdit[];
    }
  | {
      status: 'rejected';
      reason: string;
      /** Culprit step(s) when known from pre-check, folio skipped list, or in-memory bisection. */
      stepErrors?: Array<{ index: number; stepId: string; reason: string }>;
    };

export interface EngineSession {
  /** The read projection of the document (what validators, audit, inspector and MCP answers read). */
  readonly projection: DocumentModel;
  /** The bytes of the last state that was written and verified, or the bytes the session was opened from. */
  readonly lastGoodBytes: Uint8Array;

  /**
   * Anchors, tracked changes, comments and export blockers, in the shape the MCP answers use. P3000:
   * `exportBlockers: false` skips the scan for the (raw) export blockers when the caller discards them.
   */
  snapshot(lawyerAuthor: string, options?: SnapshotOptions): Promise<DocumentSnapshot>;
  /** Identity of the foreign (other authors') elements behind these changes, for the guard. */
  foreignChangeKeys(changeIds: readonly string[]): ForeignChangeKey[];
  /** Same keys as `foreignChangeKeys([id])` for each id, computed in one pass over the projection. */
  foreignChangeKeysByChange?(changeIds: readonly string[]): Map<string, ForeignChangeKey[]>;

  proposeEdit(command: ValidatedEditCommand): Promise<ApplyResult>;
  proposeInsertParagraph(command: ValidatedInsertParagraphCommand): Promise<ApplyResult>;
  proposeComment(command: ValidatedCommentCommand): Promise<ApplyResult>;
  proposeBatch(steps: readonly ValidatedBatchStep[]): Promise<BatchSessionOutcome>;
  acceptChange(changeId: string, lawyerAuthor: string): Promise<ApplyResult>;
  rejectChange(changeId: string, lawyerAuthor: string): Promise<ApplyResult>;
  resolveChangesByAuthor(
    action: 'accept' | 'reject',
    onlyAuthor: string | undefined,
    listedChanges: readonly TrackedChangeSummary[],
    lawyerAuthor: string,
  ): Promise<ResolveByAuthorOutcome>;
  /** R5b: folio saves each step in memory, so its typography is asynchronous. */
  applyTypography(scope: TypographyScope): TypographyApplyResult | Promise<TypographyApplyResult>;
  setMode(mode: WorkMode): void;
  /** Marks a comment thread resolved or open; false when there is no such thread. Counts as a new revision. */
  setCommentResolved(commentId: string, resolved: boolean): boolean;

  /** Serialises the working copy to the bytes of a .docx package. Does not change the session. */
  serialize(): Promise<Uint8Array>;
  /** Reads the written bytes back; throws when they do not describe the document. */
  verify(written: Uint8Array): Promise<VerifiedBytes>;
  /** The verified bytes are durable: they become the last good state. */
  markSaved(verified: VerifiedBytes, savedAt: string): void;
  /** Returns to the last good state. Safe to call at any time. */
  rollback(): Promise<void>;

  /** Metadata that belongs to the case file, collected from the projection. */
  exportMetadata(): SessionMetadata;
  /** Restores what the case file kept (revision, mode, reasons, comment metadata) after opening. */
  restorePersisted(state: { docRevision: number; mode: WorkMode; metadata: Partial<SessionMetadata> }): void;
}

export type { ForeignChangeKey };
