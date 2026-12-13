import type {
  ApplyResult,
  CitationVerification,
  DocumentModel,
  DocumentSnapshot,
  TrackedChangeSummary,
  TypographyScope,
  ValidatedCommentCommand,
  ValidatedEditCommand,
  ValidatedInsertParagraphCommand,
  WorkMode,
} from './types';
import { editorAdapter } from './editor-adapter';
import {
  foreignChangeKeys,
  foreignChangeKeysByChange,
  parseDocxBuffer,
  rebaseStoryParts,
  restoreStoryParts,
  serializeModelToDocxBuffer,
  snapshotStoryParts,
  type ForeignChangeKey,
  type StoryPartSnapshot,
} from './ooxml-engine';
import { applyTypographyToDocument, hasOpenVerificationFlag, normalizeCitationVerifications } from './legal-audit';
import type { TypographyApplyResult } from './legal-audit';
import type {
  EngineOpenMeta,
  EngineSession,
  ResolveByAuthorOutcome,
  SessionMetadata,
  SnapshotOptions,
  VerifiedBytes,
} from './engine-session';

interface ModelCapture {
  blocks: DocumentModel['blocks'];
  comments: DocumentModel['comments'];
  metadata: DocumentModel['metadata'];
  docRevision: number;
  dirtyAnchors: string[];
  commentsDirty: boolean;
  mode: WorkMode;
  lastCheckpointAt: string | null;
  story: StoryPartSnapshot[];
}

interface LastGood {
  bytes: Uint8Array;
  /** Anchor of each top-level block in the physical order of `bytes`, so live anchors survive insertions and deletions. */
  blockAnchors: string[];
  capture: ModelCapture;
}

interface OoxmlVerified extends VerifiedBytes {
  readonly parsed: DocumentModel;
}

/**
 * Collects what the case file keeps for every tracked change and comment from a model. Exported
 * for the demo seeding, which builds models without a session.
 */
export function collectSessionMetadata(model: DocumentModel): SessionMetadata {
  const changeReasons: SessionMetadata['changeReasons'] = {};
  const collectPara = (para: {
    anchorId: string;
    segments: Array<{
      type: string;
      author?: string;
      changeId?: string;
      ooxmlId?: string;
      reason?: string;
      legalBasis?: string[];
      needsVerification?: boolean;
      detectedCitations?: string[];
      verifications?: CitationVerification[];
    }>;
    reason?: string;
    legalBasis?: string[];
    needsVerification?: boolean;
    verifications?: CitationVerification[];
  }) => {
    for (const seg of para.segments) {
      if (seg.type === 'text') continue;
      if (
        seg.reason ||
        seg.legalBasis?.length ||
        seg.needsVerification ||
        seg.verifications?.length
      ) {
        const entry = {
          reason: seg.reason || '',
          legalBasis: seg.legalBasis ?? [],
          needsVerification: Boolean(seg.needsVerification),
          detectedCitations: seg.detectedCitations ?? [],
          verifications: seg.verifications,
        };
        if (seg.changeId) changeReasons[seg.changeId] = entry;
        if (seg.ooxmlId) changeReasons[`chg_${seg.ooxmlId}`] = entry;
        changeReasons[`${para.anchorId}:${seg.author || 'Asystent'}`] = entry;
      }
    }
    if (
      para.reason ||
      para.legalBasis?.length ||
      para.needsVerification ||
      para.verifications?.length
    ) {
      changeReasons[`para:${para.anchorId}`] = {
        reason: para.reason || '',
        legalBasis: para.legalBasis ?? [],
        needsVerification: Boolean(para.needsVerification),
        detectedCitations: [],
        verifications: para.verifications,
      };
    }
  };

  for (const block of model.blocks) {
    if (block.kind === 'paragraph') {
      collectPara(block);
    } else {
      for (const r of block.rows) {
        for (const c of r.cells) {
          for (const p of c.paragraphs) {
            collectPara(p);
          }
        }
      }
    }
  }

  const commentMeta: SessionMetadata['commentMeta'] = {};
  for (const c of model.comments) {
    const repliesMeta: NonNullable<SessionMetadata['commentMeta'][string]['replies']> = {};
    c.replies.forEach((rep, idx) => {
      if (
        rep.legalBasis?.length ||
        rep.needsVerification ||
        rep.detectedCitations?.length ||
        rep.verifications?.length
      ) {
        const rm = {
          legalBasis: rep.legalBasis ?? [],
          needsVerification: Boolean(rep.needsVerification),
          detectedCitations: rep.detectedCitations ?? [],
          verifications: rep.verifications,
        };
        repliesMeta[rep.id] = rm;
        if (rep.ooxmlId) repliesMeta[`c_${rep.ooxmlId}`] = rm;
        repliesMeta[`${idx}:${rep.author}`] = rm;
      }
    });

    const m = {
      quote: c.quote,
      category: c.category,
      legalBasis: c.legalBasis ?? [],
      needsVerification: Boolean(c.needsVerification),
      detectedCitations: c.detectedCitations ?? [],
      verifications: c.verifications,
      resolved: c.resolved,
      replies: Object.keys(repliesMeta).length > 0 ? repliesMeta : undefined,
    };
    commentMeta[c.id] = m;
    if (c.ooxmlId) commentMeta[`c_${c.ooxmlId}`] = m;
    commentMeta[`${c.anchorId}:${c.author}`] = m;
  }

  return { changeReasons, commentMeta };

}

/**
 * The current engine (the in-house OOXML parser/renderer with the OoxmlEditorAdapter) behind the
 * EngineSession interface. It behaves exactly as the hub used it before the seam existed; the
 * only addition is that the last good state is kept here, so the hub can return to it after any failure.
 */
export class OoxmlEngineSession implements EngineSession {
  readonly engine = 'ooxml' as const;
  private lastGood: LastGood;

  private constructor(readonly projection: DocumentModel, bytes: Uint8Array) {
    this.lastGood = this.baseline(bytes);
  }

  static async open(bytes: Uint8Array, meta: EngineOpenMeta): Promise<OoxmlEngineSession> {
    const model = await parseDocxBuffer(bytes, meta);
    return new OoxmlEngineSession(model, bytes);
  }

  get lastGoodBytes(): Uint8Array {
    return this.lastGood.bytes;
  }

  private baseline(bytes: Uint8Array): LastGood {
    const model = this.projection;
    return {
      bytes,
      blockAnchors: model.blocks.map((block) => block.kind === 'paragraph' ? block.anchorId : block.tableId),
      capture: {
        blocks: structuredClone(model.blocks),
        comments: structuredClone(model.comments),
        metadata: structuredClone(model.metadata),
        docRevision: model.docRevision,
        dirtyAnchors: [...(model.dirtyAnchors ?? [])],
        commentsDirty: model.commentsDirty === true,
        mode: model.mode,
        lastCheckpointAt: model.lastCheckpointAt,
        story: snapshotStoryParts(model),
      },
    };
  }

  async rollback(): Promise<void> {
    const { capture } = this.lastGood;
    const model = this.projection;
    model.blocks = structuredClone(capture.blocks);
    model.comments = structuredClone(capture.comments);
    model.metadata = structuredClone(capture.metadata);
    model.docRevision = capture.docRevision;
    model.dirtyAnchors = [...capture.dirtyAnchors];
    model.commentsDirty = capture.commentsDirty;
    model.mode = capture.mode;
    model.lastCheckpointAt = capture.lastCheckpointAt;
    restoreStoryParts(model, capture.story);
  }

  snapshot(lawyerAuthor: string, options?: SnapshotOptions): Promise<DocumentSnapshot> {
    return editorAdapter.getStructuredSnapshot(this.projection, lawyerAuthor, options);
  }

  foreignChangeKeys(changeIds: readonly string[]): ForeignChangeKey[] {
    return foreignChangeKeys(this.projection, changeIds);
  }

  foreignChangeKeysByChange(changeIds: readonly string[]): Map<string, ForeignChangeKey[]> {
    return foreignChangeKeysByChange(this.projection, changeIds);
  }

  proposeEdit(command: ValidatedEditCommand): Promise<ApplyResult> {
    return editorAdapter.applyTrackedEdit(this.projection, command);
  }

  proposeInsertParagraph(command: ValidatedInsertParagraphCommand): Promise<ApplyResult> {
    return editorAdapter.insertTrackedParagraph(this.projection, command);
  }

  proposeComment(command: ValidatedCommentCommand): Promise<ApplyResult> {
    return editorAdapter.addComment(this.projection, command);
  }

  acceptChange(changeId: string, lawyerAuthor: string): Promise<ApplyResult> {
    return editorAdapter.acceptChange(this.projection, changeId, lawyerAuthor);
  }

  rejectChange(changeId: string, lawyerAuthor: string): Promise<ApplyResult> {
    return editorAdapter.rejectChange(this.projection, changeId, lawyerAuthor);
  }

  resolveChangesByAuthor(
    action: 'accept' | 'reject',
    onlyAuthor: string | undefined,
    listedChanges: readonly TrackedChangeSummary[],
    lawyerAuthor: string,
  ): Promise<ResolveByAuthorOutcome> {
    return editorAdapter.resolveChangesByAuthor(this.projection, action, onlyAuthor, listedChanges, lawyerAuthor);
  }

  applyManualEdit(anchorId: string, newText: string, author: string): ApplyResult {
    return editorAdapter.applyManualParagraphEdit(this.projection, anchorId, newText, author);
  }

  applyTypography(scope: TypographyScope): TypographyApplyResult {
    return applyTypographyToDocument(this.projection, scope);
  }

  setMode(mode: WorkMode): void {
    this.projection.mode = mode;
  }

  setCommentResolved(commentId: string, resolved: boolean): boolean {
    const thread = this.projection.comments.find((comment) => comment.id === commentId);
    if (!thread) return false;
    thread.resolved = resolved;
    this.projection.docRevision += 1;
    return true;
  }

  serialize(): Promise<Uint8Array> {
    return serializeModelToDocxBuffer(this.projection, this.lastGood.bytes, this.lastGood.blockAnchors);
  }

  async verify(written: Uint8Array): Promise<VerifiedBytes> {
    const model = this.projection;
    const parsed = await parseDocxBuffer(written, { docId: model.docId, fileName: model.fileName });
    if (parsed.blocks.length === 0 && model.blocks.length > 0) {
      throw new Error('Po zapisie kopia robocza okazała się pusta.');
    }
    const verified: OoxmlVerified = { bytes: written, parsed };
    return verified;
  }

  markSaved(verified: VerifiedBytes, savedAt: string): void {
    const { bytes, parsed } = verified as OoxmlVerified;
    const model = this.projection;
    rebaseStoryParts(model, parsed);
    this.clearDirtyFlags();
    model.lastCheckpointAt = savedAt;
    this.lastGood = this.baseline(bytes);
  }

  private clearDirtyFlags(): void {
    const model = this.projection;
    model.dirtyAnchors = [];
    model.commentsDirty = false;
    for (const block of model.blocks) {
      if (block.kind === 'paragraph') {
        block.dirty = false;
      } else {
        for (const r of block.rows) {
          for (const c of r.cells) {
            for (const p of c.paragraphs) {
              p.dirty = false;
            }
          }
        }
      }
    }
  }

  restorePersisted(state: { docRevision: number; mode: WorkMode; metadata: Partial<SessionMetadata> }): void {
    const model = this.projection;
    model.docRevision = state.docRevision;
    model.mode = state.mode;
    this.hydrateMetadata(model, state.metadata);
    this.lastGood = this.baseline(this.lastGood.bytes);
  }

  exportMetadata(): SessionMetadata {
    return collectSessionMetadata(this.projection);
  }

  private hydrateMetadata(model: DocumentModel, sidecar: Partial<SessionMetadata>): void {
    const reasons = sidecar.changeReasons ?? {};
    const applyToPara = (para: {
      anchorId: string;
      segments: Array<{
        type: string;
        author?: string;
        changeId?: string;
        reason?: string;
        legalBasis?: string[];
        needsVerification?: boolean;
        detectedCitations?: string[];
        verifications?: CitationVerification[];
      }>;
      reason?: string;
      legalBasis?: string[];
      needsVerification?: boolean;
      verifications?: CitationVerification[];
    }) => {
      for (const seg of para.segments) {
        if (seg.type === 'text') continue;
        const meta =
          (seg.changeId && reasons[seg.changeId]) ||
          reasons[`${para.anchorId}:${seg.author || 'Asystent'}`];
        if (meta) {
          seg.reason = meta.reason;
          seg.legalBasis = meta.legalBasis;
          seg.needsVerification = meta.needsVerification;
          seg.detectedCitations = meta.detectedCitations;
          if (meta.verifications) {
            seg.verifications = normalizeCitationVerifications(meta.verifications);
            if (seg.verifications.length > 0) {
              seg.needsVerification = hasOpenVerificationFlag(seg.verifications);
            }
          }
        }
      }
      const paraMeta = reasons[`para:${para.anchorId}`];
      if (paraMeta) {
        para.reason = paraMeta.reason;
        para.legalBasis = paraMeta.legalBasis;
        para.needsVerification = paraMeta.needsVerification;
        if (paraMeta.verifications) {
          para.verifications = normalizeCitationVerifications(paraMeta.verifications);
          if (para.verifications.length > 0) {
            para.needsVerification = hasOpenVerificationFlag(para.verifications);
          }
        }
      }
    };

    for (const block of model.blocks) {
      if (block.kind === 'paragraph') {
        applyToPara(block);
      } else {
        for (const r of block.rows) {
          for (const c of r.cells) {
            for (const p of c.paragraphs) {
              applyToPara(p);
            }
          }
        }
      }
    }

    const cMeta = sidecar.commentMeta ?? {};
    for (const comment of model.comments) {
      const m = cMeta[comment.id] || cMeta[`${comment.anchorId}:${comment.author}`];
      if (m) {
        if (m.quote) comment.quote = m.quote;
        comment.category = m.category;
        comment.legalBasis = m.legalBasis;
        comment.needsVerification = m.needsVerification;
        comment.detectedCitations = m.detectedCitations;
        if (m.verifications) {
          comment.verifications = normalizeCitationVerifications(m.verifications);
          comment.needsVerification = hasOpenVerificationFlag(comment.verifications);
        }
        comment.resolved = m.resolved;

        if (m.replies) {
          comment.replies.forEach((rep, idx) => {
            const rm =
              m.replies?.[rep.id] || m.replies?.[`${idx}:${rep.author}`];
            if (rm) {
              rep.legalBasis = rm.legalBasis;
              rep.needsVerification = rm.needsVerification;
              rep.detectedCitations = rm.detectedCitations;
              if (rm.verifications) {
                rep.verifications = normalizeCitationVerifications(rm.verifications);
                rep.needsVerification = hasOpenVerificationFlag(rep.verifications);
              }
            }
          });
        }
      }
    }
  }
}
