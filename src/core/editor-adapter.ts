import type {
  ApplyResult,
  CommentThread,
  DocumentBlock,
  DocumentModel,
  DocumentSnapshot,
  EditorAdapter,
  ParagraphBlock,
  RunText,
  SnapshotAnchor,
  TextSegment,
  TrackedChangeSummary,
  ValidatedCommentCommand,
  ValidatedEditCommand,
  ValidatedInsertParagraphCommand,
} from './types';
import {
  deriveLocationLabel,
  findOverlappingEditBlock,
  findParagraphByAnchor,
  findXmlIllegalCharacter,
  getNormalizedParagraphText,
  xmlIllegalCharacterMessage,
} from './anchor-validator';
import { applyPolishTypographyToText, hasOpenVerificationFlag } from './legal-audit';
import { bodyPropertyRevisions, getClientExportBlockerLists, getStoryChangeSummaries, nestedRevisionSummaries, parseDocxBuffer, resolveBodyXmlChange, resolveStoryChange, revisionHidesInnerMarkup, serializeModelToDocxBuffer } from './ooxml-engine';
import { deriveInitials, inlineRevisionBlockMessage, nestedRevisionBlockMessage, segmentRevisionAuthorBlockMessage } from './revision-authors';

let idCounter = 100;
function nextId(prefix: string): string {
  idCounter += 1;
  return `${prefix}_${Date.now().toString(36)}_${idCounter}`;
}

function changeHidesInnerMarkup(model: DocumentModel, changeId: string): boolean {
  const paragraphs = model.blocks.flatMap((block) =>
    block.kind === 'paragraph' ? [block] : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)));
  return paragraphs.some((para) => para.segments.some((segment) =>
    (segment.changeId || segment.id) === changeId && revisionHidesInnerMarkup(segment.rawRevisionXml ?? '')));
}

function markAnchorDirty(model: DocumentModel, para: ParagraphBlock): void {
  para.dirty = true;
  const set = new Set(model.dirtyAnchors ?? []);
  set.add(para.anchorId);
  model.dirtyAnchors = Array.from(set);
}

function mergeAdjacentPlainSegments(segments: TextSegment[]): TextSegment[] {
  const out: TextSegment[] = [];
  for (const seg of segments) {
    if (!seg.text && !seg.rawInlineXml && !seg.rawRevisionXml && !seg.originalTextXml && segments.length > 1) continue;
    const prev = out[out.length - 1];
    if (prev && prev.type === 'text' && seg.type === 'text' && !prev.rawInlineXml && !seg.rawInlineXml &&
      !prev.runFormat && !seg.runFormat) {
      out[out.length - 1] = { ...prev, text: prev.text + seg.text };
    } else {
      out.push(seg);
    }
  }
  if (out.length === 0) {
    out.push({ id: nextId('seg'), type: 'text', text: '' });
  }
  return out;
}

function segmentRuns(segment: TextSegment): RunText[] {
  const { text, runFormat, originalTextXml, revisionRuns } = segment;
  return revisionRuns ?? [{ text, runFormat, originalTextXml }];
}

function sliceRuns(segment: TextSegment, start: number, end: number): RunText[] {
  const runs: RunText[] = [];
  let pos = 0;
  for (const run of segmentRuns(segment)) {
    const next = pos + run.text.length;
    if (next > start && pos < end) runs.push({ ...run, text: run.text.slice(Math.max(0, start - pos), end - pos) });
    pos = next;
  }
  return runs;
}

function sliceSegment(segment: TextSegment, start: number, end: number): TextSegment {
  return {
    ...segment,
    id: nextId('seg'),
    text: segment.text.slice(start, end),
    revisionRuns: segment.revisionRuns ? sliceRuns(segment, start, end) : undefined,
    ooxmlId: undefined,
    rawRevisionXml: undefined,
  };
}

function addBodyPropertyRevisions(
  para: ParagraphBlock,
  locationLabel: string,
  map: Map<string, TrackedChangeSummary>,
  occurrences: Map<string, number>,
): void {
  const chunks = [para.rawPPrXml, ...para.segments.map((segment) => segment.type === 'text' ? segment.rawInlineXml : undefined)];
  for (const xml of chunks) {
    if (!xml) continue;
    for (const summary of bodyPropertyRevisions(xml, para.anchorId, locationLabel, occurrences)) {
      if (map.has(summary.changeId)) continue;
      map.set(summary.changeId, summary);
    }
  }
}

function collectTrackedChangesFromParagraph(
  para: ParagraphBlock,
  locationLabel: string,
  map: Map<string, TrackedChangeSummary>,
  lawyerAuthor?: string,
): void {
  const nestedOccurrences = new Map<string, number>();
  for (const seg of para.segments) {
    if (seg.type === 'text' || seg.moveRevision) continue;
    const changeId = seg.changeId || seg.id;
    const existing = map.get(changeId);
    const resolutionMessage = inlineRevisionBlockMessage(seg, locationLabel, lawyerAuthor);

    if (existing) {
      existing.resolutionMessage ??= resolutionMessage;
      if (seg.type === 'del') {
        existing.oldText += seg.text;
      } else if (seg.type === 'ins') {
        existing.newText += seg.text;
      }
      if (seg.reason && !existing.reason) existing.reason = seg.reason;
      if (seg.legalBasis?.length) {
        existing.legalBasis = Array.from(new Set([...existing.legalBasis, ...seg.legalBasis]));
      }
      if (seg.verifications?.length) {
        const covered = new Set(existing.verifications.map((v) => v.citation.text.toLowerCase()));
        for (const v of seg.verifications) {
          if (!covered.has(v.citation.text.toLowerCase())) {
            existing.verifications.push(v);
            covered.add(v.citation.text.toLowerCase());
          }
        }
      }
      if (seg.needsVerification || hasOpenVerificationFlag(existing.verifications)) {
        existing.needsVerification = true;
      }
      if (seg.detectedCitations?.length) {
        existing.detectedCitations = Array.from(
          new Set([...existing.detectedCitations, ...seg.detectedCitations])
        );
      }
      if (existing.oldText && existing.newText) {
        existing.kind = 'edit';
      }
    } else {
      const kind: TrackedChangeSummary['kind'] = para.isNewTrackedParagraph
        ? 'insert_paragraph'
        : seg.type === 'del'
          ? 'delete'
          : 'edit';
      const verifications = [...(seg.verifications ?? para.verifications ?? [])];
      const needsVerification =
        verifications.length > 0
          ? hasOpenVerificationFlag(verifications)
          : Boolean(seg.needsVerification || para.needsVerification);

      map.set(changeId, {
        changeId,
        anchorId: para.anchorId,
        locationLabel,
        kind,
        author: seg.author || para.trackedAuthor || 'Asystent',
        date: seg.date || para.trackedDate || new Date().toISOString(),
        oldText: seg.type === 'del' ? seg.text : '',
        newText: seg.type === 'ins' ? seg.text : '',
        reason: seg.reason || para.reason || '',
        legalBasis: seg.legalBasis ?? para.legalBasis ?? [],
        needsVerification,
        detectedCitations: seg.detectedCitations ?? [],
        verifications,
        resolutionMessage,
      });
    }
    const raw = seg.rawRevisionXml || seg.rawInlineXml;
    if (!raw) continue;
    for (const summary of nestedRevisionSummaries(raw, para.anchorId, locationLabel, nestedOccurrences)) {
      if (!map.has(summary.changeId)) map.set(summary.changeId, summary);
    }
  }
}

export class OoxmlEditorAdapter implements EditorAdapter {
  async loadDocx(buffer: ArrayBuffer, meta?: Partial<DocumentModel>): Promise<DocumentModel> {
    return parseDocxBuffer(buffer, meta);
  }

  async exportDocx(
    model: DocumentModel,
    baseZipBytes?: Uint8Array | Buffer
  ): Promise<ArrayBuffer> {
    const bytes = await serializeModelToDocxBuffer(model, baseZipBytes);
    return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  }

  async getStructuredSnapshot(model: DocumentModel, lawyerAuthor?: string, options: { exportBlockers?: boolean } = {}): Promise<DocumentSnapshot> {
    const anchors: SnapshotAnchor[] = [];
    const changesMap = new Map<string, TrackedChangeSummary>();
    const packageOccurrences = new Map<string, number>();
    const storyChanges = getStoryChangeSummaries(model, lawyerAuthor);
    const storyAnchors = new Set(storyChanges.map(({ anchorId }) => anchorId));

    for (const block of model.blocks) {
      if (block.kind === 'paragraph') {
        const label = deriveLocationLabel(block, block.anchorId);
        anchors.push({
          anchorId: block.anchorId,
          kind: 'paragraph',
          style: block.style,
          locationLabel: label,
          visibleText: getNormalizedParagraphText(block),
          hasTrackedChanges: storyAnchors.has(block.anchorId) || block.segments.some((s) => s.type !== 'text'),
          hasAutoNumbering: block.hasAutoNumbering,
          ...(block.segments.some((s) => s.hidden) ? { hasHiddenText: true } : {}),
        });
        collectTrackedChangesFromParagraph(block, label, changesMap, lawyerAuthor);
        addBodyPropertyRevisions(block, label, changesMap, packageOccurrences);
      } else if (block.kind === 'table') {
        for (const row of block.rows) {
          for (const cell of row.cells) {
            for (const para of cell.paragraphs) {
              const label = `Tabela ${block.tableId.replace('tbl_', '')}, w.${row.rowIndex + 1} kol.${cell.colIndex + 1}`;
              anchors.push({
                anchorId: para.anchorId,
                kind: 'table_cell',
                style: para.style,
                locationLabel: label,
                visibleText: getNormalizedParagraphText(para),
                hasTrackedChanges: storyAnchors.has(para.anchorId) || para.segments.some((s) => s.type !== 'text'),
                hasAutoNumbering: para.hasAutoNumbering,
                ...(para.segments.some((s) => s.hidden) ? { hasHiddenText: true } : {}),
                tableId: block.tableId,
                rowIndex: row.rowIndex,
                colIndex: cell.colIndex,
              });
              collectTrackedChangesFromParagraph(para, label, changesMap, lawyerAuthor);
              addBodyPropertyRevisions(para, label, changesMap, packageOccurrences);
            }
          }
        }
      }
    }

    // P3000: the scan for export blockers is skipped when the caller discards them (options.exportBlockers === false).
    const exportBlockers = options.exportBlockers === false ? undefined : getClientExportBlockerLists(model, lawyerAuthor);
    return {
      docId: model.docId,
      fileName: model.fileName,
      docRevision: model.docRevision,
      mode: model.mode,
      anchors,
      trackedChanges: [...changesMap.values(), ...storyChanges.filter((change) => !changesMap.has(change.changeId))],
      ...(exportBlockers ? { clientExportBlockers: exportBlockers.redline, cleanExportBlockers: exportBlockers.clean } : {}),
      comments: model.comments,
    };
  }

  async applyTrackedEdit(model: DocumentModel, cmd: ValidatedEditCommand): Promise<ApplyResult> {
    const found = findParagraphByAnchor(model.blocks, cmd.anchorId);
    if (!found) {
      return {
        status: 'rejected',
        reason: `nie zastosowano: brak kotwicy ${cmd.anchorId}`,
      };
    }
    return this.applyTextEdit(model, found.paragraph, {
      ...cmd,
      newText: applyPolishTypographyToText(cmd.newText),
    }, true);
  }

  private applyTextEdit(model: DocumentModel, para: ParagraphBlock, cmd: ValidatedEditCommand, track: boolean): ApplyResult {
    const editBlock = findOverlappingEditBlock(para, cmd.matchStart, cmd.matchEnd, cmd.author);
    if (editBlock) return { status: 'rejected', reason: editBlock };
    const changeId = track ? nextId('chg') : undefined;
    const nowIso = new Date().toISOString();
    const insertion = cmd.matchStart === cmd.matchEnd;
    const nextSegments: TextSegment[] = [];
    let visiblePos = 0;
    let replacementEmitted = false;
    let previousFormat: RunText['runFormat'];
    let deletion: TextSegment | undefined;
    const meta = {
      author: cmd.author,
      date: nowIso,
      changeId,
      reason: cmd.reason,
      legalBasis: cmd.legalBasis,
      needsVerification: cmd.needsVerification,
      detectedCitations: cmd.detectedCitations,
      verifications: cmd.verifications,
    };

    const emitReplacement = (runFormat: RunText['runFormat']) => {
      if (replacementEmitted) return;
      replacementEmitted = true;
      if (!cmd.newText) return;
      nextSegments.push(track
        ? { ...meta, id: nextId('seg'), type: 'ins', text: cmd.newText, runFormat }
        : { id: nextId('seg'), type: 'text', text: cmd.newText, runFormat });
    };

    for (const seg of para.segments) {
      if (seg.type === 'del') {
        nextSegments.push(seg);
        continue;
      }

      const segStart = visiblePos;
      const segEnd = visiblePos + seg.text.length;
      visiblePos = segEnd;

      if (insertion && segStart === cmd.matchStart && seg.text) {
        emitReplacement(seg.rawInlineXml ? previousFormat : segmentRuns(seg)[0]?.runFormat);
      }
      if (seg.rawInlineXml || segEnd <= cmd.matchStart || segStart >= cmd.matchEnd) {
        nextSegments.push(seg);
        if (seg.rawInlineXml) deletion = undefined;
        if (!seg.rawInlineXml && seg.text) previousFormat = segmentRuns(seg).at(-1)?.runFormat;
        continue;
      }

      if (segStart < cmd.matchStart) {
        nextSegments.push(sliceSegment(seg, 0, cmd.matchStart - segStart));
      }

      const start = Math.max(0, cmd.matchStart - segStart);
      const affected = sliceRuns(seg, start, cmd.matchEnd - segStart);
      if (track && affected.length) {
        if (!deletion) {
          deletion = { ...meta, id: nextId('seg'), type: 'del', text: '', revisionRuns: [] };
          nextSegments.push(deletion);
        }
        deletion.revisionRuns!.push(...affected);
        deletion.text += affected.map(({ text }) => text).join('');
      }
      const format = insertion ? sliceRuns(seg, start, start + 1)[0]?.runFormat : affected[0]?.runFormat;
      emitReplacement(format);

      if (segEnd > cmd.matchEnd) {
        nextSegments.push(sliceSegment(seg, cmd.matchEnd - segStart, seg.text.length));
      }
    }

    if (insertion && visiblePos === cmd.matchStart) emitReplacement(previousFormat);
    if (!replacementEmitted) {
      return {
        status: 'rejected',
        reason: `nie zastosowano: nie udało się zmapować zakresu [${cmd.matchStart}, ${cmd.matchEnd}] w ${cmd.anchorId}`,
      };
    }

    para.segments = mergeAdjacentPlainSegments(nextSegments);
    markAnchorDirty(model, para);
    model.docRevision += 1;
    model.metadata.lastModifiedBy = cmd.author;

    return {
      status: 'applied',
      changeId,
      anchorId: para.anchorId,
      docRevision: model.docRevision,
      needsVerification: cmd.needsVerification,
      detectedCitations: cmd.detectedCitations,
      verifications: cmd.verifications,
    };
  }

  async insertTrackedParagraph(
    model: DocumentModel,
    cmd: ValidatedInsertParagraphCommand
  ): Promise<ApplyResult> {
    const idx = model.blocks.findIndex((b) =>
      b.kind === 'paragraph' ? b.anchorId === cmd.afterAnchorId : b.tableId === cmd.afterAnchorId
    );
    if (idx === -1) {
      return {
        status: 'rejected',
        reason: `nie zastosowano: nie znaleziono kotwicy ${cmd.afterAnchorId}`,
      };
    }

    const existingIds = new Set(
      model.blocks
        .filter((b): b is ParagraphBlock => b.kind === 'paragraph')
        .map((b) => b.anchorId)
    );
    let seq = existingIds.size + 1;
    while (existingIds.has(`p_${String(seq).padStart(3, '0')}`)) {
      seq++;
    }
    const newAnchorId = `p_${String(seq).padStart(3, '0')}`;
    const changeId = nextId('chg');
    const nowIso = new Date().toISOString();
    const polishedText = applyPolishTypographyToText(cmd.text);

    const newParagraph: ParagraphBlock = {
      kind: 'paragraph',
      anchorId: newAnchorId,
      style: cmd.style,
      dirty: true,
      isNewTrackedParagraph: true,
      trackedAuthor: cmd.author,
      trackedDate: nowIso,
      trackedChangeId: changeId,
      reason: cmd.reason,
      legalBasis: cmd.legalBasis,
      needsVerification: cmd.needsVerification,
      verifications: cmd.verifications,
      segments: [
        {
          id: nextId('seg'),
          type: 'ins',
          text: polishedText,
          author: cmd.author,
          date: nowIso,
          changeId,
          reason: cmd.reason,
          legalBasis: cmd.legalBasis,
          needsVerification: cmd.needsVerification,
          detectedCitations: cmd.detectedCitations,
          verifications: cmd.verifications,
        },
      ],
    };

    model.blocks.splice(idx + 1, 0, newParagraph);
    markAnchorDirty(model, newParagraph);
    model.docRevision += 1;
    model.metadata.lastModifiedBy = cmd.author;

    return {
      status: 'applied',
      changeId,
      anchorId: newAnchorId,
      docRevision: model.docRevision,
      needsVerification: cmd.needsVerification,
      detectedCitations: cmd.detectedCitations,
      verifications: cmd.verifications,
    };
  }

  async addComment(model: DocumentModel, cmd: ValidatedCommentCommand): Promise<ApplyResult> {
    const targetAnchor = cmd.replyToCommentId
      ? (() => {
          const parent = model.comments.find((c) => c.id === cmd.replyToCommentId);
          return parent && !parent.noRangeInFile ? parent.anchorId : undefined;
        })()
      : cmd.anchorId;
    const reason = targetAnchor
      ? findParagraphByAnchor(model.blocks, targetAnchor)?.paragraph.paragraphRewriteBlocker
      : undefined;
    if (reason) return { status: 'rejected', reason };
    const nowIso = new Date().toISOString();

    if (cmd.replyToCommentId) {
      const parent = model.comments.find((c) => c.id === cmd.replyToCommentId);
      if (!parent) {
        return {
          status: 'rejected',
          reason: `nie zastosowano: nie znaleziono wątku ${cmd.replyToCommentId}`,
        };
      }
      const replyId = nextId('reply');
      parent.replies.push({
        id: replyId,
        author: cmd.author,
        initials: deriveInitials(cmd.author),
        date: nowIso,
        body: cmd.body,
        legalBasis: cmd.legalBasis,
        needsVerification: cmd.needsVerification,
        detectedCitations: cmd.detectedCitations,
        verifications: cmd.verifications,
      });
      model.commentsDirty = true;
      model.docRevision += 1;
      return {
        status: 'applied',
        commentId: replyId,
        anchorId: parent.anchorId,
        docRevision: model.docRevision,
        needsVerification: cmd.needsVerification,
        detectedCitations: cmd.detectedCitations,
        verifications: cmd.verifications,
      };
    }

    const commentId = nextId('comm');
    const thread: CommentThread = {
      id: commentId,
      anchorId: cmd.anchorId,
      quote: cmd.quote,
      author: cmd.author,
      initials: deriveInitials(cmd.author),
      date: nowIso,
      body: cmd.body,
      category: cmd.category,
      legalBasis: cmd.legalBasis,
      needsVerification: cmd.needsVerification,
      detectedCitations: cmd.detectedCitations,
      verifications: cmd.verifications,
      replies: [],
    };
    model.comments.push(thread);
    model.commentsDirty = true;
    model.docRevision += 1;

    return {
      status: 'applied',
      commentId,
      anchorId: cmd.anchorId,
      docRevision: model.docRevision,
      needsVerification: cmd.needsVerification,
      detectedCitations: cmd.detectedCitations,
      verifications: cmd.verifications,
    };
  }

  private nestedRefusal(model: DocumentModel, changeId: string): ApplyResult | undefined {
    if (!changeId.startsWith('nested:')) return undefined;
    const paragraphs = model.blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block] : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)));
    for (const para of paragraphs) {
      const label = deriveLocationLabel(para, para.anchorId);
      const nestedOccurrences = new Map<string, number>();
      for (const segment of para.segments) {
        if (segment.type === 'text' || segment.moveRevision) continue;
        const raw = segment.rawRevisionXml || segment.rawInlineXml;
        if (!raw) continue;
        const summary = nestedRevisionSummaries(raw, para.anchorId, label, nestedOccurrences).find((item) => item.changeId === changeId);
        if (!summary) continue;
        return { status: 'rejected', reason: summary.resolutionMessage ?? nestedRevisionBlockMessage(label) };
      }
    }
    return { status: 'rejected', reason: 'Nie ma już zagnieżdżonej zmiany o podanym identyfikatorze. Odśwież listę zmian.' };
  }

  private inlineResolutionRefusal(model: DocumentModel, changeId: string): ApplyResult | undefined {
    const paragraphs = model.blocks.flatMap((block) =>
      block.kind === 'paragraph' ? [block] : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)));
    for (const para of paragraphs) {
      for (const segment of para.segments) {
        if ((segment.changeId || segment.id) !== changeId) continue;
        const reason = segmentRevisionAuthorBlockMessage(segment, deriveLocationLabel(para, para.anchorId)) ??
          para.paragraphRewriteBlocker;
        if (reason) return { status: 'rejected', reason };
      }
    }
    return undefined;
  }

  async acceptChange(model: DocumentModel, changeId: string, lawyerAuthor?: string): Promise<ApplyResult> {
    const nested = this.nestedRefusal(model, changeId);
    if (nested) return nested;
    const authorship = this.inlineResolutionRefusal(model, changeId);
    if (authorship) return authorship;
    const xmlResult = resolveStoryChange(model, changeId, 'accept', lawyerAuthor) ?? resolveBodyXmlChange(model, changeId, 'accept');
    if (xmlResult) return xmlResult;
    if (changeHidesInnerMarkup(model, changeId)) {
      return { status: 'rejected', reason: 'TropWord nie może rozstrzygnąć tej zmiany.' };
    }

    let touched = false;
    const processPara = (para: ParagraphBlock): boolean => {
      const has = para.segments.some((s) => (s.changeId || s.id) === changeId);
      if (!has) return false;
      touched = true;
      const next: TextSegment[] = [];
      for (const seg of para.segments) {
        if ((seg.changeId || seg.id) !== changeId) {
          next.push(seg);
          continue;
        }
        if (seg.type === 'ins') {
          next.push(...segmentRuns(seg).map((run): TextSegment => ({ ...run, id: nextId('seg'), type: 'text' })));
        }
      }
      para.segments = mergeAdjacentPlainSegments(next);
      if (para.trackedChangeId === changeId) {
        para.isNewTrackedParagraph = false;
        para.trackedChangeId = undefined;
        para.needsVerification = false;
      }
      markAnchorDirty(model, para);
      return true;
    };

    for (const block of model.blocks) {
      if (block.kind === 'paragraph') {
        processPara(block);
      } else {
        for (const r of block.rows) {
          for (const c of r.cells) {
            for (const p of c.paragraphs) {
              processPara(p);
            }
          }
        }
      }
    }

    if (!touched) {
      return { status: 'rejected', reason: `Nie znaleziono zmiany ${changeId}` };
    }

    model.docRevision += 1;
    return { status: 'applied', changeId, docRevision: model.docRevision };
  }

  async rejectChange(model: DocumentModel, changeId: string, lawyerAuthor?: string): Promise<ApplyResult> {
    const nested = this.nestedRefusal(model, changeId);
    if (nested) return nested;
    const authorship = this.inlineResolutionRefusal(model, changeId);
    if (authorship) return authorship;
    const xmlResult = resolveStoryChange(model, changeId, 'reject', lawyerAuthor) ?? resolveBodyXmlChange(model, changeId, 'reject');
    if (xmlResult) return xmlResult;
    if (changeHidesInnerMarkup(model, changeId)) {
      return { status: 'rejected', reason: 'TropWord nie może rozstrzygnąć tej zmiany.' };
    }

    let touched = false;
    const processPara = (para: ParagraphBlock): boolean => {
      const has = para.segments.some((s) => (s.changeId || s.id) === changeId);
      if (!has) return false;
      touched = true;
      const next: TextSegment[] = [];
      for (const seg of para.segments) {
        if ((seg.changeId || seg.id) !== changeId) {
          next.push(seg);
          continue;
        }
        if (seg.type === 'del') {
          next.push(...segmentRuns(seg).map((run): TextSegment => ({ ...run, id: nextId('seg'), type: 'text' })));
        }
      }
      para.segments = mergeAdjacentPlainSegments(next);
      if (para.trackedChangeId === changeId) {
        para.isNewTrackedParagraph = false;
        para.trackedChangeId = undefined;
        para.needsVerification = false;
      }
      markAnchorDirty(model, para);
      return true;
    };

    const nextBlocks: DocumentBlock[] = [];
    for (const block of model.blocks) {
      if (block.kind === 'paragraph') {
        const wasNewPara = block.isNewTrackedParagraph && block.trackedChangeId === changeId;
        processPara(block);
        const empty = block.segments.every((s) => s.type === 'text' && s.text.length === 0 && !s.rawInlineXml);
        if (!(wasNewPara && empty)) {
          nextBlocks.push(block);
        }
      } else {
        for (const r of block.rows) {
          for (const c of r.cells) {
            for (const p of c.paragraphs) {
              processPara(p);
            }
          }
        }
        nextBlocks.push(block);
      }
    }

    if (!touched) {
      return { status: 'rejected', reason: `Nie znaleziono zmiany ${changeId}` };
    }

    model.blocks = nextBlocks;
    model.docRevision += 1;
    return { status: 'applied', changeId, docRevision: model.docRevision };
  }

  async acceptAllChanges(
    model: DocumentModel,
    onlyAuthor?: string
  ): Promise<{ acceptedCount: number; acceptedChangeIds: string[]; docRevision: number }> {
    const { changeIds: acceptedChangeIds } = await this.resolveChangesByAuthor(model, 'accept', onlyAuthor);
    return { acceptedCount: acceptedChangeIds.length, acceptedChangeIds, docRevision: model.docRevision };
  }

  async resolveChangesByAuthor(
    model: DocumentModel,
    action: 'accept' | 'reject',
    onlyAuthor?: string,
    listedChanges?: readonly TrackedChangeSummary[],
    lawyerAuthor?: string,
  ) {
    const changes = listedChanges ?? (await this.getStructuredSnapshot(model, lawyerAuthor)).trackedChanges;
    const targets = onlyAuthor ? changes.filter((change) => change.author === onlyAuthor) : changes;
    // Bulk acceptance never decides a change with an open "do sprawdzenia" flag;
    // such a change must be accepted one by one. Rejecting it stays allowed.
    const flaggedChangeIds = action === 'accept'
      ? [...new Set(targets.filter((change) => change.needsVerification).map(({ changeId }) => changeId))]
      : [];
    if (flaggedChangeIds.length > 0) return { targets, changeIds: [] as string[], flaggedChangeIds };
    // A content-control range also removes the revisions inside it. Resolving
    // those revisions first marks the paragraph dirty and the range is then refused.
    // Paragraph marks patch part.xml directly, so resolve them before inline segment edits.
    const rank = (change: TrackedChangeSummary): number =>
      change.changeId.includes(':w:customXml') ? 0
        : change.oldText === '' && change.newText === '' && /^part:word\/document\.xml:w:(?:ins|del):\d+$/.test(change.changeId) ? 1
        : 2;
    const ordered = [...targets].sort((left, right) => rank(left) - rank(right));
    const resolved = new Set<string>();
    for (const { changeId } of ordered) {
      if (resolved.has(changeId) || changeId.startsWith('pkg:')) continue;
      const result = action === 'accept'
        ? await this.acceptChange(model, changeId, lawyerAuthor)
        : await this.rejectChange(model, changeId, lawyerAuthor);
      if (result.status === 'applied') {
        resolved.add(changeId);
        for (const related of result.relatedChangeIds ?? []) resolved.add(related);
      }
    }
    return { targets, changeIds: targets.filter(({ changeId }) => resolved.has(changeId)).map(({ changeId }) => changeId), flaggedChangeIds };
  }

  applyManualParagraphEdit(
    model: DocumentModel,
    anchorId: string,
    newPlainText: string,
    author: string
  ): ApplyResult {
    const found = findParagraphByAnchor(model.blocks, anchorId);
    if (!found) {
      return { status: 'rejected', reason: `Nie znaleziono kotwicy ${anchorId}` };
    }
    const para = found.paragraph;
    if (/[\r\n]/.test(newPlainText)) {
      return {
        status: 'rejected',
        reason: 'nie zastosowano: zabroniony podział akapitu znakiem nowej linii. Nowy akapit wstaw osobno.',
      };
    }
    const illegal = findXmlIllegalCharacter(newPlainText);
    if (illegal) return { status: 'rejected', reason: xmlIllegalCharacterMessage('newText', illegal) };
    const currentVisible = getNormalizedParagraphText(para);
    if (currentVisible === newPlainText) {
      return { status: 'applied', anchorId, docRevision: model.docRevision };
    }

    const before = Array.from(currentVisible);
    const after = Array.from(newPlainText);
    let prefix = 0;
    while (prefix < before.length && prefix < after.length && before[prefix] === after[prefix]) prefix += 1;
    let oldEnd = before.length;
    let newEnd = after.length;
    while (oldEnd > prefix && newEnd > prefix && before[oldEnd - 1] === after[newEnd - 1]) {
      oldEnd -= 1;
      newEnd -= 1;
    }
    const matchStart = before.slice(0, prefix).join('').length;
    const oldText = before.slice(prefix, oldEnd).join('');
    return this.applyTextEdit(model, para, {
      docId: model.docId,
      anchorId: para.anchorId,
      oldText,
      newText: after.slice(prefix, newEnd).join(''),
      matchStart,
      matchEnd: matchStart + oldText.length,
      author,
      reason: '',
      legalBasis: [],
      needsVerification: false,
      detectedCitations: [],
      verifications: [],
    }, model.mode === 'review');
  }
}

export const editorAdapter = new OoxmlEditorAdapter();
