import type {
  DocumentModel,
  DocumentSnapshot,
  ParagraphBlock,
  SnapshotAnchor,
  TrackedChangeSummary,
} from './types';
import { deriveLocationLabel, getNormalizedParagraphText } from './anchor-validator';
import { hasOpenVerificationFlag } from './legal-audit';
import { bodyPropertyRevisions, getClientExportBlockerLists, getStoryChangeSummaries, nestedRevisionSummaries } from './docx-model';
import { inlineRevisionBlockMessage } from './revision-authors';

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

/** Anchors, tracked changes, comments and export blockers of a projection (what the MCP answers and the window read). */
export async function getStructuredSnapshot(model: DocumentModel, lawyerAuthor?: string, options: { exportBlockers?: boolean } = {}): Promise<DocumentSnapshot> {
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
        ...(block.stableId ? { stableId: block.stableId } : {}),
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
              ...(para.stableId ? { stableId: para.stableId } : {}),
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
