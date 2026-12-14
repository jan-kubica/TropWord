import { humanLocationLabel, makeAnchorLabeler } from '../core/anchor-label';
import type { DocumentModel } from '../core/types';

/**
 * Anchor ids in the same order as `snapshot.anchors`: body paragraphs and table-cell paragraphs, document order.
 * Headers, footers and notes are not in that list; their ids are named from the id itself ("Stopka 1", "Przypis 2").
 */
export function anchorIdsInSnapshotOrder(blocks: DocumentModel['blocks']): string[] {
  const ids: string[] = [];
  for (const block of blocks) {
    if (block.kind === 'paragraph') {
      ids.push(block.anchorId);
    } else if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          for (const para of cell.paragraphs) ids.push(para.anchorId);
        }
      }
    }
  }
  return ids;
}

/**
 * Lawyer-facing copy of a refusal or decision sentence. Internal ids (`p_057`, a cell id, a story id) become the
 * same words as on the cards ("akapit N", "tabela 1, wiersz 1, kolumna 1", "Stopka 1"). The number N is the
 * paragraph's place in `anchorIds` (the snapshot anchor order), not the digits of the id. A sentence with no such
 * id is returned unchanged, so MCP reasons that never reach the window can stay on the raw string.
 */
export function humanizeLawyerMessage(message: string, anchorIds: readonly string[]): string {
  if (!message) return message;
  return humanLocationLabel(message, undefined, makeAnchorLabeler(anchorIds))
    .replace(/\bw akapicie akapit (\d+)\b/g, 'w akapicie $1');
}
