import { createContext, useContext } from 'react';

/**
 * Lawyer-facing labels for paragraph anchors.
 * Server/MCP labels carry internal ids like "§ 3 (p_007)" or a bare "p_007". The ids stay available via
 * data-anchor-id / title; the lawyer sees "§ 3 (akapit 7)" / "akapit 7".
 *
 * The number is the paragraph's real place in the body (its position in the snapshot's anchor order), not the
 * digits of the id: a paragraph the assistant inserted gets the next free id (`p_041` placed 8th), and the paragraphs
 * of headers, footers and notes (`footnotes_n2_p_001`) are not body paragraphs at all.
 */
const STORY_ID = /^(header|footer)(\d*)_p_\d+$|^(footnotes|endnotes)_n(\d+)_p_\d+$/i;
// A table cell paragraph: `tbl_1.r_1.c_1.p_0` (also nested tables and the bare cell id `tbl_1.r_1.c_1`).
const TABLE_CELL_ID = /^(tbl_(\d+)|p_\d+)\.r_(\d+)\.c_(\d+)/;
const ID_IN_LABEL = /\b(?:(?:header|footer)\d*_|(?:footnotes|endnotes)_n\d+_)?p_\d+(?:\.r_\d+\.c_\d+)?\b/gi;

export type AnchorLabeler = (anchorId: string) => string;

/** A paragraph's place: the anchor order (document order, body and table cells) gives the number. */
export function makeAnchorLabeler(order?: readonly string[] | null): AnchorLabeler {
  const ordinal = new Map<string, number>();
  if (order) {
    let n = 0;
    for (const id of order) if (!TABLE_CELL_ID.test(id) && !id.startsWith('tbl_')) ordinal.set(id, ++n);
  }
  return (anchorId: string) => {
    const story = anchorId.match(STORY_ID);
    if (story) {
      if (story[1]) return `${/^header/i.test(story[1]) ? 'Nagłówek' : 'Stopka'}${story[2] ? ` ${story[2]}` : ''}`;
      return `${/^footnotes/i.test(story[3]) ? 'Przypis' : 'Przypis końcowy'} ${story[4]}`;
    }
    const cell = anchorId.match(TABLE_CELL_ID);
    if (cell) return `${cell[2] !== undefined ? `tabela ${Number(cell[2]) + 1}, ` : 'tabela, '}wiersz ${Number(cell[3]) + 1}, kolumna ${Number(cell[4]) + 1}`;
    const known = ordinal.get(anchorId);
    if (known !== undefined) return `akapit ${known}`;
    // No order known (a freshly parsed preview, whose ids follow the paragraphs): the digits are the place.
    const digits = order ? undefined : anchorId.match(/^p_(\d+)$/)?.[1];
    return digits ? `akapit ${Number.parseInt(digits, 10)}` : 'akapit';
  };
}

const fallbackLabeler = makeAnchorLabeler(null);

/** The labeler of the open document (App provides it from the snapshot); without a provider: ids give the number. */
export const AnchorLabelContext = createContext<AnchorLabeler>(fallbackLabeler);
export const useAnchorLabeler = (): AnchorLabeler => useContext(AnchorLabelContext);

/** "p_007" -> "akapit 7"; story and table-cell ids get their own words. */
export function humanAnchorLabel(anchorId: string | undefined | null, labeler: AnchorLabeler = fallbackLabeler): string {
  return anchorId ? labeler(anchorId) : '';
}

/** Replace internal ids inside a location label with the lawyer's words. */
export function humanLocationLabel(label: string | undefined | null, anchorId?: string | null, labeler: AnchorLabeler = fallbackLabeler): string {
  const text = (label ?? '').trim();
  if (!text) return humanAnchorLabel(anchorId, labeler);
  return text.replace(ID_IN_LABEL, (id: string) => labeler(id));
}
