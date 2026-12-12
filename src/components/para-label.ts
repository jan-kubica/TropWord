/**
 * Lawyer-facing labels for paragraph anchors.
 * Server/MCP labels carry internal ids like "§ 3 (p_007)" or a bare "p_007".
 * The ids stay available via data-para-id / title; the lawyer sees "§ 3 (akapit 7)" / "akapit 7".
 */
const PARA_ID = /\b(?:[a-z]+_n\d+_)?(?:[a-z]+_)?p_(\d+)\b/i;
const PARA_ID_G = new RegExp(PARA_ID.source, 'gi');

/** "p_007" -> "akapit 7"; other ids (tables, stories) -> null-safe readable text. */
export function humanAnchorLabel(anchorId: string | undefined | null): string {
  if (!anchorId) return '';
  const m = anchorId.match(PARA_ID);
  if (m) return `akapit ${Number.parseInt(m[1], 10)}`;
  return anchorId.replace(/^tbl_/, 'Tabela ');
}

/** Replace internal ids inside a location label with "akapit N". */
export function humanLocationLabel(label: string | undefined | null, anchorId?: string | null): string {
  const text = (label ?? '').trim();
  if (!text) return humanAnchorLabel(anchorId);
  return text.replace(PARA_ID_G, (_all, n: string) => `akapit ${Number.parseInt(n, 10)}`);
}
