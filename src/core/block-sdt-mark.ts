import { w14ParaIdOf, w14Prefixes } from './para-ids';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { unescapeXml } from './xml-text';

const REVISION_TAG = /^w:(?:ins|del|moveFrom|moveTo)$/;
const BLOCK_FLOW_CONTAINER = new Set(['w:body', 'w:tc', 'w:txbxContent', 'w:sdtContent']);
const UNSAFE_PPR_DESCENDANT = /^w:(?:sectPr|ins|del|moveFrom|moveTo|tblGridChange|cellIns|cellDel|cellMerge|numberingChange|commentRangeStart|commentRangeEnd|commentReference|bookmarkStart|bookmarkEnd|customXml.*|.*Change)$/;
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

export interface BlockSdtMarkRejectResult {
  xml: string;
  removedParaId?: string;
  targetParaId?: string;
  removedParagraph: XmlElementSpan;
  targetParagraph: XmlElementSpan;
  droppedSdtCount: number;
}

function attrOf(openTag: string, name: string): string | undefined {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = new RegExp(`(?:^|[ \\t\\r\\n])${escaped}[ \\t\\r\\n]*=[ \\t\\r\\n]*(?:"([^"]*)"|'([^']*)')`).exec(openTag);
  return match ? unescapeXml(match[1] ?? match[2] ?? '') : undefined;
}

function scopeBindingsOf(openTag: string): Array<[string, string]> {
  if (!openTag.includes('xmlns') && !openTag.includes('xml:space')) return [];
  const start = /^<[^ \t\r\n/>]+/.exec(openTag)?.[0].length ?? 0;
  const out: Array<[string, string]> = [];
  for (const match of openTag.slice(start).matchAll(/([^ \t\r\n=<>/"']+)[ \t\r\n]*=[ \t\r\n]*("[^"]*"|'[^']*')/g)) {
    const name = match[1]!;
    if (name === 'xmlns' || name.startsWith('xmlns:') || name === 'xml:space') {
      out.push([name, unescapeXml(match[2]!.slice(1, -1))]);
    }
  }
  return out;
}

/**
 * True when a block-level `<w:sdt>` is a disposable suggestion wrapper (Google Docs `goog_rdk_*` or a bare
 * `<w:sdt><w:sdtContent>…</w:sdtContent></w:sdt>` with no semantic `<w:sdtPr>` properties, no `<w:sdtEndPr>`,
 * no revision authorship, and no namespace/xml:space declarations). Semantic Word content controls
 * (`<w:alias>`, `<w:dataBinding>`, `<w:lock>`, `<w:id>`, `<w:date>`, `<w:dropDownList>`, etc.) return false.
 */
export function isDisposableBlockSdt(xml: string, sdt: XmlElementSpan): boolean {
  if (sdt.name !== 'w:sdt') return false;
  const sdtOpen = xml.slice(sdt.start, sdt.openEnd);
  if (/\bw:(?:author|date)\s*=/.test(sdtOpen) || scopeBindingsOf(sdtOpen).length > 0) return false;
  let sdtPr: XmlElementSpan | undefined;
  let sdtContent: XmlElementSpan | undefined;
  for (const child of sdt.children) {
    if (child.name === 'w:sdtPr') {
      if (sdtPr) return false;
      sdtPr = child;
    } else if (child.name === 'w:sdtContent') {
      if (sdtContent) return false;
      sdtContent = child;
    } else {
      return false;
    }
  }
  if (!sdtContent) return false;
  const contentOpen = xml.slice(sdtContent.start, sdtContent.openEnd);
  if (scopeBindingsOf(contentOpen).length > 0) return false;
  if (sdtPr) {
    const prOpen = xml.slice(sdtPr.start, sdtPr.openEnd);
    if (scopeBindingsOf(prOpen).length > 0) return false;
    if (sdtPr.children.length === 0) {
      if (sdtPr.closeStart < sdtPr.end && xml.slice(sdtPr.openEnd, sdtPr.closeStart).trim() !== '') return false;
    } else if (sdtPr.children.length === 1 && sdtPr.children[0]!.name === 'w:tag') {
      const tag = sdtPr.children[0]!;
      const val = attrOf(xml.slice(tag.start, tag.openEnd), 'w:val') ?? '';
      if (!/^goog_rdk_/.test(val)) return false;
    } else {
      return false;
    }
  }
  return true;
}

/**
 * Rejects a single tracked paragraph-mark insertion (`<w:pPr><w:rPr><w:ins w:id="..."/></w:rPr></w:pPr>`) when a
 * block-level `<w:sdt>` boundary separates the marked paragraph from the following paragraph (e.g. Google Docs
 * redline exports). Word semantics: the inserted break (`P1`'s `<w:pPr>`) is removed and `P1`'s body content is
 * prepended verbatim into `P2` (keeping `P2`'s `<w:p>`, `w14:paraId`, and `<w:pPr>`, including any revision on `P2`).
 * Every `<w:sdt>` the merge leaves or enters must satisfy `isDisposableBlockSdt` (a semantic content control is refused);
 * an enclosing one emptied by removing `P1` is dropped.
 *
 * Returns `null` when the mark does not cross a block `<w:sdt>` boundary or when the merge would discard structure
 * (e.g. a non-disposable content control, `<w:sectPr>` or another revision in `P1`'s `<w:pPr>`, or no following `<w:p>`).
 */
export function rejectBlockSdtInsertedMarkXml(xml: string, revisionId: number): BlockSdtMarkRejectResult | null {
  if (!xml.includes('<w:sdt')) return null;
  const targetId = String(revisionId);
  const roots = indexXmlElements(xml);
  const parents = new Map<XmlElementSpan, XmlElementSpan>();
  const matching: XmlElementSpan[] = [];

  const walk = (element: XmlElementSpan, parent?: XmlElementSpan): void => {
    if (element.name === 'mc:Fallback') return;
    if (parent) parents.set(element, parent);
    if (REVISION_TAG.test(element.name) && attrOf(xml.slice(element.start, element.openEnd), 'w:id') === targetId) {
      matching.push(element);
    }
    for (const child of element.children) walk(child, element);
  };
  for (const root of roots) walk(root);

  if (matching.length !== 1) return null;
  const mark = matching[0]!;
  if (mark.name !== 'w:ins' || mark.children.length > 0) return null;
  if (mark.closeStart < mark.end && xml.slice(mark.openEnd, mark.closeStart).trim() !== '') return null;

  const rPr = parents.get(mark);
  const pPr = rPr?.name === 'w:rPr' ? parents.get(rPr) : undefined;
  const p1 = pPr?.name === 'w:pPr' ? parents.get(pPr) : undefined;
  if (!pPr || !p1 || p1.name !== 'w:p' || p1.closeStart === p1.end) return null;

  // Exit any enclosing block <w:sdt> where p1 (or the inner <w:sdt>) is the last child of <w:sdtContent>.
  const exitedSdts: Array<{ sdt: XmlElementSpan; content: XmlElementSpan }> = [];
  let cur: XmlElementSpan = p1;
  while (true) {
    const parent = parents.get(cur);
    if (parent?.name !== 'w:sdtContent') break;
    const sdt = parents.get(parent);
    if (sdt?.name !== 'w:sdt') break;
    if (parent.children[parent.children.length - 1] !== cur) break;
    // Review R1: every content control p1's text would leave must be a disposable wrapper, emptied or not; a semantic Word
    // control (data binding, lock, placeholder, alias/id) keeps its content: refuse rather than move text out of it.
    if (!isDisposableBlockSdt(xml, sdt)) return null;
    exitedSdts.push({ sdt, content: parent });
    cur = sdt;
  }

  const container = parents.get(cur);
  if (!container || !BLOCK_FLOW_CONTAINER.has(container.name)) return null;
  const idx = container.children.indexOf(cur);
  const next = idx >= 0 ? container.children[idx + 1] : undefined;
  if (!next) return null;
  if (xml.slice(cur.end, next.start).trim() !== '') return null;

  // Descend into any immediately following block <w:sdt> to locate the following <w:p>.
  let probe: XmlElementSpan = next;
  let enteredSdtCount = 0;
  while (probe.name === 'w:sdt') {
    // Review R1: never move p1's text into a semantic content control (Word refreshes a data-bound one from its custom XML
    // part, a locked one must not change, a placeholder one would swallow real text).
    if (!isDisposableBlockSdt(xml, probe)) return null;
    const sc = probe.children.find((child) => child.name === 'w:sdtContent');
    if (!sc || sc.children.length === 0) return null;
    if (xml.slice(sc.openEnd, sc.children[0]!.start).trim() !== '') return null;
    probe = sc.children[0]!;
    enteredSdtCount += 1;
  }
  if (probe.name !== 'w:p') return null;
  if (exitedSdts.length === 0 && enteredSdtCount === 0) return null;
  const p2 = probe;

  // Determine the outermost node removed: if removing p1 empties an enclosing block <w:sdt>, drop only disposable ones.
  let nodeToRemove: XmlElementSpan = p1;
  let droppedSdtCount = 0;
  for (const { sdt, content } of exitedSdts) {
    if (content.children.length === 1) {
      if (xml.slice(content.openEnd, nodeToRemove.start).trim() !== '' || xml.slice(nodeToRemove.end, content.closeStart).trim() !== '') {
        return null;
      }
      if (!isDisposableBlockSdt(xml, sdt)) return null;
      nodeToRemove = sdt;
      droppedSdtCount += 1;
    } else {
      break;
    }
  }

  // Never discard a <w:sectPr>, another revision, or a comment/bookmark marker inside p1's <w:pPr>.
  if (p1.children.some((child) => child.name === 'w:sectPr')) return null;
  if (xml.slice(p1.openEnd, pPr.start).trim() !== '') return null;
  const hasUnsafePPrDescendant = (element: XmlElementSpan): boolean => {
    for (const child of element.children) {
      if (child === mark) continue;
      if (UNSAFE_PPR_DESCENDANT.test(child.name)) return true;
      if (/\bw:author\s*=/.test(xml.slice(child.start, child.openEnd))) return true;
      if (hasUnsafePPrDescendant(child)) return true;
    }
    return false;
  };
  if (hasUnsafePPrDescendant(pPr)) return null;

  const p1Content = xml.slice(pPr.end, p1.closeStart);

  // Verify removing p1's open tag will not drop any namespace or xml:space binding needed by p1Content.
  const p2Scope = new Map<string, string>();
  const p2Chain: XmlElementSpan[] = [];
  for (let node: XmlElementSpan | undefined = p2; node; node = parents.get(node)) p2Chain.push(node);
  for (const node of p2Chain.reverse()) {
    for (const [k, v] of scopeBindingsOf(xml.slice(node.start, node.openEnd))) p2Scope.set(k, v);
  }
  for (const [k, v] of scopeBindingsOf(xml.slice(p1.start, p1.openEnd))) {
    if (p2Scope.get(k) === v) continue;
    // Folio sometimes adds xmlns:mc on <w:p> purely for mc:Ignorable="w14"; safe to drop if p1Content doesn't use mc:.
    if (k === 'xmlns:mc' && v === MC_NS && !p1Content.includes('mc:')) continue;
    return null;
  }

  if (nodeToRemove.end > p2.start) return null;

  let p2Replacement: string;
  if (p2.closeStart === p2.end) {
    const open = xml.slice(p2.start, p2.end).replace(/\s*\/>$/, '>');
    p2Replacement = `${open}${p1Content}</w:p>`;
  } else {
    const p2PPr = p2.children.find((child) => child.name === 'w:pPr');
    const insertAt = p2PPr ? p2PPr.end : p2.openEnd;
    p2Replacement = xml.slice(p2.start, insertAt) + p1Content + xml.slice(insertAt, p2.end);
  }

  const nextXml =
    xml.slice(0, nodeToRemove.start) +
    xml.slice(nodeToRemove.end, p2.start) +
    p2Replacement +
    xml.slice(p2.end);

  const prefixes = w14Prefixes(xml);
  return {
    xml: nextXml,
    removedParaId: w14ParaIdOf(xml.slice(p1.start, p1.openEnd), prefixes),
    targetParaId: w14ParaIdOf(xml.slice(p2.start, p2.openEnd), prefixes),
    removedParagraph: p1,
    targetParagraph: p2,
    droppedSdtCount,
  };
}
