import JSZip from 'jszip';
import { declaredAsUtf8, decodeXmlBytes } from './xml-text';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';

/**
 * Matches an author-less `w:tblGridChange` whose recorded previous grid is identical to the current `w:tblGrid`.
 * Only used for packages with duplicated revision IDs (owner decision for Google Docs exports); anything with a
 * `w:author`, or with a different old grid, stays untouched.
 */
const NOOP_GRID_CHANGE = /(<w:tblGrid>((?:<w:gridCol\b[^>]*\/>)*))<w:tblGridChange\b(?![^>]*w:author=)[^>]*>\s*<w:tblGrid>((?:<w:gridCol\b[^>]*\/>)*)<\/w:tblGrid>\s*<\/w:tblGridChange>/g;

export function dropNoOpGridChangesXml(xml: string): string {
  return xml.replace(NOOP_GRID_CHANGE, (all, head: string, current: string, old: string) => (current === old ? head : all));
}

const REVISION_OPEN = /<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|tblPrExChange|trPrChange|tcPrChange|tblGridChange|numberingChange|cellIns|cellDel|cellMerge)\b[^>]*>/g;
const WORD_STORY_XML = /^word\/[^/]+\.xml$/i;

function revisionIdOf(tag: string): string | undefined {
  const match = /\sw:id=(?:"(-?\d+)"|'(-?\d+)')/.exec(tag);
  return match ? (match[1] ?? match[2]) : undefined;
}

function revisionIdsIn(xml: string): string[] {
  const ids: string[] = [];
  for (const match of xml.matchAll(REVISION_OPEN)) {
    const id = revisionIdOf(match[0]);
    if (id !== undefined) ids.push(id);
  }
  return ids;
}

/**
 * True when any revision element across the package's `word/*.xml` parts reuses a `w:id`
 * (e.g. Google Docs exports where multiple tracked changes share the same `w:id`).
 * Packages without duplicated revision IDs keep the strict byte-for-byte rule unchanged.
 */
export function hasDuplicateRevisionIds(parts: ReadonlyArray<{ name: string; xml: string }>): boolean {
  const seen = new Set<string>();
  for (const part of parts) {
    if (!WORD_STORY_XML.test(part.name)) continue;
    for (const id of revisionIdsIn(part.xml)) {
      if (seen.has(id)) return true;
      seen.add(id);
    }
  }
  return false;
}

/**
 * Renumbers duplicated revision `w:id`s across `word/*.xml` so every revision carries a unique id.
 * The first holder of each id keeps it; author, date, content and order are never changed.
 * Comment, bookmark and move-range ids are untouched.
 */
export function uniqueRevisionIdsXml(parts: ReadonlyArray<{ name: string; xml: string }>): Map<string, string> {
  const all = parts.flatMap((part) => (WORD_STORY_XML.test(part.name) ? revisionIdsIn(part.xml) : []));
  if (new Set(all).size === all.length) return new Map();
  let next = Math.max(0, ...all.map(Number)) + 1;
  const seen = new Set<string>();
  const out = new Map<string, string>();
  for (const part of parts) {
    if (!WORD_STORY_XML.test(part.name)) continue;
    const rewritten = part.xml.replace(REVISION_OPEN, (tag) => {
      const id = revisionIdOf(tag);
      if (id === undefined) return tag;
      if (!seen.has(id)) {
        seen.add(id);
        return tag;
      }
      return tag.replace(/(\sw:id=")-?\d+(")|(\sw:id=')-?\d+(')/, (_, a1: string | undefined, a2: string | undefined, b1: string | undefined, b2: string | undefined) => `${a1 ?? b1}${next++}${a2 ?? b2}`);
    });
    if (rewritten !== part.xml) out.set(part.name, rewritten);
  }
  return out;
}

/**
 * Drops content-less run-level revision marks (`w:ins`, `w:del`, `w:moveFrom`, `w:moveTo` with no content,
 * or holding only `w:r` runs without text/content, outside a paragraph mark's `w:rPr`).
 * Paragraph-mark revisions (inside `w:rPr`) and any revision holding text (even whitespace) or non-text
 * run content (`w:tab`, `w:br`, `w:commentReference`, etc.) stay untouched.
 */
export function dropEmptyRevisionMarksXml(xml: string): string {
  const drop: Array<{ start: number; end: number }> = [];
  const visit = (span: XmlElementSpan, parent?: XmlElementSpan) => {
    if (/^w:(?:ins|del|moveFrom|moveTo)$/.test(span.name) && parent?.name !== 'w:rPr') {
      const inner = span.closeStart === span.end ? '' : xml.slice(span.openEnd, span.closeStart)
        .replace(/<w:rPr\b[\s\S]*?<\/w:rPr>|<w:rPr\b[^>]*\/>/g, '')
        .replace(/<w:(?:t|delText)\b[^>]*\/>|<w:(?:t|delText)\b[^>]*><\/w:(?:t|delText)>/g, '')
        .replace(/<\/?w:r\b[^>]*>/g, '');
      if (/^\s*$/.test(inner)) {
        drop.push({ start: span.start, end: span.end });
        return;
      }
    }
    for (const child of span.children) visit(child, span);
  };
  for (const root of indexXmlElements(xml)) visit(root);
  if (drop.length === 0) return xml;
  let out = xml;
  for (const span of drop.sort((a, b) => b.start - a.start)) out = out.slice(0, span.start) + out.slice(span.end);
  return out;
}

/**
 * Applies the duplicate-revision-id normalization (a)+(b)+(c) to an in-memory map of XML parts.
 * Returns the original map unchanged when the package has no duplicated revision IDs.
 */
export function normalizeDuplicateRevisionsParts(parts: Map<string, string>): Map<string, string> {
  const storyParts = [...parts.entries()]
    .filter(([name]) => WORD_STORY_XML.test(name))
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([name, xml]) => ({ name, xml, changed: false }));
  if (!hasDuplicateRevisionIds(storyParts)) return parts;

  for (const part of storyParts) {
    const withoutGrid = part.xml.includes('tblGridChange') ? dropNoOpGridChangesXml(part.xml) : part.xml;
    const next = dropEmptyRevisionMarksXml(withoutGrid);
    if (next !== part.xml) {
      part.xml = next;
      part.changed = true;
    }
  }
  for (const [name, xml] of uniqueRevisionIdsXml(storyParts)) {
    const part = storyParts.find((p) => p.name === name)!;
    part.xml = xml;
    part.changed = true;
  }
  if (!storyParts.some((part) => part.changed)) return parts;
  const out = new Map(parts);
  for (const part of storyParts) {
    if (part.changed) out.set(part.name, part.xml);
  }
  return out;
}

/**
 * Normalizes a `.docx` package ONLY when its revision elements reuse the same `w:id` (e.g. Google Docs exports):
 *   (a) duplicated revision `w:id`s are renumbered to unique values (first holder keeps its id),
 *   (b) content-less revision marks outside `w:rPr` are dropped,
 *   (c) author-less no-op `w:tblGridChange` (old grid == new grid) is dropped.
 * Files without duplicated revision IDs are returned unchanged (strict byte-for-byte rule).
 * The original file on disk is never modified.
 */
export async function normalizeDuplicateRevisions(bytes: Uint8Array): Promise<Uint8Array> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    return bytes; // not a package: the engine reports it
  }
  const names = Object.keys(zip.files).filter((n) => WORD_STORY_XML.test(n) && !zip.files[n]!.dir).sort();
  const parts: Array<{ name: string; xml: string; changed: boolean }> = [];
  for (const name of names) {
    const xml = decodeXmlBytes(await zip.file(name)!.async('uint8array'), false);
    parts.push({ name, xml, changed: false });
  }
  if (!hasDuplicateRevisionIds(parts)) return bytes;

  for (const part of parts) {
    const withoutGrid = part.xml.includes('tblGridChange') ? dropNoOpGridChangesXml(part.xml) : part.xml;
    const next = dropEmptyRevisionMarksXml(withoutGrid);
    if (next !== part.xml) {
      part.xml = next;
      part.changed = true;
    }
  }
  for (const [name, xml] of uniqueRevisionIdsXml(parts)) {
    const part = parts.find((p) => p.name === name)!;
    part.xml = xml;
    part.changed = true;
  }
  const changedParts = parts.filter((p) => p.changed);
  if (changedParts.length === 0) return bytes;
  for (const part of changedParts) zip.file(part.name, declaredAsUtf8(part.xml));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
