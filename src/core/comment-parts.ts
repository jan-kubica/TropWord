import JSZip from 'jszip';
import path from 'node:path/posix';
import { applyXmlEdits, type XmlEdit } from './ooxml-structure';
import { declaredAsUtf8, decodeXmlBytes } from './xml-text';
import { contentTypeOf, readContentTypes, xmlPartNames } from './xml-parts';
import { flattenScoped, isWordElement, scopeXml } from './xml-scope';
import { asReadOnlyZip, isReadOnlyZip, readZipPackage, type ReadOnlyZip } from './zip-cache';

/**
 * R4c: the parts that hold comments (comments, commentsExtended, commentsIds, commentsExtensible) and the people
 * records are found by the TYPE of the relationship that points to them, never by a file name: a package may call
 * the comments part anything. A part under the usual name that no relationship points to is found too (packages
 * written by simple generators), so that nothing a name would have found before is lost.
 */
export type CommentPartKind = 'comments' | 'extended' | 'ids' | 'extensible' | 'people';

/**
 * R4e: exact relationship types (Transitional and Strict) and exact content types, never a suffix: a relationship of a
 * custom type that merely ends in `/comments` is not a comments part and is left alone.
 */
const relationshipTypes: Record<string, CommentPartKind> = {
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments': 'comments',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/comments': 'comments',
  'http://schemas.microsoft.com/office/2011/relationships/commentsExtended': 'extended',
  'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds': 'ids',
  'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible': 'extensible',
  'http://schemas.microsoft.com/office/2011/relationships/people': 'people',
};
const wordMlContentType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const contentTypes: Record<string, CommentPartKind> = {
  [`${wordMlContentType}comments+xml`]: 'comments',
  [`${wordMlContentType}commentsExtended+xml`]: 'extended',
  [`${wordMlContentType}commentsIds+xml`]: 'ids',
  [`${wordMlContentType}commentsExtensible+xml`]: 'extensible',
  [`${wordMlContentType}people+xml`]: 'people',
};
const usualNames: Record<CommentPartKind, string> = {
  comments: 'word/comments.xml',
  extended: 'word/commentsExtended.xml',
  ids: 'word/commentsIds.xml',
  extensible: 'word/commentsExtensible.xml',
  people: 'word/people.xml',
};

export interface CommentPartMap {
  comments: string[];
  extended: string[];
  ids: string[];
  extensible: string[];
  people: string[];
}

const kindOfType = (type: string): CommentPartKind | undefined => relationshipTypes[type.trim()];

/** True for the exact relationship types of comments, commentsExtended, commentsIds and commentsExtensible (not people). */
export const isCommentRelationshipType = (type: string): boolean => {
  const kind = kindOfType(type);
  return kind !== undefined && kind !== 'people';
};

/** Every internal relationship of the package whose target is not a part of it, as `rels part -> target`. */
export async function danglingRelationships(zip: JSZip | ReadOnlyZip): Promise<string[]> {
  const pkg = asReadOnlyZip(zip);
  const missing: string[] = [];
  for (const name of pkg.paths()) {
    if (!/\.rels$/i.test(name)) continue;
    const xml = await pkg.xmlText(name);
    if (xml === undefined) continue;
    for (const element of flattenScoped(scopeXml(xml))) {
      if (element.local !== 'Relationship') continue;
      const target = element.attributes.find((attribute) => attribute.local === 'Target')?.value;
      const mode = element.attributes.find((attribute) => attribute.local === 'TargetMode')?.value;
      if (!target || mode === 'External') continue;
      const resolved = resolveTarget(name, target);
      if (!pkg.has(resolved)) missing.push(`${name} -> ${resolved}`);
    }
  }
  return missing;
}

export function danglingMessage(missing: readonly string[]): string {
  return `Eksport zablokowany: po usunięciu części pakietu zostały relacje do części, których w pliku nie ma (liczba relacji: ${missing.length}, np. ${missing[0]}). Eksport przerwano, żeby nie zapisać pliku z uszkodzonymi odwołaniami.`;
}

/** Refuses when the package after a removal has a relationship to a missing part that the package before it did not have. */
export async function assertNoNewDanglingRelationships(before: Uint8Array | ArrayBuffer | Buffer, after: Uint8Array | ArrayBuffer | Buffer): Promise<void> {
  const had = new Set(await danglingRelationships(await readZipPackage(before)));
  const added = (await danglingRelationships(await readZipPackage(after))).filter((entry) => !had.has(entry));
  if (added.length > 0) throw new Error(danglingMessage(added));
}

/** Where a relationship target points, as a part name of the package (no leading slash). */
export function resolveTarget(relsPart: string, target: string): string {
  if (target.startsWith('/')) return path.normalize(target.slice(1));
  const sourceDir = path.dirname(path.dirname(relsPart));
  return path.normalize(path.join(sourceDir === '.' ? '' : sourceDir, target));
}

async function relationshipsOf(pkg: ReadOnlyZip): Promise<Array<{ relsPart: string; kind: CommentPartKind; target: string; span: { start: number; end: number } }>> {
  const found: Array<{ relsPart: string; kind: CommentPartKind; target: string; span: { start: number; end: number } }> = [];
  for (const name of pkg.paths()) {
    if (!/\.rels$/i.test(name)) continue;
    const xml = await pkg.xmlText(name);
    if (xml === undefined) continue;
    for (const element of flattenScoped(scopeXml(xml))) {
      if (element.local !== 'Relationship') continue;
      const kind = kindOfType(element.attributes.find((attribute) => attribute.local === 'Type')?.value ?? '');
      const target = element.attributes.find((attribute) => attribute.local === 'Target')?.value;
      const mode = element.attributes.find((attribute) => attribute.local === 'TargetMode')?.value;
      if (!kind || !target || mode === 'External') continue;
      found.push({ relsPart: name, kind, target: resolveTarget(name, target), span: { start: element.span.start, end: element.span.end } });
    }
  }
  return found;
}

async function computeCommentParts(pkg: ReadOnlyZip): Promise<CommentPartMap> {
  const map: CommentPartMap = { comments: [], extended: [], ids: [], extensible: [], people: [] };
  for (const { kind, target } of await relationshipsOf(pkg)) if (pkg.has(target) && !map[kind].includes(target)) map[kind].push(target);
  // By content type too: a part whose content type is the comments type is a comments part, whatever its name.
  const types = await readContentTypes(pkg);
  for (const name of pkg.paths()) {
    const kind = contentTypes[contentTypeOf(types, name) ?? ''];
    if (kind && pkg.has(name) && !map[kind].includes(name)) map[kind].push(name);
  }
  for (const kind of Object.keys(usualNames) as CommentPartKind[]) {
    const name = usualNames[kind];
    if (pkg.has(name) && !Object.values(map).some((names) => names.includes(name))) map[kind].push(name);
  }
  return map;
}

export async function findCommentParts(zip: JSZip | ReadOnlyZip): Promise<CommentPartMap> {
  if (isReadOnlyZip(zip)) return zip.memo('comment-parts:findCommentParts', () => computeCommentParts(zip));
  return computeCommentParts(asReadOnlyZip(zip));
}

/** Removes the parts, every relationship that points to them and their `Override` in the content types. */
export async function removeParts(zip: JSZip, names: readonly string[]): Promise<void> {
  if (names.length === 0) return;
  const gone = new Set(names);
  for (const name of gone) zip.remove(name);
  for (const entry of Object.values(zip.files)) {
    if (entry.dir) continue;
    const isRels = /\.rels$/i.test(entry.name);
    if (!isRels && entry.name !== '[Content_Types].xml') continue;
    const xml = decodeXmlBytes(await entry.async('uint8array'), false);
    const edits: XmlEdit[] = [];
    for (const element of flattenScoped(scopeXml(xml))) {
      if (isRels && element.local === 'Relationship') {
        const target = element.attributes.find((attribute) => attribute.local === 'Target')?.value;
        const mode = element.attributes.find((attribute) => attribute.local === 'TargetMode')?.value;
        if (target && mode !== 'External' && gone.has(resolveTarget(entry.name, target))) edits.push({ span: { start: element.span.start, end: element.span.end }, replacement: '' });
      }
      if (!isRels && element.local === 'Override') {
        const partName = element.attributes.find((attribute) => attribute.local === 'PartName')?.value;
        if (partName && gone.has(partName.replace(/^\//, ''))) edits.push({ span: { start: element.span.start, end: element.span.end }, replacement: '' });
      }
    }
    if (edits.length > 0) zip.file(entry.name, declaredAsUtf8(applyXmlEdits(xml, edits)));
  }
}

const commentMarkup = ['comment', 'comments', 'commentRangeStart', 'commentRangeEnd', 'commentReference'];

export function remnantsMessage(count: number, parts: readonly string[]): string {
  return `Eksport czysty zablokowany: po usunięciu komentarzy w pliku zostały komentarze, ich znaczniki albo odwołania do nich (liczba śladów: ${count}, części: ${parts.join(', ')}). Eksport przerwano, żeby komentarz nie trafił do drugiej strony.`;
}

/**
 * Fail closed for the clean export: after the comments were taken out, no part may hold a comment, a range marker or a
 * reference (by namespace URI, any part, any name), and no relationship or content type may point to a comment part.
 */
export async function assertNoCommentRemnants(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<void> {
  const pkg = await readZipPackage(bytes);
  const traces = new Map<string, number>();
  const note = (name: string) => traces.set(name, (traces.get(name) ?? 0) + 1);
  for (const name of await xmlPartNames(pkg)) {
    const xml = await pkg.xmlText(name);
    if (xml === undefined) continue;
    for (const element of flattenScoped(scopeXml(xml))) {
      if (commentMarkup.some((local) => isWordElement(element, local))) note(name);
    }
  }
  for (const relationship of await relationshipsOf(pkg)) if (relationship.kind !== 'people') note(relationship.relsPart);
  if (traces.size > 0) throw new Error(remnantsMessage([...traces.values()].reduce((sum, count) => sum + count, 0), [...traces.keys()].sort()));
}
