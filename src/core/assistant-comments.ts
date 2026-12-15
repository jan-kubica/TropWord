import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import { normaliseAuthorName } from './author-name';
import { applyXmlEdits, commentPart, wordXmlPart, type XmlEdit } from './ooxml-structure';
import { assertNoNewDanglingRelationships, findCommentParts, removeParts } from './comment-parts';
import { dropPeopleOf } from './assistant-people';
import { countParagraphParaIds, isUsableParaIdValue } from './comment-para-ids';
import { xmlPartNames } from './xml-parts';
import { declaredAsUtf8, decodeXmlBytes } from './xml-text';
import { readZipPackage, type ReadOnlyZip } from './zip-cache';
import {
  flattenScoped,
  isWordElement,
  scopedAttribute,
  scopedAttributeValues,
  scopeXml,
  word14Namespace,
  word15Namespace,
  wordCommentExtensibleNamespace,
  wordCommentIdsNamespace,
  wordNamespaces,
  type ScopedElement,
} from './xml-scope';

/**
 * KOM-05 / A24: the comments of the assistant are internal by default. A redline export that leaves them out
 * takes each of them out of every part: the comment itself, its range markers and its reference in the text, and
 * its entries in commentsExtended / commentsIds / commentsExtensible. Comments of other authors stay byte for byte.
 */
export interface AssistantCommentCounts {
  /** Comments and replies written by the assistant. */
  total: number;
  /** Assistant comments that another author replied to; those cannot be left out without orphaning the reply. */
  withForeignReplies: number;
}

interface CommentInfo {
  part: string;
  id: string;
  authors: string[];
  paraIds: string[];
  /** A reply of the older engine is marked by `[reply:ID]` at the start of its text instead of commentsExtended. */
  replyTo?: string;
  /** The text of the comment (R4h: identity and fingerprints are made of what the comment says, not of its package number). */
  text: string;
  element: ScopedElement;
}

/** Names are read by namespace URI (R4b): a prefix other than `w`, `w14`, `w15`, ... means the same thing. */
const authorNamespaces = [...wordNamespaces, word15Namespace, wordCommentExtensibleNamespace];

function readComments(part: string, xml: string): CommentInfo[] {
  return flattenScoped(scopeXml(xml)).filter((element) => isWordElement(element, 'comment')).map((element) => ({
    part,
    id: scopedAttribute(element, wordNamespaces, 'id') ?? '',
    authors: scopedAttributeValues(element, authorNamespaces, 'author'),
    paraIds: flattenScoped(element.children).filter((child) => isWordElement(child, 'p')).flatMap((child) => {
      const id = scopedAttribute(child, [word14Namespace], 'paraId');
      return id ? [id] : [];
    }),
    replyTo: /^\s*\[reply:([^\]]+)\]/.exec(xml.slice(element.span.start, element.span.end).replace(/<[^>]+>/g, ''))?.[1]?.replace(/^c_/, ''),
    text: xml.slice(element.span.openEnd, element.span.closeStart).replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim(),
    element,
  }));
}

async function readText(pkg: ReadOnlyZip, name: string): Promise<string | undefined> {
  return pkg.xmlText(name);
}

/** paraId of a comment -> paraId of the comment it answers, from commentsExtended (every such part of the package). */
function readParents(xmls: ReadonlyArray<string | undefined>): Map<string, string> {
  const parents = new Map<string, string>();
  for (const xml of xmls) {
    if (!xml) continue;
    for (const element of flattenScoped(scopeXml(xml))) {
      if (element.local !== 'commentEx' || element.ns !== word15Namespace) continue;
      const paraId = scopedAttribute(element, [word15Namespace], 'paraId');
      const parent = scopedAttribute(element, [word15Namespace], 'paraIdParent');
      if (paraId && parent) parents.set(paraId, parent);
    }
  }
  return parents;
}

function assistantComments(comments: CommentInfo[], assistant: string): CommentInfo[] {
  const wanted = normaliseAuthorName(assistant);
  // A comment whose author attributes contradict each other is nobody's: it stays, and the export refuses it with its own sentence.
  return comments.filter((comment) => comment.authors.length > 0 && comment.authors.every((author) => author === comment.authors[0]) && normaliseAuthorName(comment.authors[0]) === wanted);
}

async function readAll(pkg: ReadOnlyZip, names: readonly string[]): Promise<Array<[string, string]>> {
  const out: Array<[string, string]> = [];
  for (const name of names) {
    const xml = await readText(pkg, name);
    if (xml !== undefined) out.push([name, xml]);
  }
  return out;
}

/** Comments of the assistant in XML parts that no relationship or content type marks as comments (the export refuses them). */
const COMMENT_ELEMENT_TAG = /<(?:[^\s<>:/!?]+:)?comment(?=\s|\/|>)/;

async function countOrphanAssistantComments(pkg: ReadOnlyZip, commentParts: readonly string[], assistant: string): Promise<number> {
  const key = `assistant-comments:orphans:${assistant}:${commentParts.join('\u0000')}`;
  return pkg.memo(key, async () => {
    let count = 0;
    for (const name of await xmlPartNames(pkg)) {
      if (commentParts.includes(name)) continue;
      const xml = await readText(pkg, name);
      if (!xml || !COMMENT_ELEMENT_TAG.test(xml)) continue;
      count += assistantComments(readComments(name, xml), assistant).length;
    }
    return count;
  });
}

/**
 * R4f: the durable ids (commentsExtensible) of the comments of the assistant: durableId -> commentsIds paraId -> comment.
 * A durable id that cannot be linked to a comment is not in the set (its timestamp is left as it is).
 */
export async function assistantDurableIds(bytes: Uint8Array | ArrayBuffer | Buffer, assistant = 'Asystent'): Promise<Set<string>> {
  const pkg = await readZipPackage(bytes);
  const parts = await findCommentParts(pkg);
  const comments = (await readAll(pkg, parts.comments)).flatMap(([name, xml]) => readComments(name, xml));
  const paraIds = new Set(assistantComments(comments, assistant).flatMap((comment) => comment.paraIds));
  const durable = new Set<string>();
  for (const [, xml] of await readAll(pkg, parts.ids)) {
    for (const element of flattenScoped(scopeXml(xml))) {
      if (element.local !== 'commentId' || element.ns !== wordCommentIdsNamespace) continue;
      const paraId = scopedAttribute(element, [wordCommentIdsNamespace], 'paraId');
      const id = scopedAttribute(element, [wordCommentIdsNamespace], 'durableId');
      if (paraId && id && paraIds.has(paraId)) durable.add(id);
    }
  }
  return durable;
}

export async function countAssistantComments(
  bytes: Uint8Array | ArrayBuffer | Buffer,
  assistant = 'Asystent',
): Promise<AssistantCommentCounts> {
  const pkg = await readZipPackage(bytes);
  const parts = await findCommentParts(pkg);
  const comments = (await readAll(pkg, parts.comments)).flatMap(([name, xml]) => readComments(name, xml));
  if (comments.length === 0) return { total: await countOrphanAssistantComments(pkg, parts.comments, assistant), withForeignReplies: 0 };
  const own = assistantComments(comments, assistant);
  const parents = readParents((await readAll(pkg, parts.extended)).map(([, xml]) => xml));
  return { total: own.length + await countOrphanAssistantComments(pkg, parts.comments, assistant), withForeignReplies: foreignReplyTargets(comments, own, parents).size };
}

function foreignReplyTargets(comments: CommentInfo[], own: CommentInfo[], parents: Map<string, string>): Set<string> {
  const ownIds = new Set(own.map((comment) => comment.id));
  const ownParas = new Map<string, string>();
  for (const comment of own) for (const paraId of comment.paraIds) ownParas.set(paraId, comment.id);
  const targets = new Set<string>();
  for (const comment of comments) {
    if (ownIds.has(comment.id)) continue;
    const parent = comment.paraIds.map((paraId) => parents.get(paraId)).find(Boolean);
    const target = parent && ownParas.get(parent);
    if (target) targets.add(target);
  }
  return targets;
}

export function foreignRepliesMessage(count: number): string {
  return `Nie można wyłączyć komentarzy Asystenta z wersji dla drugiej strony: liczba komentarzy Asystenta, na które odpowiedział inny autor: ${count}. Usunięcie ich zostawiłoby odpowiedzi bez komentarza, na który odpowiadają. Włącz komentarze Asystenta do eksportu albo usuń odpowiedzi w Wordzie.`;
}

export interface ExcludedComments {
  buffer: Uint8Array;
  /** Comments and replies taken out of the package (of every author). */
  removed: number;
  /** Of those, the ones written by the assistant. */
  removedAssistant: number;
}

/** A thread that starts with a comment of the assistant: that comment and every reply under it, whoever wrote the reply (R4g D9). */
export interface AssistantThreadInfo {
  /** The id the window shows for the thread (`c_` and the number of the comment). */
  id: string;
  /** Comments of the assistant in the thread, the first one included. */
  comments: number;
  /** Replies in the thread that another author wrote. */
  repliesByOthers: number;
  /** R4h A: SHA-256 of who wrote what in the thread (author and text of every comment, in the order of the file). */
  fingerprint: string;
  /** The package ids (`c_` and w:id) of every comment in the thread, the first one included. */
  memberIds: string[];
}

export interface ExcludeOptions {
  /** Threads of the assistant that stay in the file (ids from `listAssistantThreads`); every other thread of the assistant leaves. */
  keep?: ReadonlySet<string>;
  /** All threads of the assistant stay (the lawyer sends them all); `internal` comments still leave. */
  keepAll?: boolean;
  /** Only these threads of the assistant leave; nothing else is touched (deleting a thread in the editor). */
  only?: ReadonlySet<string>;
  /** R4g B5: comments the lawyer marked internal (`c_` ids or durable ids); each leaves with its replies. */
  internal?: ReadonlySet<string>;
}

interface ThreadStructure {
  comments: CommentInfo[];
  own: CommentInfo[];
  parentOf(comment: CommentInfo): CommentInfo | undefined;
  descendants(comment: CommentInfo): CommentInfo[];
  /** The first comment of the thread a comment of the assistant belongs to: its topmost ancestor written by the assistant. */
  rootOf(comment: CommentInfo): CommentInfo;
}

function threadStructure(comments: CommentInfo[], own: CommentInfo[], parents: Map<string, string>): ThreadStructure {
  const byPara = new Map<string, CommentInfo>();
  const byId = new Map<string, CommentInfo>();
  for (const comment of comments) {
    byId.set(comment.id, comment);
    for (const paraId of comment.paraIds) byPara.set(paraId, comment);
  }
  const parentOf = (comment: CommentInfo): CommentInfo | undefined => {
    for (const paraId of comment.paraIds) {
      const parent = byPara.get(parents.get(paraId) ?? '');
      if (parent && parent !== comment) return parent;
    }
    const marked = comment.replyTo ? byId.get(comment.replyTo) : undefined;
    return marked && marked !== comment ? marked : undefined;
  };
  const children = new Map<CommentInfo, CommentInfo[]>();
  for (const comment of comments) {
    const parent = parentOf(comment);
    if (parent) children.set(parent, [...(children.get(parent) ?? []), comment]);
  }
  const descendants = (comment: CommentInfo): CommentInfo[] => {
    const seen = new Set<CommentInfo>([comment]);
    const order: CommentInfo[] = [];
    const walk = (current: CommentInfo) => {
      for (const child of children.get(current) ?? []) {
        if (seen.has(child)) continue;
        seen.add(child);
        order.push(child);
        walk(child);
      }
    };
    walk(comment);
    return order;
  };
  const ownSet = new Set(own);
  const rootOf = (comment: CommentInfo): CommentInfo => {
    let top = comment;
    const seen = new Set<CommentInfo>([comment]);
    for (let parent = parentOf(comment); parent && !seen.has(parent); parent = parentOf(parent)) {
      seen.add(parent);
      if (ownSet.has(parent)) top = parent;
    }
    return top;
  };
  return { comments, own, parentOf, descendants, rootOf };
}

const threadId = (comment: CommentInfo): string => `c_${comment.id}`;

async function readStructure(pkg: ReadOnlyZip, assistant: string) {
  const parts = await findCommentParts(pkg);
  const commentTexts = await readAll(pkg, parts.comments);
  const comments = commentTexts.flatMap(([name, xml]) => readComments(name, xml));
  const own = assistantComments(comments, assistant);
  const extendedTexts = await readAll(pkg, parts.extended);
  const structure = threadStructure(comments, own, readParents(extendedTexts.map(([, xml]) => xml)));
  return { parts, commentTexts, comments, own, extendedTexts, structure };
}

/** The threads that start with a comment of the assistant, with their numbers (the export screen and the deletion show them). */
export async function listAssistantThreads(bytes: Uint8Array | ArrayBuffer | Buffer, assistant = 'Asystent'): Promise<AssistantThreadInfo[]> {
  const { own, structure } = await readStructure(await readZipPackage(bytes), assistant);
  const roots = [...new Set(own.map((comment) => structure.rootOf(comment)))];
  return roots.map((root) => {
    const members = [root, ...structure.descendants(root)];
    const mine = members.filter((member) => own.includes(member)).length;
    const ordered = structure.comments.filter((comment) => members.includes(comment));
    const fingerprint = createHash('sha256').update(JSON.stringify(ordered.map((comment) => [comment.authors[0] ?? '', comment.text]))).digest('hex');
    return { id: threadId(root), comments: mine, repliesByOthers: members.length - mine, fingerprint, memberIds: ordered.map(threadId) };
  });
}

/** R4h A: every comment with what identifies it besides its package number: author, text and, when the package has one, the durable id. */
export interface CommentRecord {
  id: string;
  author: string;
  text: string;
  durableId?: string;
  /**
   * The w14:paraId of the comment's paragraphs that can tell the comment from every other one: a threads links through paraId
   * (commentsExtended paraIdParent), not through w:id. A paraId that appears twice in the package, or is not below 0x80000000
   * (the rule of the format), is left out; the validators of Word do not catch a duplicate, so it is checked here.
   */
  paraIds: string[];
}

export async function listCommentRecords(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<CommentRecord[]> {
  const pkg = await readZipPackage(bytes);
  const parts = await findCommentParts(pkg);
  const comments = (await readAll(pkg, parts.comments)).flatMap(([name, xml]) => readComments(name, xml));
  const durable = new Map((await listCommentIdentities(bytes)).map((identity) => [identity.id, identity.durableId]));
  // R4j: unique in the whole package, counted by the namespace of the element (a paragraph written as <foo:p> counts).
  const seen = await countParagraphParaIds(pkg);
  return comments.map((comment) => ({
    id: threadId(comment),
    author: comment.authors[0] ?? '',
    text: comment.text,
    durableId: durable.get(threadId(comment)),
    paraIds: comment.paraIds.filter((paraId) => isUsableParaIdValue(paraId) && seen.get(paraId.toUpperCase()) === 1).map((paraId) => paraId.toUpperCase()),
  }));
}

/** Every comment of the package with the id the window shows and, when the package has one, its durable id (R4g B5). */
export async function listCommentIdentities(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<Array<{ id: string; author: string; durableId?: string }>> {
  const pkg = await readZipPackage(bytes);
  const parts = await findCommentParts(pkg);
  const comments = (await readAll(pkg, parts.comments)).flatMap(([name, xml]) => readComments(name, xml));
  const durableByPara = new Map<string, string>();
  for (const [, xml] of await readAll(pkg, parts.ids)) {
    for (const element of flattenScoped(scopeXml(xml))) {
      if (element.local !== 'commentId' || element.ns !== wordCommentIdsNamespace) continue;
      const paraId = scopedAttribute(element, [wordCommentIdsNamespace], 'paraId');
      const durable = scopedAttribute(element, [wordCommentIdsNamespace], 'durableId');
      if (paraId && durable) durableByPara.set(paraId, durable);
    }
  }
  return comments.map((comment) => ({
    id: threadId(comment),
    author: comment.authors[0] ?? '',
    durableId: comment.paraIds.map((paraId) => durableByPara.get(paraId)).find(Boolean),
  }));
}

/**
 * Takes comments out of the package: by default every thread of the assistant (R4g D9: the comment and all its replies,
 * whoever wrote them, so no reply is left without its comment); `options` keeps chosen threads (D6), removes only chosen ones
 * (deleting a thread) or adds comments the lawyer marked internal (B5). The parts are found by the type of their
 * relationship. When no comment is left in the package, the comment parts, their relationships and their content types go.
 */
export async function excludeAssistantComments(
  bytes: Uint8Array | ArrayBuffer | Buffer,
  assistant = 'Asystent',
  options: ExcludeOptions = {},
): Promise<ExcludedComments> {
  const pkg = await readZipPackage(bytes);
  const original = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes as ArrayBuffer);
  const { parts, commentTexts, comments, own, extendedTexts, structure } = await readStructure(pkg, assistant);

  const leaving = new Set<CommentInfo>();
  const take = (root: CommentInfo) => { leaving.add(root); structure.descendants(root).forEach((member) => leaving.add(member)); };
  if (!options.keepAll) {
    for (const root of new Set(own.map((comment) => structure.rootOf(comment)))) {
      const id = threadId(root);
      if (options.only ? options.only.has(id) : !options.keep?.has(id)) take(root);
    }
  }
  if (!options.only && options.internal && options.internal.size > 0) {
    const durable = new Map((await listCommentIdentities(original)).map((identity) => [identity.id, identity.durableId]));
    for (const comment of comments) {
      if (options.internal.has(threadId(comment)) || options.internal.has(durable.get(threadId(comment)) ?? '\u0000')) take(comment);
    }
  }
  const members = comments.filter((comment) => leaving.has(comment));
  const removedAssistant = members.filter((comment) => own.includes(comment)).length;
  if (members.length === 0) {
    // An assistant comment in a part that no relationship points to is not ours to find: the export refuses it
    // (unless the lawyer sends every comment of the assistant, or the call only deletes chosen threads).
    if (!options.keepAll && !options.only) await assertNoTraceOf(original, new Set(), new Set(), new Set(), assistant);
    return { buffer: original, removed: 0, removedAssistant: 0 };
  }

  const zip = await JSZip.loadAsync(bytes);
  const ids = new Set(members.map((comment) => comment.id));
  const paraIds = new Set(members.flatMap((comment) => comment.paraIds));
  const write = (name: string, xml: string) => zip.file(name, declaredAsUtf8(xml));
  const whole = (element: ScopedElement): XmlEdit => ({ span: { start: element.span.start, end: element.span.end }, replacement: '' });
  const durableIds = new Set<string>();
  for (const [, xml] of await readAll(pkg, parts.ids)) {
    for (const element of flattenScoped(scopeXml(xml))) {
      if (element.local !== 'commentId' || element.ns !== wordCommentIdsNamespace) continue;
      const paraId = scopedAttribute(element, [wordCommentIdsNamespace], 'paraId');
      const durable = scopedAttribute(element, [wordCommentIdsNamespace], 'durableId');
      if (paraId && paraIds.has(paraId) && durable) durableIds.add(durable);
    }
  }
  const commentRelated = [...parts.comments, ...parts.extended, ...parts.ids, ...parts.extensible];

  if (members.length === comments.length) {
    // Nothing of the comments is left: the parts, their relationships and their content types are not left either.
    await removeParts(zip, commentRelated);
  } else {
    for (const [name, xml] of commentTexts) {
      const edits = members.filter((comment) => comment.part === name).map((comment) => whole(comment.element));
      if (edits.length) write(name, applyXmlEdits(xml, edits));
    }
    // Entries keyed by paraId: commentsExtended (paraId), commentsIds (paraId, durableId), commentsExtensible (durableId).
    for (const [names, entry, namespace, attribute, wanted] of [
      [parts.extended, 'commentEx', word15Namespace, 'paraId', paraIds],
      [parts.ids, 'commentId', wordCommentIdsNamespace, 'paraId', paraIds],
      [parts.extensible, 'commentExtensible', wordCommentExtensibleNamespace, 'durableId', durableIds],
    ] as const) {
      for (const [name, xml] of await readAll(pkg, names)) {
        const edits = flattenScoped(scopeXml(xml))
          .filter((element) => element.local === entry && element.ns === namespace && wanted.has(scopedAttribute(element, [namespace], attribute) ?? ''))
          .map(whole);
        if (edits.length) write(name, applyXmlEdits(xml, edits));
      }
    }
  }

  // Range markers and references in every part that can hold them (body, headers, footers, notes).
  for (const name of pkg.paths()) {
    if (!wordXmlPart.test(name) || commentPart.test(name) || commentRelated.includes(name)) continue;
    const xml = await readText(pkg, name);
    if (!xml || !/comment(?:Range|Reference)/.test(xml)) continue;
    const edits: XmlEdit[] = [];
    const visit = (element: ScopedElement) => {
      const id = scopedAttribute(element, wordNamespaces, 'id') ?? '';
      if ((isWordElement(element, 'commentRangeStart') || isWordElement(element, 'commentRangeEnd')) && ids.has(id)) {
        edits.push(whole(element));
        return;
      }
      if (isWordElement(element, 'r')) {
        const references = element.children.filter((child) => isWordElement(child, 'commentReference'));
        const mine = references.filter((child) => ids.has(scopedAttribute(child, wordNamespaces, 'id') ?? ''));
        if (mine.length > 0) {
          const onlyReferences = element.children.every((child) => isWordElement(child, 'rPr') || isWordElement(child, 'commentReference'));
          if (onlyReferences && mine.length === references.length) edits.push(whole(element));
          else for (const reference of mine) edits.push(whole(reference));
          return;
        }
      }
      element.children.forEach(visit);
    };
    scopeXml(xml).forEach(visit);
    if (edits.length) write(name, applyXmlEdits(xml, edits));
  }

  let buffer = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  // R4h D: a person whose every comment left the file keeps no record in people.xml (the assistant's record is the export layer's).
  const staying = new Set(comments.filter((comment) => !leaving.has(comment)).map((comment) => normaliseAuthorName(comment.authors[0] ?? '')));
  const gone = new Set(members.map((comment) => comment.authors[0] ?? '').filter((author) => author && !own.some((mine) => mine.authors[0] === author) && !staying.has(normaliseAuthorName(author))));
  buffer = (await dropPeopleOf(buffer, gone)).buffer;
  await assertNoTraceOf(buffer, ids, paraIds, durableIds, assistant);
  await assertNoNewDanglingRelationships(original, buffer);
  return { buffer, removed: members.length, removedAssistant };
}

/**
 * Fail closed: after the removal, no part of the package may still mention a comment that was meant to be left out, and no
 * comment of the assistant may sit in a part that no relationship points to (an orphan). The scan reads every XML part,
 * by namespace URI, whatever the name of the part or the prefix; a trace the removal did not reach stops the export
 * instead of reaching the other side.
 */
async function assertNoTraceOf(
  bytes: Uint8Array,
  ids: ReadonlySet<string>,
  paraIds: ReadonlySet<string>,
  durableIds: ReadonlySet<string>,
  assistant: string,
): Promise<void> {
  const pkg = await readZipPackage(bytes);
  const known = await findCommentParts(pkg);
  const commentParts = new Set(known.comments);
  const wanted = normaliseAuthorName(assistant);
  const traces = new Map<string, number>();
  for (const name of await xmlPartNames(pkg)) {
    const xml = await pkg.xmlText(name);
    if (xml === undefined) continue;
    for (const element of flattenScoped(scopeXml(xml))) {
      const wordMarkup = ['comment', 'commentRangeStart', 'commentRangeEnd', 'commentReference'].some((local) => isWordElement(element, local));
      const orphanOfAssistant = isWordElement(element, 'comment') && !commentParts.has(name) &&
        scopedAttributeValues(element, authorNamespaces, 'author').some((author) => normaliseAuthorName(author) === wanted);
      const left =
        orphanOfAssistant ||
        (wordMarkup && ids.has(scopedAttribute(element, wordNamespaces, 'id') ?? '')) ||
        (element.local === 'commentEx' && element.ns === word15Namespace && paraIds.has(scopedAttribute(element, [word15Namespace], 'paraId') ?? '')) ||
        (element.local === 'commentId' && element.ns === wordCommentIdsNamespace && paraIds.has(scopedAttribute(element, [wordCommentIdsNamespace], 'paraId') ?? '')) ||
        (element.local === 'commentExtensible' && element.ns === wordCommentExtensibleNamespace && durableIds.has(scopedAttribute(element, [wordCommentExtensibleNamespace], 'durableId') ?? ''));
      if (left) traces.set(name, (traces.get(name) ?? 0) + 1);
    }
  }
  if (traces.size > 0) throw new Error(leftoverTraceMessage([...traces.values()].reduce((sum, count) => sum + count, 0), [...traces.keys()].sort()));
}

export function leftoverTraceMessage(count: number, parts: readonly string[]): string {
  return `Nie można wyłączyć komentarzy Asystenta z wersji dla drugiej strony: po usunięciu w pliku zostały ślady komentarza (liczba śladów: ${count}, części: ${parts.join(', ')}). Eksport przerwano, żeby komentarz nie trafił do drugiej strony.`;
}
