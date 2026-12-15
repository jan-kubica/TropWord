/**
 * R3: the protocol between the hub and the editing window.
 *
 * The hub is the single source of truth (docs/PLAN-folio.md §1). The window saves the lawyer's edits through
 * `POST /api/documents/:docId/editor-save` with the revision it edited; the hub checks the bytes with the guards
 * below before they replace the working copy. Decisions (accept/reject) go only through the LexDocx panel
 * (owner decision 2), so a save that resolves a change of another author is refused (plan B of the plan: the hub
 * compares the sets of tracked changes before and after the save).
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import type { CommentThread, DocumentModel, DocumentSnapshot } from '../core/types';
import { documentParagraphPlaces } from '../core/ooxml-structure';
import { paraIdAt, w14Prefixes } from '../core/para-ids';
import { decodeXmlBytes } from '../core/xml-text';
import { indexXmlElements } from '../core/xml-spans';
import { polishCount } from '../core/polish';

/** Default wait of the hub for the window's save or acknowledgement before an agent's operation (decision 7). */
export const EDITOR_FLUSH_TIMEOUT_MS = 3000;

/** What the window answers to `editor:flush`. */
export interface EditorFlushAck {
  /** w14:paraId of the paragraphs that still hold edits the window could not save. */
  pendingParaIds: string[];
  /** True when the hub gave up waiting (no answer within the limit). */
  timedOut?: boolean;
  /**
   * R3c: the window has unsaved edits but could not tell in which paragraphs; the hub refuses agent operations on
   * the document.
   */
  unknown?: boolean;
  /** How long the hub waited, in milliseconds. */
  waitedMs?: number;
  /**
   * R3n D3b: w14:paraId of the paragraph that holds the lawyer's caret, named by a window only while the lawyer is
   * active in it (an idle or closed window names none). The assistant's propose_* there is refused.
   */
  caretParaIds?: string[];
  /** R3o S1: the id of this flush; the hub's editor:release after the operation names it. */
  flushId?: string;
}

/** The hub asks the windows of one document to save before an agent's operation; null when no window listens. */
export type EditorFlushGate = (docId: string, docRevision: number) => Promise<EditorFlushAck | null>;

const changeSignature = (change: DocumentSnapshot['trackedChanges'][number]) =>
  JSON.stringify([change.author, change.kind, change.oldText, change.newText]);

function multisetMinus(left: readonly string[], right: readonly string[]): string[] {
  const counts = new Map<string, number>();
  for (const key of right) counts.set(key, (counts.get(key) ?? 0) + 1);
  const out: string[] = [];
  for (const key of left) {
    const n = counts.get(key) ?? 0;
    if (n > 0) counts.set(key, n - 1);
    else out.push(key);
  }
  return out;
}

const authorsOf = (signatures: readonly string[]) =>
  [...new Set(signatures.map((signature) => (JSON.parse(signature) as string[])[0] || 'autor nieznany'))].sort().join(', ');

export const EDITOR_SAVE_PREFIX = 'Nie zapisano poprawek z okna; kopia robocza się nie zmieniła, a poprawki zostały w oknie.';

export function staleRevisionMessage(baseRevision: number, current: number): string {
  return `${EDITOR_SAVE_PREFIX} Okno edytowało wersję ${baseRevision} dokumentu, a dokument ma już wersję ${current} (sprawdzono numer wersji docRevision). Wczytaj aktualną wersję i wprowadź poprawki ponownie.`;
}

export function resolvesChangesMessage(count: number, authors: string): string {
  return `${EDITOR_SAVE_PREFIX} Zapis przyjmuje lub odrzuca zmiany śledzone innych autorów (${polishCount(count, 'zmiana', 'zmiany', 'zmian')}, autorzy: ${authors}); sprawdzono zbiór zmian śledzonych (autor, rodzaj, tekst) przed zapisem i po nim. Zmiany przyjmuje się i odrzuca wyłącznie w panelu TropWord.`;
}

export function foreignAuthoredMessage(count: number, authors: string, lawyer: string): string {
  return `${EDITOR_SAVE_PREFIX} Zapis dodaje zmiany śledzone autora innego niż prawnik „${lawyer}” (${polishCount(count, 'zmiana', 'zmiany', 'zmian')}, autorzy: ${authors}); sprawdzono autora każdej nowej zmiany śledzonej.`;
}

export function untrackedEditMessage(anchorId: string): string {
  return `${EDITOR_SAVE_PREFIX} W trybie „review” zapis zmienia tekst bez śledzenia zmian (pierwsza różnica: ${anchorId}); sprawdzono tekst dokumentu z usunięciami i bez wstawek przed zapisem i po nim; akapit podzielony Enterem ze śledzeniem liczy się jako jeden.`;
}

export function removedCommentsMessage(count: number, authors: string): string {
  return `${EDITOR_SAVE_PREFIX} Zapis usuwa komentarze innych autorów (${polishCount(count, 'komentarz', 'komentarze', 'komentarzy')}, autorzy: ${authors}); sprawdzono autora i treść każdego komentarza przed zapisem i po nim.`;
}

export function removedPartsMessage(parts: readonly string[]): string {
  return `${EDITOR_SAVE_PREFIX} Zapis usuwa części pakietu .docx: ${parts.join(', ')} (sprawdzono listę części pakietu przed zapisem i po nim).`;
}

export const UNKNOWN_EDITING_MESSAGE =
  'nie zastosowano: okno TropWord ma niezapisane poprawki prawnika, ale nie ustaliło, w których akapitach (nie udało się porównać treści okna z ostatnią wersją zapisaną w Hubie); dokument się nie zmienił. Spróbuj ponownie, gdy prawnik zapisze poprawki.';

/** R3n D3b: the assistant's operation targets the paragraph in which the lawyer is writing (owner decision D3). */
export function caretParagraphMessage(anchorIds: readonly string[]): string {
  return `nie zastosowano: prawnik ma kursor w ${anchorIds.length === 1 ? 'akapicie' : 'akapitach'} ${anchorIds.join(', ')}, ${anchorIds.length === 1 ? 'którego' : 'których'} dotyczy ta operacja, i może w ${anchorIds.length === 1 ? 'nim' : 'nich'} właśnie pisać (okno zgłosiło akapit z kursorem w odpowiedzi na prośbę o zapis przed operacją); dokument się nie zmienił. Zaproponuj zmianę w innym akapicie albo spróbuj ponownie, gdy prawnik przejdzie do innego akapitu.`;
}

export function editingFragmentMessage(anchorIds: readonly string[]): string {
  return `nie zastosowano: prawnik ma w oknie TropWord niezapisane poprawki w ${anchorIds.length === 1 ? 'akapicie' : 'akapitach'} ${anchorIds.join(', ')}, ${anchorIds.length === 1 ? 'którego' : 'których'} dotyczy ta operacja (okno zgłosiło je w odpowiedzi na prośbę o zapis przed operacją); dokument się nie zmienił. Spróbuj ponownie, gdy prawnik zapisze poprawki.`;
}

/**
 * Plan B of decision 2: compares what the window sent with the hub's state. Returns the refusal sentence, or null.
 * - every tracked change of an author other than the lawyer must stay (else the save decided it);
 * - every new tracked change must be the lawyer's;
 * - comments of other authors must stay.
 */
export function describeEditorSaveRefusal(
  before: { model: DocumentModel; snapshot: DocumentSnapshot },
  after: { model: DocumentModel; snapshot: DocumentSnapshot },
  lawyer: string,
  splitParts: ReadonlyArray<{ author: string; texts: readonly string[] }> = [],
  /** R3l: new changes of other authors found in the saved XML (analyzeIdentity); undefined when not known. */
  xmlAddedForeign?: number,
): string | null {
  const lawyerKey = lawyer.trim();
  const isLawyer = (author: string) => author.trim() === lawyerKey;
  const beforeChanges = before.snapshot.trackedChanges.filter((c) => !isLawyer(c.author)).map(changeSignature);
  const afterChanges = after.snapshot.trackedChanges.filter((c) => !isLawyer(c.author)).map(changeSignature);
  // R3b: removed or changed changes are judged by identity (editor-save-identity.ts), not by signature here.
  const added = multisetMinus(afterChanges, beforeChanges);
  // R3k D2 / R3l: the parts of a change split by the lawyer's typing (found by position in the XML, analyzeIdentity)
  // are that change, not new changes of its author; each part text is allowed once.
  const removedOld = new Set(multisetMinus(beforeChanges, afterChanges).map((signature) => (JSON.parse(signature) as string[])[2]));
  for (const split of splitParts) {
    for (const text of split.texts) {
      const at = added.findIndex((signature) => {
        const [a, , o, n] = JSON.parse(signature) as string[];
        return a === split.author && n === text && (o === '' || removedOld.has(o));
      });
      if (at !== -1) added.splice(at, 1);
    }
  }
  // R3l: the list groups changes differently when the lawyer types next to a change (e.g. at the edge of an assistant
  // insertion); when the saved XML holds no new change of another author, such a regrouping is not a new change.
  if (xmlAddedForeign === 0) added.length = 0;
  if (added.length > 0) return foreignAuthoredMessage(added.length, authorsOf(added), lawyerKey);

  // R3c: the review-mode text-before-changes check reads R paragraphs from the XML (editor-save-identity.ts).

  const comments = (snapshot: DocumentSnapshot) => snapshot.comments.flatMap((thread) => [
    [thread.author, thread.body] as const,
    ...thread.replies.map((reply) => [reply.author, reply.body] as const),
  ]).filter(([author]) => !isLawyer(author)).map((pair) => JSON.stringify(pair));
  const lostComments = multisetMinus(comments(before.snapshot), comments(after.snapshot));
  if (lostComments.length > 0) return removedCommentsMessage(lostComments.length, authorsOf(lostComments));
  return null;
}

/** Parts of the package present before the save and missing after it. */
export async function removedPackageParts(before: Uint8Array, after: Uint8Array): Promise<string[]> {
  const [left, right] = await Promise.all([JSZip.loadAsync(before), JSZip.loadAsync(after)]);
  const names = (zip: JSZip) => new Set(Object.values(zip.files).filter((entry) => !entry.dir).map((entry) => entry.name));
  const kept = names(right);
  return [...names(left)].filter((name) => !kept.has(name)).sort();
}

/** paraId → anchor of the paragraph in these bytes (the window knows paraIds, the hub and the agent know anchors). */
export async function anchorsForParaIds(bytes: Uint8Array, paraIds: readonly string[]): Promise<string[]> {
  if (paraIds.length === 0) return [];
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.file('word/document.xml');
  if (!part) return [];
  const xml = decodeXmlBytes(await part.async('uint8array'), false);
  const wanted = new Set(paraIds.map((id) => id.toUpperCase()));
  const out = new Set<string>();
  const prefixes = w14Prefixes(xml);
  for (const place of documentParagraphPlaces(xml)) {
    const id = paraIdAt(xml, place.start, prefixes);
    if (id && wanted.has(id)) out.add(place.anchorId);
  }
  return [...out];
}

/** anchor → w14:paraId of its paragraph in these bytes (the panel's change cards scroll the window by paraId). */
export async function paraIdsByAnchor(bytes: Uint8Array): Promise<Record<string, string>> {
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.file('word/document.xml');
  if (!part) return {};
  const xml = decodeXmlBytes(await part.async('uint8array'), false);
  const out: Record<string, string> = {};
  const prefixes = w14Prefixes(xml);
  for (const place of documentParagraphPlaces(xml)) {
    const id = paraIdAt(xml, place.start, prefixes);
    if (id && !(place.anchorId in out)) out[place.anchorId] = id;
  }
  return out;
}

/** Anchor ids an agent operation targets; `*` for an operation over the whole document. */
export function agentTargetAnchors(toolName: string, args: Record<string, unknown>): string[] | null {
  if (toolName === 'propose_edit' || toolName === 'propose_comment') return [String(args.anchorId ?? '')];
  if (toolName === 'propose_insert_paragraph') return [String(args.afterAnchorId ?? '')];
  if (toolName === 'propose_batch') {
    if (!Array.isArray(args.steps) || args.steps.length === 0) return null;
    const targets: string[] = [];
    for (const raw of args.steps) {
      if (!raw || typeof raw !== 'object') continue;
      const step = raw as { tool?: unknown; args?: unknown };
      const stepArgs = step.args && typeof step.args === 'object' ? (step.args as Record<string, unknown>) : null;
      if (!stepArgs) continue;
      if (step.tool === 'propose_edit' || step.tool === 'propose_comment') {
        targets.push(String(stepArgs.anchorId ?? ''));
      } else if (step.tool === 'propose_insert_paragraph') {
        targets.push(String(stepArgs.afterAnchorId ?? ''));
      }
    }
    return targets.length > 0 ? targets : null;
  }
  if (toolName === 'apply_typography') return ['*'];
  return null;
}

function resolveSingleTargetParagraphs(
  xml: string,
  places: ReturnType<typeof documentParagraphPlaces>,
  toolName: string,
  args: Record<string, unknown>,
  comments: readonly CommentThread[],
): string[] {
  const named = agentTargetAnchors(toolName, args) ?? [];
  const out = new Set<string>(named);
  const under = (anchor: string) => {
    if (!anchor) return;
    for (const place of places) if (place.anchorId === anchor || place.anchorId.startsWith(`${anchor}.`)) out.add(place.anchorId);
  };
  if (toolName === 'propose_comment' && typeof args.replyToCommentId === 'string' && args.replyToCommentId) {
    const thread = comments.find(
      (candidate) => candidate.id === args.replyToCommentId || candidate.replies.some((r) => r.id === args.replyToCommentId),
    );
    if (!thread) return [...out];
    out.delete(String(args.anchorId ?? ''));
    under(thread.anchorId);
    const ooxmlId = thread.ooxmlId ?? thread.id.replace(/^c_/, '');
    const escaped = ooxmlId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const markers = [...xml.matchAll(new RegExp(`<w:comment(?:RangeStart|RangeEnd|Reference)\\b[^>]*\\bw:id="${escaped}"`, 'g'))].map((m) => m.index);
    if (markers.length) {
      const from = Math.min(...markers);
      const to = Math.max(...markers);
      for (const place of places) if (place.end > from && place.start <= to) out.add(place.anchorId);
    }
    return [...out];
  }
  if (toolName === 'propose_insert_paragraph' && /^tbl_\d+$/.test(named[0] ?? '')) {
    // R3p B3b: folio anchors the insert to the paragraph after the table (it inserts before it).
    const table = named[0]!;
    const cell = places.find((place) => place.anchorId.startsWith(`${table}.`));
    const body = indexXmlElements(xml).find((e) => e.name === 'w:document')?.children.find((e) => e.name === 'w:body');
    const children = body?.children ?? [];
    const at = cell ? children.findIndex((e) => e.name === 'w:tbl' && e.start <= cell.start && cell.start < e.end) : -1;
    const next = at >= 0 ? children[at + 1] : undefined;
    const after = next?.name === 'w:p' ? places.find((place) => place.start === next.start) : undefined;
    if (after) out.add(after.anchorId);
    return [...out];
  }
  for (const anchor of named) under(anchor);
  return [...out];
}

/**
 * R3o B3: the paragraphs (anchors of these bytes) an agent operation will really modify or anchor to, resolved the way
 * the engines resolve its arguments, so the caret and unsaved-paragraph refusals hold for the real target and not only
 * for the anchor the arguments name:
 * - an anchor names its paragraph, and a shorter id (a table-cell alias `tbl_N.r_R.c_C`, which the validator resolves
 *   to the first paragraph of the cell) names every paragraph under it;
 * - a comment reply lands in the parent thread: the paragraphs from its first to its last marker (commentRangeStart,
 *   commentRangeEnd, commentReference) and the thread's anchor; the `anchorId` a reply names is not used by it;
 * - an insert after a table (`tbl_N`) lands right before the body paragraph that follows the table, which folio uses as
 *   its insertion reference, so the target is that paragraph (R3p B3b).
 * `*` for an operation over the whole document; null for an operation that is not an agent's proposal.
 */
export async function agentTargetParagraphs(
  bytes: Uint8Array,
  toolName: string,
  args: Record<string, unknown>,
  comments: readonly CommentThread[],
): Promise<string[] | null> {
  const named = agentTargetAnchors(toolName, args);
  if (!named || named.includes('*')) return named;
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.file('word/document.xml');
  if (!part) return named;
  const xml = decodeXmlBytes(await part.async('uint8array'), false);
  const places = documentParagraphPlaces(xml);
  if (toolName === 'propose_batch' && Array.isArray(args.steps)) {
    const out = new Set<string>();
    for (const raw of args.steps) {
      if (!raw || typeof raw !== 'object') continue;
      const step = raw as { tool?: unknown; args?: unknown };
      if (typeof step.tool !== 'string' || !step.args || typeof step.args !== 'object') continue;
      for (const anchor of resolveSingleTargetParagraphs(xml, places, step.tool, step.args as Record<string, unknown>, comments)) {
        out.add(anchor);
      }
    }
    return [...out];
  }
  return resolveSingleTargetParagraphs(xml, places, toolName, args, comments);
}

/**
 * D18: resolves real target paragraphs for each step of a `propose_batch` call in a single unzip pass,
 * keyed by step index, so caret/unsaved refusals name both the paragraph(s) and the conflicting step(s).
 */
export async function agentTargetParagraphsByStep(
  bytes: Uint8Array,
  steps: ReadonlyArray<{ index: number; tool: string; args: Record<string, unknown> }>,
  comments: readonly CommentThread[],
): Promise<Map<number, string[]>> {
  const result = new Map<number, string[]>();
  if (steps.length === 0) return result;
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.file('word/document.xml');
  if (!part) {
    for (const step of steps) {
      result.set(step.index, agentTargetAnchors(step.tool, step.args) ?? []);
    }
    return result;
  }
  const xml = decodeXmlBytes(await part.async('uint8array'), false);
  const places = documentParagraphPlaces(xml);
  for (const step of steps) {
    result.set(step.index, resolveSingleTargetParagraphs(xml, places, step.tool, step.args, comments));
  }
  return result;
}

/** Anchors of pending edits that the operation targets (`*` targets the whole document). */
export function anchorsOverlap(pending: readonly string[], targets: readonly string[]): string[] {
  if (targets.includes('*')) return [...pending];
  return pending.filter((anchor) => targets.includes(anchor));
}

/** Size, mtime and sha256 of a file at one moment; `null` for a missing file. */
export interface FileStamp {
  size: number;
  mtimeMs: number;
  sha256: string;
}

export function stampFile(file: string): FileStamp | null {
  let stat: fs.Stats;
  try {
    stat = fs.statSync(file);
  } catch {
    return null;
  }
  const sha256 = crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
  return { size: stat.size, mtimeMs: stat.mtimeMs, sha256 };
}

export interface ExternalChangeInspection {
  /** `unreadable` (break-it 1.6a): the file is there, but it cannot be read (permissions, a lock), so nobody can say whether it changed. */
  change: 'created' | 'removed' | 'changed' | 'unreadable';
  diskSha256: string | null;
}

/**
 * A4 / R-WC3: inspects whether a file changed on disk outside the hub. Size and mtime first;
 * when they moved (or file was created), sha256 decides (a touched file with identical bytes is not a change).
 */
export function inspectExternalChange(file: string, recorded: FileStamp | null): ExternalChangeInspection | null {
  let stat: fs.Stats | undefined;
  try {
    stat = fs.statSync(file);
  } catch {
    stat = undefined;
  }
  if (!stat) return recorded ? { change: 'removed', diskSha256: null } : null;
  if (!recorded) {
    try {
      const diskSha256 = crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
      return { change: 'created', diskSha256 };
    } catch {
      return null;
    }
  }
  if (stat.size === recorded.size && stat.mtimeMs === recorded.mtimeMs) return null;
  let diskSha256: string;
  try {
    diskSha256 = crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
  } catch (error) {
    // Only a file that is really gone is "removed"; one that exists but cannot be read (EACCES, EPERM, a lock) is something else.
    return { change: (error as NodeJS.ErrnoException | undefined)?.code === 'ENOENT' ? 'removed' : 'unreadable', diskSha256: null };
  }
  return diskSha256 === recorded.sha256 ? null : { change: 'changed', diskSha256 };
}

/**
 * A4: did the file change on disk outside the hub? Size and mtime first; when they moved, the sha256 decides (a
 * touched file with the same bytes is not a change). Returns what changed, or null.
 */
export function externalChange(file: string, recorded: FileStamp | null): ExternalChangeInspection['change'] | null {
  return inspectExternalChange(file, recorded)?.change ?? null;
}

export type ExternalChangeOperation = 'save' | 'export' | 'reset' | 'open' | 'watch';

export function externalChangeMessage(
  file: string,
  role: 'oryginał' | 'kopia robocza',
  what: ExternalChangeInspection['change'],
  operation: ExternalChangeOperation = 'save',
): string {
  const how = what === 'removed' ? 'został usunięty' : what === 'created' ? 'pojawił się' : what === 'unreadable' ? 'jest na dysku, ale nie można go odczytać (brak uprawnień do odczytu albo plik zablokowany przez inny program), więc nie wiadomo, czy zmienił się' : 'zmienił się';
  const checked =
    what === 'changed'
      ? 'sprawdzono rozmiar, czas modyfikacji i sumę sha256 pliku'
      : what === 'unreadable'
        ? 'sprawdzono rozmiar i czas modyfikacji pliku; sumy sha256 nie dało się policzyć'
      : 'sprawdzono obecność pliku na dysku względem ostatniego odczytu lub zapisu przez TropWord';
  const prefix =
    operation === 'export'
      ? 'Nie wyeksportowano'
      : operation === 'reset'
        ? 'Nie przywrócono oryginału'
        : operation === 'open' || operation === 'watch'
          ? 'Wykryto zewnętrzną zmianę'
          : 'Nie zapisano';
  const intact =
    operation === 'export'
      ? 'Plik wynikowy nie został zapisany.'
      : operation === 'reset'
        ? 'Kopia robocza nie została usunięta ani nadpisana.'
        : operation === 'open' || operation === 'watch'
          ? 'Otwarta sesja w pamięci nie została automatycznie zastąpiona.'
          : 'Kopia robocza nie została nadpisana.';
  const recovery =
    what === 'unreadable'
      ? 'Sprawdź uprawnienia do pliku i zamknij inne programy, które go używają, a potem spróbuj ponownie albo użyj „Zignoruj i zapisz jako kopię”.'
      : operation === 'watch'
      ? 'Użyj „Przeładuj z dysku”, „Porównaj z wersją na dysku (redline)” albo „Zignoruj i zapisz jako kopię”.'
      : operation === 'open'
        ? 'Użyj „Przeładuj z dysku”, żeby wczytać aktualny plik.'
        : 'Użyj „Przeładuj z dysku”, żeby pracować na aktualnym pliku.';
  const where = what === 'unreadable' ? 'na dysku' : 'na dysku poza TropWord od ostatniego odczytu lub zapisu przez TropWord';
  return `${prefix}: plik „${path.basename(file)}” (${role}) ${how}${what === 'unreadable' ? '' : ` ${where}`} (${checked}). ${intact} ${recovery}`;
}
