/**
 * R3b (items 4 and 7), R3c (item 3): identity of pending tracked changes across a save from the window.
 *
 * The text before changes (the all-rejected view R) is read in "R paragraphs": a paragraph whose mark is an
 * inserted mark (Enter, tracked) belongs to the same R paragraph as the next one, because before the change there
 * was no paragraph break there. The key of an R paragraph is the first of its w14:paraIds that existed before the
 * save (so a split keeps the key whichever half keeps the old paraId).
 *
 * Identity of a change = author, kind (insertion, deletion, inserted or deleted paragraph mark), its own text, the
 * key of its R paragraph, its position in the R paragraph's text, and the key of the closest earlier R paragraph that
 * existed before the save. The lawyer's tracked typing never changes R, so every change of another author keeps
 * its identity unless the save decided it, moved it, or the lawyer typed inside it (judged per change, by
 * position). Other authors' insertions at the same position also keep their relative order.
 *
 * Kept separate from the R2g decision oracle on purpose (small own R-view helper; to be deduplicated later).
 */
import JSZip from 'jszip';
import { decodeXmlBytes, unescapeXml } from '../core/xml-text';
import { withParaIds } from '../core/para-ids';
import { EDITOR_SAVE_PREFIX } from './editor-sync';

type Kind = 'ins' | 'del' | 'para-ins' | 'para-del';

export interface ChangeIdentity {
  author: string;
  kind: Kind;
  text: string;
  /** Index of the w:p in document order. */
  index: number;
  /** Offset in the paragraph's own R text where the change starts (paragraph marks: the end of the paragraph). */
  offset: number;
  /** R3l: the change element's w:id (maps a change to the hub's changeId). */
  id?: string;
}

export interface ParagraphInfo {
  paraId: string;
  /** Text before changes: text outside insertions plus deleted text. */
  rText: string;
  /** The mark is an inserted mark: the paragraph continues in the next one in R. */
  markInserted: boolean;
}

export interface DocumentChanges {
  paragraphs: ParagraphInfo[];
  changes: ChangeIdentity[];
}

const COMPARED = 'porównano autora, rodzaj, tekst, akapit (w14:paraId; akapit podzielony Enterem liczy się jako jeden) i położenie w tekście sprzed zmian';

export function movedOrResolvedMessage(count: number, authors: string): string {
  return `${EDITOR_SAVE_PREFIX} Po zapisie nie ma w tym samym miejscu oczekujących zmian śledzonych innych autorów (liczba zmian: ${count}, autorzy: ${authors}; ${COMPARED}), a prawnik nie pisał w ich miejscu. Zapis przyjmuje, odrzuca albo przenosi te zmiany; zmiany przyjmuje się i odrzuca wyłącznie w panelu TropWord.`;
}

export function insideProposalMessage(count: number, authors: string): string {
  return `${EDITOR_SAVE_PREFIX} Zapis zmienia oczekujące zmiany śledzone innych autorów w miejscu, w którym pisze prawnik (liczba zmian: ${count}, autorzy: ${authors}; ${COMPARED}). Nie można pisać wewnątrz ani w miejscu cudzej propozycji: najpierw przyjmij albo odrzuć tę propozycję w panelu TropWord.`;
}

/** R3l: the parts of a split change could belong to more than one change; the hub does not guess. */
export function ambiguousSplitMessage(count: number, authors: string): string {
  return `${EDITOR_SAVE_PREFIX} Nie da się jednoznacznie ustalić, do której oczekującej zmiany innego autora należą części podzielone pisaniem prawnika (liczba zmian: ${count}, autorzy: ${authors}; ${COMPARED}). Cofnij ostatnie pisanie w tej propozycji albo najpierw przyjmij lub odrzuć ją w panelu TropWord.`;
}

export function ownChangeRemovedMessage(count: number): string {
  return `${EDITOR_SAVE_PREFIX} Zapis cofa oczekujące usunięcia prawnika (tekst albo znak akapitu usunięty ze śledzeniem wraca do dokumentu) w akapitach, w których prawnik nie dopisał nic nowego (liczba zmian: ${count}; ${COMPARED}). Własne usunięcia także przyjmuje się i odrzuca wyłącznie w panelu TropWord; własne wstawki można po prostu skasować.`;
}

const PARAGRAPH = /<w:p\b[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g;
const TOKEN = /<w:(ins|del)\b([^>]*?)(\/?)>|<\/w:(ins|del)>|<w:t\b[^>]*\/>|<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:delText\b[^>]*>([\s\S]*?)<\/w:delText>|<w:tab\b[^>]*\/>/g;

const idOf = (attrs: string) => /\sw:id\s*=\s*"([^"]*)"/.exec(attrs)?.[1];
const authorOf = (attrs: string) => unescapeXml(/\sw:author\s*=\s*"([^"]*)"/.exec(attrs)?.[1] ?? '');

/** All pending tracked changes of word/document.xml, with the R text of every paragraph. */
export async function changeIdentities(bytes: Uint8Array): Promise<DocumentChanges> {
  const zip = await JSZip.loadAsync(await withParaIds(bytes));
  const part = zip.file('word/document.xml');
  if (!part) return { paragraphs: [], changes: [] };
  const xml = decodeXmlBytes(await part.async('uint8array'), false);
  const out: ChangeIdentity[] = [];
  const paragraphs: ParagraphInfo[] = [];
  for (const match of xml.matchAll(PARAGRAPH)) {
    const index = paragraphs.length;
    const paragraph = match[0];
    const paraId = /\sw14:paraId\s*=\s*["']([0-9A-Fa-f]+)["']/.exec(/^<w:p\b[^>]*>/.exec(paragraph)?.[0] ?? '')?.[1]?.toUpperCase() ?? '';
    const pPr = /<w:pPr\b[\s\S]*?<\/w:pPr>/.exec(paragraph)?.[0] ?? '';
    const markRPr = /<w:rPr\b[\s\S]*?<\/w:rPr>/.exec(pPr.replace(/<w:pPrChange\b[\s\S]*?<\/w:pPrChange>/g, ''))?.[0] ?? '';
    const markIns = /<w:ins\b([^>]*)>/.exec(markRPr);
    const markDel = /<w:del\b([^>]*)>/.exec(markRPr);
    const body = pPr ? paragraph.replace(pPr, '') : paragraph;
    const stack: ChangeIdentity[] = [];
    let rText = '';
    for (const token of body.matchAll(TOKEN)) {
      if (token[1]) {
        if (token[3] === '/') continue;
        const change: ChangeIdentity = { author: authorOf(token[2]), kind: token[1] as Kind, text: '', index, offset: rText.length, id: idOf(token[2]) };
        stack.push(change);
        out.push(change);
      } else if (token[4]) {
        stack.pop();
      } else {
        const text = token[5] !== undefined ? unescapeXml(token[5]) : token[6] !== undefined ? unescapeXml(token[6]) : token[0].startsWith('<w:tab') ? '\t' : '';
        const current = stack[stack.length - 1];
        if (current) current.text += text;
        // QA R4: text deleted inside an insertion (a refinement of a proposal) was never in the text before changes.
        if (!current || (current.kind === 'del' && !stack.some((open) => open.kind === 'ins'))) rText += text;
      }
    }
    if (markIns) out.push({ author: authorOf(markIns[1]), kind: 'para-ins', text: '', index, offset: rText.length, id: idOf(markIns[1]) });
    if (markDel) out.push({ author: authorOf(markDel[1]), kind: 'para-del', text: '', index, offset: rText.length });
    paragraphs.push({ paraId, rText, markInserted: Boolean(markIns) });
  }
  return { paragraphs, changes: out };
}

interface RParagraph {
  key: string;
  /** Key of the closest earlier R paragraph that existed before the save. */
  after: string;
  text: string;
  /** Index of the first w:p of the R paragraph. */
  first: number;
}

/** R paragraphs and, for every w:p, its R paragraph and the offset of its text inside it. */
function rParagraphs(doc: DocumentChanges, known: ReadonlySet<string>) {
  const groups: RParagraph[] = [];
  const groupOf: number[] = [];
  const baseOf: number[] = [];
  let current: { ids: string[]; text: string; first: number } | null = null;
  let lastKnown = '';
  const close = () => {
    if (!current) return;
    const key = current.ids.find((id) => known.has(id)) ?? current.ids[0] ?? '';
    groups.push({ key, after: lastKnown, text: current.text, first: current.first });
    if (known.has(key)) lastKnown = key;
    current = null;
  };
  doc.paragraphs.forEach((paragraph, index) => {
    current ??= { ids: [], text: '', first: index };
    groupOf[index] = groups.length;
    baseOf[index] = current.text.length;
    current.ids.push(paragraph.paraId);
    current.text += paragraph.rText;
    if (!paragraph.markInserted) close();
  });
  close();
  return { groups, groupOf, baseOf };
}

interface Placed extends ChangeIdentity {
  key: string;
  after: string;
  /** Position in the R paragraph and the length the change covers there (insertions cover nothing). */
  rStart: number;
  rLength: number;
}

function placed(doc: DocumentChanges, known: ReadonlySet<string>) {
  const { groups, groupOf, baseOf } = rParagraphs(doc, known);
  const changes: Placed[] = doc.changes.map((change) => {
    const group = groups[groupOf[change.index]];
    return {
      ...change,
      key: group?.key ?? '',
      after: group?.after ?? '',
      rStart: (baseOf[change.index] ?? 0) + change.offset,
      rLength: change.kind === 'del' ? change.text.length : 0,
    };
  });
  return { groups, changes };
}

const identityKey = (change: Placed, withOffset: boolean) =>
  JSON.stringify([change.author, change.kind, change.text, change.key, withOffset ? change.rStart : 0, change.after]);

function matchChanges(left: readonly Placed[], right: readonly Placed[], withOffset: boolean) {
  // R3l: equal identities are paired by w:id first, so of two changes with the same text and place the one that kept
  // its element is the one that stayed (an untouched proposal never stands in for a split one).
  const used = new Set<number>();
  const matched = new Map<Placed, Placed>();
  for (const change of left) {
    if (change.id === undefined) continue;
    const k = identityKey(change, withOffset);
    const at = right.findIndex((other, i) => !used.has(i) && other.id === change.id && identityKey(other, withOffset) === k);
    if (at !== -1) {
      used.add(at);
      matched.set(change, right[at]);
    }
  }
  const missing: Placed[] = [];
  for (const change of left) {
    if (matched.has(change)) continue;
    const k = identityKey(change, withOffset);
    const at = right.findIndex((other, i) => !used.has(i) && identityKey(other, withOffset) === k);
    if (at === -1) missing.push(change);
    else {
      used.add(at);
      matched.set(change, right[at]);
    }
  }
  return { missing, added: right.filter((_, i) => !used.has(i)), matched };
}

/** The lawyer's new change touches this change's place in the text before changes (same R paragraph). */
const touches = (typed: Placed, change: Placed) =>
  typed.key === change.key &&
  typed.rStart + typed.rLength >= change.rStart && typed.rStart <= change.rStart + change.rLength;

const authorsList = (changes: readonly Placed[]) => [...new Set(changes.map((c) => c.author || 'autor nieznany'))].sort().join(', ');

/**
 * Refusal sentence or null. `withOffset` is false in draft mode, where untracked typing may shift positions.
 * Per change (not per paragraph):
 * - every change of another author keeps its identity; a missing one whose place the lawyer's new typing touches is
 *   "typing inside a proposal" (refused: accept or reject first, as for the agent since R2e), any other missing one
 *   is "decided or moved";
 * - the lawyer's own changes (author = the editor's author) may be added, changed and removed (R3i: undo of a saved
 *   deletion or insertion is an edit of the lawyer's own proposal, not a decision on someone else's). A change of
 *   another author relabelled as the lawyer's is still missing under its own author, so it is refused above.
 */
export function describeIdentityRefusal(
  beforeDoc: DocumentChanges,
  afterDoc: DocumentChanges,
  lawyer: string,
  withOffset: boolean,
): string | null {
  return analyzeIdentity(beforeDoc, afterDoc, lawyer, withOffset).refusal;
}

/** R3l: a change of another author split by the lawyer's typing: its w:id before the save and its parts' w:ids after. */
export interface SplitChange {
  author: string;
  originalId: string | undefined;
  partIds: Array<string | undefined>;
  partTexts: string[];
}

/**
 * The refusal (or null) and the changes of other authors that the lawyer's typing split (D2, R3l). A split is
 * positional: only a change that is missing after the save may claim parts; the parts are changes of the same author
 * and kind in its R paragraph, at its place in the text before changes, consecutive in the document with only the
 * lawyer's own insertions between them, and their texts in order are its text. Each part is claimed once. When a
 * change could be completed by more than one run of parts, the save is refused (no guessing).
 */
export function analyzeIdentity(
  beforeDoc: DocumentChanges,
  afterDoc: DocumentChanges,
  lawyer: string,
  withOffset: boolean,
  // QA R4 (real contracts): changes of the lawyer's own side the lawyer already accepted in the window (kept tracked for
  // the client); the lawyer may refine them (type, delete, replace inside). Their remaining parts are reported back.
  editable: (change: { author: string; id?: string }) => boolean = () => false,
): { refusal: string | null; splits: SplitChange[]; addedForeign: number; retainedInsertedMarkIds: string[]; editableParts: string[] } {
  const known = new Set(beforeDoc.paragraphs.map((paragraph) => paragraph.paraId));
  const before = placed(beforeDoc, known).changes;
  const after = placed(afterDoc, known).changes;
  const isLawyer = (change: Placed) => change.author.trim() === lawyer.trim();
  const lawyerNew = matchChanges(before.filter(isLawyer), after.filter(isLawyer), withOffset).added;
  const typedAt = (change: Placed) => lawyerNew.some((typed) => touches(typed, change));
  const othersBefore = before.filter((c) => !isLawyer(c));
  const othersAfter = after.filter((c) => !isLawyer(c));
  const { missing: missingAll, added, matched } = matchChanges(othersBefore, othersAfter, withOffset);
  const free = new Set(added);
  const splitParts = new Map<Placed, Placed[]>();
  const splits: SplitChange[] = [];
  const ambiguous: Placed[] = [];
  const isPart = (part: Placed, change: Placed) => free.has(part) && part.author === change.author && part.kind === 'ins'
    && part.key === change.key && part.after === change.after && (!withOffset || part.rStart === change.rStart);
  /** Runs of parts that complete `change`, starting at each possible first part. */
  const runsFor = (change: Placed): Placed[][] => {
    const runs: Placed[][] = [];
    after.forEach((first, start) => {
      if (!isPart(first, change) || !change.text.startsWith(first.text) || !first.text) return;
      const run = [first];
      let text = first.text;
      for (let k = start + 1; k < after.length && text.length < change.text.length; k++) {
        const next = after[k];
        if (isLawyer(next) && (next.kind === 'ins' || next.kind === 'para-ins')) continue; // the lawyer's own text
        if (!isPart(next, change) || !next.text || !change.text.startsWith(text + next.text)) break; // anything else ends it
        run.push(next);
        text += next.text;
      }
      if (run.length >= 2 && text === change.text) runs.push(run);
    });
    return runs;
  };
  const missing: Placed[] = [];
  const editedAuthors = new Set<string>();
  const editableParts: string[] = [];
  for (const change of missingAll) {
    if (editable(change)) {
      // An accepted own-side change the lawyer refined: a clean split keeps its parts; anything else is allowed too.
      const runs = change.kind === 'ins' ? runsFor(change) : [];
      if (runs.length === 1) {
        for (const part of runs[0]) {
          free.delete(part);
          if (part.id !== undefined) editableParts.push(part.id);
        }
      } else {
        editedAuthors.add(`${change.author}\0${change.key}`);
      }
      continue;
    }
    if (change.kind !== 'ins' || !typedAt(change)) {
      missing.push(change);
      continue;
    }
    const runs = runsFor(change);
    if (runs.length === 0) missing.push(change);
    else if (runs.length > 1) ambiguous.push(change);
    else {
      const [parts] = runs;
      for (const part of parts) free.delete(part);
      splitParts.set(change, parts);
      splits.push({ author: change.author, originalId: change.id, partIds: parts.map((part) => part.id), partTexts: parts.map((part) => part.text) });
    }
  }
  // An accepted change that kept its w:id while the lawyer typed inside it (folio keeps the id on one half): its kept
  // half and every new part of the same author in its paragraph are what is left of it, not a new foreign change.
  for (const [original, kept] of matched) {
    if (!editable(original)) continue;
    editedAuthors.add(`${original.author}\0${original.key}`);
    if (kept.id !== undefined) editableParts.push(kept.id);
  }
  // What is left of a refined accepted change (same author, same paragraph) is that change, not a new foreign one.
  for (const part of [...free]) {
    if (editedAuthors.has(`${part.author}\0${part.key}`)) {
      free.delete(part);
      if (part.id !== undefined) editableParts.push(part.id);
    }
  }
  // Changes of other authors in the saved XML that are neither kept nor parts of a split change: new ones.
  const addedForeign = free.size;
  const inside = missing.filter(typedAt);
  const refusal = ambiguous.length ? ambiguousSplitMessage(ambiguous.length, authorsList(ambiguous))
    : inside.length ? insideProposalMessage(inside.length, authorsList(inside))
    : missing.length ? movedOrResolvedMessage(missing.length, authorsList(missing))
    : insertionOrderRefusal(othersBefore, othersAfter, matched, splitParts);
  const retainedInsertedMarkIds: string[] = [];
  if (!refusal) {
    for (const [original, kept] of matched) {
      if (original.kind === 'para-ins' && original.id !== undefined && original.id === kept.id) {
        retainedInsertedMarkIds.push(original.id);
      }
    }
  }
  return { refusal, splits, addedForeign, retainedInsertedMarkIds, editableParts };
}

/** Compare other authors' insertions in document order within each position in the original text. */
function insertionOrderRefusal(
  before: readonly Placed[],
  after: readonly Placed[],
  matched: ReadonlyMap<Placed, Placed>,
  splitParts: ReadonlyMap<Placed, Placed[]>,
): string | null {
  const order = new Map(after.map((change, i) => [change, i]));
  const lastAt = new Map<string, number>();
  for (const change of before) {
    if (change.kind !== 'ins') continue;
    const slot = JSON.stringify([change.key, change.rStart]);
    const parts = splitParts.get(change);
    const first = order.get(parts?.[0] ?? matched.get(change)!)!;
    const last = parts ? order.get(parts[parts.length - 1])! : first;
    if (first < (lastAt.get(slot) ?? -1)) {
      return `${EDITOR_SAVE_PREFIX} Zapis zmienia kolejność oczekujących wstawień innych autorów w tym samym miejscu tekstu. Cofnij przestawienie wstawek albo rozstrzygnij je w panelu TropWord.`;
    }
    lastAt.set(slot, last);
  }
  return null;
}

/**
 * Review mode: the text before changes, read in R paragraphs, must stay the same (else the lawyer edited without
 * tracking). Returns the w14:paraId of the first R paragraph that differs, or null.
 */
export function firstUntrackedDifference(beforeDoc: DocumentChanges, afterDoc: DocumentChanges): string | null {
  const known = new Set(beforeDoc.paragraphs.map((paragraph) => paragraph.paraId));
  const left = placed(beforeDoc, known).groups;
  const right = placed(afterDoc, known).groups;
  for (let i = 0; i < Math.max(left.length, right.length); i++) {
    if (left[i]?.text !== right[i]?.text) return left[i]?.key ?? right[i]?.key ?? '';
  }
  return null;
}
