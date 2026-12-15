/**
 * R2g: two views of word/document.xml read with our own tokenizer, independent of any engine.
 *  - R (original): pending insertions left out, pending deletions kept as text;
 *  - A (all accepted): pending deletions left out, pending insertions kept.
 * Paragraph marks count as "\n" (with their own insertion / deletion), so merged or split paragraphs show. From the
 * segments before a decision we compute exactly what R, A and the remaining revisions must be after it.
 */
import { unescapeXml } from './xml-text';

export interface Revision {
  kind: 'ins' | 'del';
  id: number;
  author: string;
}

export interface Segment {
  text: string;
  mark: boolean;
  /** R2h: every insertion and deletion around the segment, outermost first (a revision nested in another one). */
  ins: Revision[];
  del: Revision[];
}

export interface RevisionSummary extends Revision {
  text: string;
  mark: boolean;
  /** Offset in R and in A where the revision starts. */
  rOffset: number;
  aOffset: number;
}

const attr = (tag: string, name: string) => {
  const match = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  return match ? unescapeXml(match[1] ?? match[2]) : undefined;
};

function revisionOf(tag: string, kind: 'ins' | 'del'): Revision {
  return { kind, id: Number(attr(tag, 'w:id') ?? -1), author: attr(tag, 'w:author') ?? '' };
}

/** The body's text segments in document order, each with the insertion and deletion around it. */
export function documentSegments(xml: string): Segment[] {
  const segments: Segment[] = [];
  const ins: Revision[] = [];
  const del: Revision[] = [];
  let inText = false;
  let pPr = 0;
  let skip = 0;
  const marks: Array<{ ins?: Revision; del?: Revision }> = [];
  const push = (text: string) => {
    if (!text) return;
    segments.push({ text, mark: false, ins: [...ins], del: [...del] });
  };
  for (const token of xml.match(/<[^>]*>|[^<]+/g) ?? []) {
    if (token[0] !== '<') {
      if (inText && skip === 0) push(unescapeXml(token));
      continue;
    }
    const name = /^<\/?([\w.-]+:[\w.-]+|[\w.-]+)/.exec(token)?.[1] ?? '';
    const closing = token.startsWith('</');
    const selfClosing = token.endsWith('/>');
    if (name === 'mc:Fallback') {
      if (closing) skip -= 1;
      else if (!selfClosing) skip += 1;
      continue;
    }
    if (skip > 0) continue;
    switch (name) {
      case 'w:p':
        if (closing) {
          const mark = marks.pop() ?? {};
          segments.push({ text: '\n', mark: true, ins: mark.ins ? [mark.ins] : [], del: mark.del ? [mark.del] : [] });
        } else if (selfClosing) segments.push({ text: '\n', mark: true, ins: [], del: [] });
        else marks.push({});
        break;
      case 'w:pPr':
        if (closing) pPr -= 1;
        else if (!selfClosing) pPr += 1;
        break;
      case 'w:ins':
      case 'w:moveTo':
      case 'w:del':
      case 'w:moveFrom': {
        const kind = name === 'w:ins' || name === 'w:moveTo' ? 'ins' : 'del';
        const stack = kind === 'ins' ? ins : del;
        if (closing) stack.pop();
        else if (selfClosing) {
          // In a paragraph's properties (pPr/rPr) it marks the paragraph mark.
          if (pPr > 0 && marks.length > 0) marks[marks.length - 1][kind] = revisionOf(token, kind);
        } else stack.push(revisionOf(token, kind));
        break;
      }
      case 'w:t':
      case 'w:delText':
        inText = !closing && !selfClosing;
        break;
      case 'w:tab':
        if (pPr === 0) push('\t');
        break;
      case 'w:br':
      case 'w:cr':
        if (pPr === 0) push('\u000b');
        break;
      case 'w:noBreakHyphen':
        push('‑');
        break;
      default:
        break;
    }
  }
  return segments;
}

export const viewR = (segments: readonly Segment[]) => segments.filter((s) => s.ins.length === 0).map((s) => s.text).join('');
export const viewA = (segments: readonly Segment[]) => segments.filter((s) => s.del.length === 0).map((s) => s.text).join('');

export function revisionSummaries(segments: readonly Segment[]): RevisionSummary[] {
  const byKey = new Map<string, RevisionSummary>();
  let r = 0;
  let a = 0;
  for (const segment of segments) {
    for (const revision of [...segment.ins, ...segment.del]) {
      const key = `${revision.kind}:${revision.id}:${revision.author}`;
      const found = byKey.get(key);
      if (found) {
        found.text += segment.text;
        found.mark ||= segment.mark;
      } else byKey.set(key, { ...revision, text: segment.text, mark: segment.mark, rOffset: r, aOffset: a });
    }
    if (segment.ins.length === 0) r += segment.text.length;
    if (segment.del.length === 0) a += segment.text.length;
  }
  return [...byKey.values()];
}

/** The segments after deciding exactly the revisions `ids` (accept or reject). */
export function decided(segments: readonly Segment[], ids: ReadonlySet<number>, action: 'accept' | 'reject'): Segment[] {
  const out: Segment[] = [];
  for (const segment of segments) {
    // R2h: accepting a deletion removes everything in it, rejecting an insertion too, nested revisions included.
    if (action === 'accept' && segment.del.some((revision) => ids.has(revision.id))) continue;
    if (action === 'reject' && segment.ins.some((revision) => ids.has(revision.id))) continue;
    out.push({
      ...segment,
      ins: segment.ins.filter((revision) => !ids.has(revision.id)),
      del: segment.del.filter((revision) => !ids.has(revision.id)),
    });
  }
  return out;
}

const signature = (revision: RevisionSummary, offsets: 'both' | 'r') =>
  `${revision.kind}|${revision.author}|${revision.mark ? 'mark' : ''}|${revision.text}|${revision.rOffset}${offsets === 'both' ? `|${revision.aOffset}` : ''}`;

function sameRevisions(expected: readonly RevisionSummary[], actual: readonly RevisionSummary[], offsets: 'both' | 'r'): RevisionSummary | null {
  const left = actual.map((revision) => signature(revision, offsets));
  for (const revision of expected) {
    const index = left.indexOf(signature(revision, offsets));
    if (index < 0) return revision;
    left.splice(index, 1);
  }
  return left.length > 0 ? actual.find((revision) => left.includes(signature(revision, offsets)))! : null;
}

export type DecisionMismatch = 'R' | 'A' | 'others';

/**
 * What differs between the document after a decision and the document before it with exactly `ids` decided:
 * R, A, or the set of the other pending revisions (kind, author, text, paragraph mark, offsets in R and A).
 */
export function decisionMismatch(beforeXml: string, afterXml: string, ids: ReadonlySet<number>, action: 'accept' | 'reject'): DecisionMismatch | null {
  const expected = decided(documentSegments(beforeXml), ids, action);
  const actual = documentSegments(afterXml);
  if (viewR(expected) !== viewR(actual)) return 'R';
  if (viewA(expected) !== viewA(actual)) return 'A';
  return sameRevisions(revisionSummaries(expected), revisionSummaries(actual), 'both') ? 'others' : null;
}

/**
 * A tracked proposal keeps R, and keeps every revision that was there (kind, author, text, offset in R); it only adds
 * revisions. Returns 'R', the first revision it changed, or null.
 */
export function proposalMismatch(beforeXml: string, afterXml: string): 'R' | RevisionSummary | null {
  const before = documentSegments(beforeXml);
  const after = documentSegments(afterXml);
  if (viewR(before) !== viewR(after)) return 'R';
  const left = revisionSummaries(after).map((revision) => signature(revision, 'r'));
  for (const revision of revisionSummaries(before)) {
    const index = left.indexOf(signature(revision, 'r'));
    if (index < 0) return revision;
    left.splice(index, 1);
  }
  return null;
}

export type RewriteMismatch = 'R' | 'A' | 'others' | 'new';

/**
 * R5b (typography): the insertions `ids` were rewritten to `text` and nothing else changed. R is the same; A is A before
 * with the text of those insertions replaced by `text`; every other revision is the same (kind, author, text, paragraph
 * mark, offsets in R and A); the revisions that are new are insertions of `author` whose text, in order, is `text`.
 */
export function rewriteMismatch(beforeXml: string, afterXml: string, ids: ReadonlySet<number>, text: string, author: string): RewriteMismatch | null {
  const before = documentSegments(beforeXml);
  const after = documentSegments(afterXml);
  if (viewR(before) !== viewR(after)) return 'R';
  const expected: Segment[] = [];
  let placed = false;
  for (const segment of before) {
    if (!segment.ins.some((revision) => ids.has(revision.id))) {
      expected.push(segment);
    } else if (!placed) {
      expected.push({ ...segment, text });
      placed = true;
    }
  }
  if (!placed) return 'others';
  if (viewA(expected) !== viewA(after)) return 'A';
  const known = new Set(revisionSummaries(before).map((revision) => `${revision.kind}:${revision.id}`));
  const actual = revisionSummaries(after);
  const kept = actual.filter((revision) => known.has(`${revision.kind}:${revision.id}`));
  const added = actual.filter((revision) => !known.has(`${revision.kind}:${revision.id}`));
  const others = revisionSummaries(expected).filter((revision) => !(revision.kind === 'ins' && ids.has(revision.id)));
  if (sameRevisions(others, kept, 'both')) return 'others';
  const addedText = [...added].sort((a, b) => a.aOffset - b.aOffset).map((revision) => revision.text).join('');
  if (added.some((revision) => revision.kind !== 'ins' || revision.author !== author || revision.mark) || addedText !== text) return 'new';
  return null;
}

/**
 * Batch version of `rewriteMismatch`: verifies that every insertion `id` in `replacements` was rewritten to
 * `replacements.get(id)` at its exact A-view offset, R is identical, A is identical to expected, every other
 * revision is unchanged, and every newly added revision is an insertion of `author` inside one of the replaced spans.
 */
export function batchRewriteMismatch(
  beforeXml: string,
  afterXml: string,
  replacements: ReadonlyMap<number, string>,
  author: string,
): RewriteMismatch | null {
  const before = documentSegments(beforeXml);
  const after = documentSegments(afterXml);
  if (viewR(before) !== viewR(after)) return 'R';
  const expected: Segment[] = [];
  const placed = new Set<number>();
  const expectedSpans: Array<{ id: number; aStart: number; aEnd: number; text: string }> = [];
  let aCursor = 0;
  for (const segment of before) {
    const matchingIds = segment.ins.filter((revision) => replacements.has(revision.id)).map((revision) => revision.id);
    if (matchingIds.length === 0) {
      expected.push(segment);
      if (segment.del.length === 0) aCursor += segment.text.length;
    } else if (matchingIds.length === 1) {
      const id = matchingIds[0];
      if (!placed.has(id)) {
        placed.add(id);
        const nextText = replacements.get(id)!;
        expected.push({ ...segment, text: nextText });
        if (segment.del.length === 0) {
          expectedSpans.push({ id, aStart: aCursor, aEnd: aCursor + nextText.length, text: nextText });
          aCursor += nextText.length;
        }
      }
    } else {
      return 'others';
    }
  }
  if (placed.size !== replacements.size || expectedSpans.length !== replacements.size) return 'others';
  if (viewA(expected) !== viewA(after)) return 'A';
  const known = new Set(revisionSummaries(before).map((revision) => `${revision.kind}:${revision.id}`));
  const actual = revisionSummaries(after);
  const kept = actual.filter((revision) => known.has(`${revision.kind}:${revision.id}`));
  const added = actual.filter((revision) => !known.has(`${revision.kind}:${revision.id}`));
  const others = revisionSummaries(expected).filter((revision) => !(revision.kind === 'ins' && replacements.has(revision.id)));
  if (sameRevisions(others, kept, 'both')) return 'others';
  if (added.some((revision) => revision.kind !== 'ins' || revision.author !== author || revision.mark)) return 'new';
  const assigned = new Map<number, RevisionSummary[]>();
  for (const rev of added) {
    const hit = expectedSpans.find((span) => rev.aOffset >= span.aStart && rev.aOffset + rev.text.length <= span.aEnd);
    if (!hit) return 'new';
    const list = assigned.get(hit.id) ?? [];
    list.push(rev);
    assigned.set(hit.id, list);
  }
  for (const span of expectedSpans) {
    const list = (assigned.get(span.id) ?? []).sort((a, b) => a.aOffset - b.aOffset);
    if (list.map((revision) => revision.text).join('') !== span.text) return 'new';
  }
  return null;
}

/** Offsets of each revision id in R and in A (for keeping folio's revision ids stable). */
export function revisionOffsets(xml: string): Map<string, { rOffset: number; aOffset: number }> {
  return new Map(revisionSummaries(documentSegments(xml)).map((revision) => [`${revision.kind}:${revision.id}`, revision]));
}
