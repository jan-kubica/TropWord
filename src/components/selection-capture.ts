/**
 * Pure ProseMirror selection capture & passage-range lookup helpers for "Zadania dla Asystenta" (1A & 1B).
 * Works with structural PM node types so it is unit-testable without a browser.
 */
import { LAWYER_TASK_LIMITS, normalizeTaskText } from '../core/lawyer-tasks';

export interface CapturePmMark {
  type: { name: string };
}

export interface CapturePmNode {
  isTextblock?: boolean;
  isText?: boolean;
  text?: string;
  marks?: ReadonlyArray<CapturePmMark>;
  attrs?: { paraId?: string | null };
  content: { size: number };
  nodesBetween(from: number, to: number, f: (node: CapturePmNode, pos: number) => boolean | void): void;
  descendants(f: (node: CapturePmNode, pos: number) => boolean | void): void;
}

export interface CapturedBodySelection {
  kind: 'range' | 'caret';
  stableIds: string[];
  quote: string;
  quoteTruncated?: boolean;
  prefix?: string;
  suffix?: string;
}

const PARA_ID_HEX_RE = /^[0-9A-F]{8}$/i;

function toStableId(raw: string | null | undefined): string | null {
  if (typeof raw !== 'string') return null;
  const trimmed = raw.trim().replace(/^pid_/i, '');
  if (!PARA_ID_HEX_RE.test(trimmed)) return null;
  return `pid_${trimmed.toUpperCase()}`;
}

function isDeletedText(node: CapturePmNode): boolean {
  return Boolean(node.marks?.some((mark) => mark.type.name === 'deletion'));
}

interface VisibleRun {
  pmStart: number;
  pmEnd: number;
  text: string;
}

/** Collects visible text runs (skipping tracked deletions) inside a textblock node starting at content position `blockStart`. */
function collectVisibleRuns(block: CapturePmNode, blockStart: number): VisibleRun[] {
  const runs: VisibleRun[] = [];
  block.descendants((child, relPos) => {
    if (!child.isText || !child.text) return true;
    if (isDeletedText(child)) return false;
    const pmStart = blockStart + relPos;
    runs.push({ pmStart, pmEnd: pmStart + child.text.length, text: child.text });
    return false;
  });
  return runs;
}

function sliceVisibleBetween(runs: readonly VisibleRun[], from: number, to: number): string {
  if (to <= from) return '';
  let out = '';
  for (const run of runs) {
    if (run.pmEnd <= from) continue;
    if (run.pmStart >= to) break;
    const s = Math.max(0, from - run.pmStart);
    const e = Math.min(run.text.length, to - run.pmStart);
    if (e > s) out += run.text.slice(s, e);
  }
  return out;
}

/**
 * Captures the lawyer's body/table selection or collapsed caret from Folio's ProseMirror document,
 * skipping tracked deletion marks so the quote reflects visible text.
 */
export function captureBodySelection(
  doc: CapturePmNode,
  rawFrom: number,
  rawTo: number,
): CapturedBodySelection | null {
  const docSize = doc.content.size;
  const from = Math.max(0, Math.min(docSize, Math.min(rawFrom, rawTo)));
  const to = Math.max(0, Math.min(docSize, Math.max(rawFrom, rawTo)));
  const kind: 'range' | 'caret' = from === to ? 'caret' : 'range';

  const touchedBlocks: Array<{ node: CapturePmNode; start: number; end: number; stableId: string }> = [];
  const seenStable = new Set<string>();

  if (kind === 'caret') {
    doc.descendants((node, pos) => {
      if (touchedBlocks.length > 0) return false;
      if (node.isTextblock) {
        const blockStart = pos + 1;
        const blockEnd = blockStart + node.content.size;
        if (from >= blockStart && from <= blockEnd) {
          const stableId = toStableId(node.attrs?.paraId);
          if (stableId) {
            seenStable.add(stableId);
            touchedBlocks.push({ node, start: blockStart, end: blockEnd, stableId });
          }
          return false;
        }
        return false;
      }
      return true;
    });
  } else {
    doc.nodesBetween(from, to, (node, pos) => {
      if (!node.isTextblock) return true;
      const blockStart = pos + 1;
      const blockEnd = blockStart + node.content.size;
      // Ignore a trailing/leading block merely grazed at its exact boundary when selection spans elsewhere.
      if (blockEnd <= from || blockStart >= to) return false;
      const stableId = toStableId(node.attrs?.paraId);
      if (stableId && !seenStable.has(stableId) && touchedBlocks.length < LAWYER_TASK_LIMITS.maxStableIds) {
        seenStable.add(stableId);
        touchedBlocks.push({ node, start: blockStart, end: blockEnd, stableId });
      }
      return false;
    });
  }

  if (touchedBlocks.length === 0) return null;

  const stableIds = touchedBlocks.map((entry) => entry.stableId);

  if (kind === 'caret') {
    const only = touchedBlocks[0]!;
    const runs = collectVisibleRuns(only.node, only.start);
    const before = sliceVisibleBetween(runs, only.start, from);
    const after = sliceVisibleBetween(runs, from, only.end);
    const prefix = before.slice(-LAWYER_TASK_LIMITS.affix);
    const suffix = after.slice(0, LAWYER_TASK_LIMITS.affix);
    return {
      kind: 'caret',
      stableIds,
      quote: '',
      ...(prefix ? { prefix } : {}),
      ...(suffix ? { suffix } : {}),
    };
  }

  const blockQuotes: string[] = [];
  let prefix = '';
  let suffix = '';

  touchedBlocks.forEach((entry, idx) => {
    const runs = collectVisibleRuns(entry.node, entry.start);
    const selStart = Math.max(entry.start, from);
    const selEnd = Math.min(entry.end, to);
    blockQuotes.push(sliceVisibleBetween(runs, selStart, selEnd));
    if (idx === 0) {
      const before = sliceVisibleBetween(runs, entry.start, selStart);
      prefix = before.slice(-LAWYER_TASK_LIMITS.affix);
    }
    if (idx === touchedBlocks.length - 1) {
      const after = sliceVisibleBetween(runs, selEnd, entry.end);
      suffix = after.slice(0, LAWYER_TASK_LIMITS.affix);
    }
  });

  const fullQuote = blockQuotes.join('\n');
  const quoteTruncated = fullQuote.length > LAWYER_TASK_LIMITS.quote;
  const quote = quoteTruncated ? fullQuote.slice(0, LAWYER_TASK_LIMITS.quote) : fullQuote;

  return {
    kind: 'range',
    stableIds,
    quote,
    ...(quoteTruncated ? { quoteTruncated: true } : {}),
    ...(prefix ? { prefix } : {}),
    ...(suffix ? { suffix } : {}),
  };
}

/**
 * Maps a task's pinned quote back to a ProseMirror `{ from, to }` range inside `paraIdHex`
 * (skipping tracked deletion marks) for temporary highlight via Folio's `setPassageHighlight`.
 */
export function findPassageRangeInParagraph(
  doc: CapturePmNode,
  paraIdHex: string,
  quote: string,
  prefix?: string,
  suffix?: string,
): { from: number; to: number } | null {
  const wantedHex = paraIdHex.trim().replace(/^pid_/i, '').toUpperCase();
  if (!PARA_ID_HEX_RE.test(wantedHex)) return null;

  let target: { node: CapturePmNode; start: number } | null = null;
  doc.descendants((node, pos) => {
    if (target) return false;
    if (node.isTextblock && typeof node.attrs?.paraId === 'string' && node.attrs.paraId.toUpperCase() === wantedHex) {
      target = { node, start: pos + 1 };
      return false;
    }
    return true;
  });
  if (!target) return null;

  const found = target as { node: CapturePmNode; start: number };
  const runs = collectVisibleRuns(found.node, found.start);
  if (runs.length === 0) return null;

  const visibleText = runs.map((run) => run.text).join('');
  if (!visibleText) return null;

  // Multi-paragraph quote: highlight the first paragraph's segment inside this paragraph.
  const firstLine = quote.split('\n').find((line) => line.trim().length > 0) ?? '';
  if (!firstLine) {
    // Caret-pinned task (no quote): highlight the entire paragraph's visible text briefly.
    return { from: runs[0]!.pmStart, to: runs[runs.length - 1]!.pmEnd };
  }

  let matchStart = -1;
  let matchLen = firstLine.length;

  // 1. Try exact match disambiguated by prefix/suffix.
  const candidates: number[] = [];
  let cursor = 0;
  while (cursor <= visibleText.length) {
    const idx = visibleText.indexOf(firstLine, cursor);
    if (idx < 0) break;
    candidates.push(idx);
    cursor = idx + 1;
  }
  if (candidates.length === 1) {
    matchStart = candidates[0]!;
  } else if (candidates.length > 1) {
    let bestScore = -1;
    for (const idx of candidates) {
      let score = 0;
      if (prefix && visibleText.slice(Math.max(0, idx - prefix.length), idx).endsWith(prefix)) score += 2;
      if (suffix && visibleText.slice(idx + firstLine.length, idx + firstLine.length + suffix.length).startsWith(suffix)) score += 2;
      if (score > bestScore) {
        bestScore = score;
        matchStart = idx;
      }
    }
  }

  // 2. Fallback: whitespace-normalized match.
  if (matchStart < 0) {
    const normNeedle = normalizeTaskText(firstLine);
    if (normNeedle) {
      // Build index map from normalized string position -> raw visibleText index.
      const normChars: string[] = [];
      const rawMap: number[] = [];
      let prevSpace = true;
      for (let i = 0; i < visibleText.length; i += 1) {
        const ch = visibleText[i]!;
        if (/[\s\u00a0]/.test(ch)) {
          if (!prevSpace) {
            normChars.push(' ');
            rawMap.push(i);
            prevSpace = true;
          }
        } else {
          normChars.push(ch);
          rawMap.push(i);
          prevSpace = false;
        }
      }
      if (normChars.length > 0 && normChars[normChars.length - 1] === ' ') {
        normChars.pop();
        rawMap.pop();
      }
      const normHaystack = normChars.join('');
      const normIdx = normHaystack.indexOf(normNeedle);
      if (normIdx >= 0) {
        const rawStart = rawMap[normIdx]!;
        const rawEnd = rawMap[normIdx + normNeedle.length - 1]! + 1;
        matchStart = rawStart;
        matchLen = rawEnd - rawStart;
      }
    }
  }

  if (matchStart < 0) return null;

  const offsetToPm = (offset: number, isEnd: boolean): number => {
    let seen = 0;
    for (const run of runs) {
      const end = seen + run.text.length;
      if (isEnd ? offset <= end : offset < end) return run.pmStart + (offset - seen);
      seen = end;
    }
    return runs[runs.length - 1]!.pmEnd;
  };

  const from = offsetToPm(matchStart, false);
  const to = offsetToPm(matchStart + matchLen, true);
  return to > from ? { from, to } : null;
}
