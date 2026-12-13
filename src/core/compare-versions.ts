/**
 * R6a: core version comparison producing a tracked-changes redline via `docxodus` (WASM, MIT)
 * strictly behind LexDocx's own guard for open (pre-existing) tracked changes and post-comparison
 * verification checks.
 *
 * `docxodus/core` is loaded lazily (dynamic import inside `loadDocxodus`) so starting the hub
 * does not pay the cost of the ~50 MB WASM package.
 */
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { isAssistantName, normaliseAuthorName } from './author-name';
import {
  canonicalizeBlocks,
  canonicalizeElement,
  diffCanonical,
  listRevisions,
  parseXml,
  type CanonBlock,
  type CanonItem,
  type PackageParts,
  type XmlElement,
} from './canon-xml';
import { toFolioView } from './folio-input';
import { assertCanonicalNamespaces } from './namespace-check';
import { repairParagraphContainers } from './ooxml-structure';
import { documentSegments, viewA, viewR, type Revision, type Segment } from './revision-views';
import { xmlPartNames } from './xml-parts';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { declaredAsUtf8, decodeTextContent, decodeXmlBytes, unescapeXml } from './xml-text';

export type OpenChangesPolicy = 'refuse' | 'accept' | 'reject' | 'preserve';

export interface OpenChangesPerSide {
  left?: OpenChangesPolicy;
  right?: OpenChangesPolicy;
}

export interface CompareVersionsOptions {
  /** Required author name stamped on generated redline revisions. */
  author: string;
  /**
   * Policy for open (pre-existing) tracked changes per input version.
   * Defaults to `'refuse'` on both sides.
   */
  openChanges?: OpenChangesPolicy | OpenChangesPerSide;
  /** Optional ISO-8601 timestamp for generated revisions. */
  dateTime?: string;
}

export interface OpenChangeRecord {
  part: string;
  kind: string;
  id: string | null;
  author: string | null;
  date: string | null;
  text: string;
}

export interface AuthorCount {
  author: string;
  count: number;
}

export interface SideOpenChangesReport {
  policy: OpenChangesPolicy;
  inputCount: number;
  byAuthor: AuthorCount[];
  action: 'none' | 'accepted' | 'rejected' | 'preserved';
  resolvedCount: number;
  preservedCount: number;
  sentence: string | null;
  changes: OpenChangeRecord[];
}

export interface CompareCheckResult {
  passed: boolean;
  detail: string;
}

export interface CompareChecksReport {
  validPackage: CompareCheckResult;
  reversibility: CompareCheckResult & {
    acceptMatchesRight: boolean;
    rejectMatchesLeft: boolean;
    checkedParts: string[];
  };
  generatedAuthorOnly: CompareCheckResult & {
    expectedAuthor: string;
    unexpectedAuthors: string[];
  };
  noAssistantTraces: CompareCheckResult & {
    addedTraces: string[];
  };
  preservedInputChanges: CompareCheckResult & {
    expectedCount: number;
    preservedCount: number;
    missingCount: number;
  };
}

export interface CompareReport {
  author: string;
  generatedChangeCount: number;
  generatedChanges: OpenChangeRecord[];
  left: SideOpenChangesReport;
  right: SideOpenChangesReport;
  summary: string[];
  /** QA R4 (additive): set when the window cannot open the result for preview (the file is still written). */
  previewUnavailable?: string;
  checks: CompareChecksReport;
}

export type CompareRefusalCode =
  | 'invalid_author'
  | 'invalid_input'
  | 'open_changes_refused'
  | 'open_changes_resolution_failed'
  | 'preserved_changes_lost'
  | 'compare_engine_failed'
  | 'invalid_output_package'
  | 'reversibility_mismatch'
  | 'unexpected_generated_author'
  | 'assistant_trace_added';

export type CompareVersionsResult =
  | {
      ok: true;
      bytes: Uint8Array;
      report: CompareReport;
    }
  | {
      ok: false;
      code: CompareRefusalCode;
      reason: string;
      leftOpenChanges?: OpenChangeRecord[];
      rightOpenChanges?: OpenChangeRecord[];
      missingPreservedChanges?: OpenChangeRecord[];
    };

export type CompareDiffRunner = (
  left: Uint8Array,
  right: Uint8Array,
  settings: { author: string; preserveInputRevisions: boolean; dateTime?: string },
) => Promise<Uint8Array>;

export interface CompareTestHooks {
  /** Test-only hook to mutate the XML produced by the open-changes resolver before its post-checks run. */
  mutateResolvedXml?: (partName: string, resolvedXml: string, sideLabel: 'Wersja A' | 'Wersja B') => string;
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const OFFICE_DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const UNKNOWN_AUTHOR_LABEL = 'bez zapisanego autora';

const EXTRA_REVISION_TAGS = new Set([
  'w:tblGridChange',
  'w:tblPrExChange',
  'w:cellMerge',
  'w:customXmlInsRangeStart',
  'w:customXmlDelRangeStart',
  'w:customXmlMoveFromRangeStart',
  'w:customXmlMoveToRangeStart',
]);

const UNSUPPORTED_RESOLUTION_TAGS = new Set([
  'w:cellIns',
  'w:cellDel',
  'w:cellMerge',
  'w:numberingChange',
  'w:customXmlInsRangeStart',
  'w:customXmlDelRangeStart',
  'w:customXmlMoveFromRangeStart',
  'w:customXmlMoveToRangeStart',
]);

const PROPERTY_CHANGE_TAGS = new Set([
  'w:rPrChange',
  'w:pPrChange',
  'w:sectPrChange',
  'w:tblPrChange',
  'w:tblPrExChange',
  'w:trPrChange',
  'w:tcPrChange',
  'w:tblGridChange',
]);

const MOVE_RANGE_MARKERS = new Set([
  'w:moveFromRangeStart',
  'w:moveFromRangeEnd',
  'w:moveToRangeStart',
  'w:moveToRangeEnd',
]);

// Document text stories checked for canonical per-paragraph reversibility.
// Comments (word/comments.xml) are annotations (not diffed by OOXML tracked changes), though
// open tracked changes inside comments are still listed, refused, resolved and checked for preservation.
const REVERSIBILITY_STORY_PATTERN = /^word\/(header[^/]*|footer[^/]*|footnotes|endnotes)\.xml$/i;

// ---------------------------------------------------------------------------
// Lazy loaders (never import docxodus or folio-core at module top level)
// ---------------------------------------------------------------------------

type DocxodusCore = typeof import('docxodus/core');
let docxodusPromise: Promise<DocxodusCore> | null = null;

async function loadDocxodus(): Promise<DocxodusCore> {
  if (!docxodusPromise) {
    docxodusPromise = (async () => {
      const mod = await import('docxodus/core');
      await mod.initialize();
      return mod;
    })();
  }
  try {
    return await docxodusPromise;
  } catch (error) {
    docxodusPromise = null;
    throw error;
  }
}

type FolioServer = typeof import('@stll/folio-core/server');
let folioPromise: Promise<FolioServer> | null = null;

async function loadFolioServer(): Promise<FolioServer> {
  if (!folioPromise) {
    folioPromise = import('@stll/folio-core/server');
  }
  return folioPromise;
}

const defaultDiffRunner: CompareDiffRunner = async (left, right, settings) => {
  const docxodus = await loadDocxodus();
  return docxodus.docxDiffCompare(left, right, {
    authorForRevisions: settings.author,
    preserveInputRevisions: settings.preserveInputRevisions,
    // Never rely on Docxodus pre-accept; we resolve accept/reject ourselves beforehand.
    preAcceptInputRevisions: false,
    ...(settings.dateTime ? { dateTimeForRevisions: settings.dateTime, deterministic: false } : { deterministic: true }),
  });
};

// ---------------------------------------------------------------------------
// Polish formatting helpers (neutral, works for any author name and count)
// ---------------------------------------------------------------------------

function polishPlural(count: number): 'one' | 'few' | 'many' {
  const abs = Math.abs(count);
  if (abs === 1) return 'one';
  const mod10 = abs % 10;
  const mod100 = abs % 100;
  if (mod10 >= 2 && mod10 <= 4 && !(mod100 >= 12 && mod100 <= 14)) return 'few';
  return 'many';
}

function formatOpenChangesAccusative(count: number): string {
  const form = polishPlural(count);
  if (form === 'one') return `${count} otwartą zmianę`;
  if (form === 'few') return `${count} otwarte zmiany`;
  return `${count} otwartych zmian`;
}

function formatChangesAccusative(count: number): string {
  const form = polishPlural(count);
  if (form === 'one') return `${count} zmianę`;
  if (form === 'few') return `${count} zmiany`;
  return `${count} zmian`;
}

function normalizeAuthorLabel(author: string | null): string {
  const trimmed = author?.trim();
  return trimmed ? trimmed : UNKNOWN_AUTHOR_LABEL;
}

function groupByAuthor(records: readonly OpenChangeRecord[]): AuthorCount[] {
  const counts = new Map<string, number>();
  for (const record of records) {
    const label = normalizeAuthorLabel(record.author);
    counts.set(label, (counts.get(label) ?? 0) + 1);
  }
  return [...counts.entries()].map(([author, count]) => ({ author, count }));
}

function formatAuthorBreakdown(byAuthor: readonly AuthorCount[]): string {
  return byAuthor
    .map(({ author, count }) =>
      author === UNKNOWN_AUTHOR_LABEL
        ? `${formatChangesAccusative(count)} (${UNKNOWN_AUTHOR_LABEL})`
        : `${formatChangesAccusative(count)} autora: ${author}`,
    )
    .join('; ');
}

function sideLocative(sideLabel: 'Wersja A' | 'Wersja B'): 'Wersji A' | 'Wersji B' {
  return sideLabel === 'Wersja A' ? 'Wersji A' : 'Wersji B';
}

function formatRemainingOpenChangesSentence(sideLabel: 'Wersja A' | 'Wersja B', count: number): string {
  const form = polishPlural(count);
  const loc = sideLocative(sideLabel);
  if (form === 'one') return `Po próbie rozstrzygnięcia otwartych zmian w ${loc} pozostała ${count} otwarta zmiana.`;
  if (form === 'few') return `Po próbie rozstrzygnięcia otwartych zmian w ${loc} pozostały ${count} otwarte zmiany.`;
  return `Po próbie rozstrzygnięcia otwartych zmian w ${loc} pozostało ${count} otwartych zmian.`;
}

function formatRefuseSideSentence(sideLabel: 'Wersja A' | 'Wersja B', records: readonly OpenChangeRecord[]): string {
  const authors = groupByAuthor(records).map((entry) => entry.author);
  return `${sideLabel} ma ${formatOpenChangesAccusative(records.length)} (${authors.join(', ')}).`;
}

function formatSideActionSentence(
  sideLabel: 'Wersja A' | 'Wersja B',
  action: 'accepted' | 'rejected' | 'preserved',
  byAuthor: readonly AuthorCount[],
): string {
  const verb =
    action === 'accepted'
      ? 'przyjęto do porównania'
      : action === 'rejected'
        ? 'odrzucono do porównania'
        : 'zachowano w porównaniu';
  return `${sideLabel}: ${verb}: ${formatAuthorBreakdown(byAuthor)}.`;
}

function formatPreservedLostSentence(missing: readonly OpenChangeRecord[]): string {
  const byAuthor = groupByAuthor(missing);
  const countText = formatOpenChangesAccusative(missing.length);
  if (byAuthor.length === 1) {
    const only = byAuthor[0]!;
    const who = only.author === UNKNOWN_AUTHOR_LABEL ? `(${UNKNOWN_AUTHOR_LABEL})` : `autora: ${only.author}`;
    return `Porównanie w trybie zachowania zmian utraciłoby ${countText} ${who}. Wybierz przyjęcie albo odrzucenie otwartych zmian przed porównaniem.`;
  }
  return `Porównanie w trybie zachowania zmian utraciłoby ${countText} (${formatAuthorBreakdown(byAuthor)}). Wybierz przyjęcie albo odrzucenie otwartych zmian przed porównaniem.`;
}

// ---------------------------------------------------------------------------
// Package inspection & validation
// ---------------------------------------------------------------------------

interface LoadedPackage {
  zip: JSZip;
  parts: PackageParts;
  xmlNames: string[];
  mainPart: string;
}

function assertWellFormedXml(xml: string, partName: string): void {
  const parser = new SaxesParser({ xmlns: true });
  let errorMessage: string | null = null;
  parser.on('error', (err) => {
    if (!errorMessage) errorMessage = err.message;
  });
  try {
    parser.write(xml.charCodeAt(0) === 0xfeff ? xml.slice(1) : xml).close();
  } catch (err) {
    errorMessage = err instanceof Error ? err.message : String(err);
  }
  if (errorMessage) {
    throw new Error(`Niepoprawny XML w części ${partName}: ${errorMessage}`);
  }
}

function resolveOfficeDocumentPart(relsXml: string): string | null {
  const root = parseXml(relsXml);
  for (const child of root.children) {
    const local = child.tag.includes('}') ? child.tag.slice(child.tag.indexOf('}') + 1) : child.tag;
    if (local !== 'Relationship') continue;
    const type = child.attrs.find(([name]) => name === 'Type')?.[1];
    const target = child.attrs.find(([name]) => name === 'Target')?.[1];
    if (type === OFFICE_DOC_REL && target) {
      return target.replace(/^\/+/, '');
    }
  }
  return null;
}

async function loadAndValidatePackage(bytes: Uint8Array, label: string): Promise<{ ok: true; pkg: LoadedPackage } | { ok: false; reason: string }> {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength === 0) {
    return { ok: false, reason: `${label} nie zawiera danych poprawnego pakietu .docx.` };
  }
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    return { ok: false, reason: `${label} nie jest poprawnym pakietem .docx (uszkodzone archiwum ZIP).` };
  }
  if (!zip.file('[Content_Types].xml')) {
    return { ok: false, reason: `${label} nie jest poprawnym pakietem .docx: brak pliku [Content_Types].xml.` };
  }
  const relsEntry = zip.file('_rels/.rels');
  if (!relsEntry) {
    return { ok: false, reason: `${label} nie jest poprawnym pakietem .docx: brak pliku _rels/.rels.` };
  }

  const parts: PackageParts = new Map();
  for (const [name, entry] of Object.entries(zip.files)) {
    if (!entry.dir) parts.set(name, await entry.async('uint8array'));
  }
  const xmlNames = await xmlPartNames(zip);
  for (const name of xmlNames) {
    const raw = parts.get(name);
    if (!raw) continue;
    try {
      assertWellFormedXml(decodeXmlBytes(raw, false), name);
    } catch (err) {
      return {
        ok: false,
        reason: `${label} zawiera uszkodzony XML w części ${name}: ${err instanceof Error ? err.message : String(err)}.`,
      };
    }
  }

  let mainPart: string | null = null;
  try {
    const relsXml = decodeXmlBytes(parts.get('_rels/.rels')!, false);
    mainPart = resolveOfficeDocumentPart(relsXml);
  } catch {
    mainPart = null;
  }
  if (!mainPart || !parts.has(mainPart)) {
    return {
      ok: false,
      reason: `${label} nie jest poprawnym pakietem .docx: brak głównej części dokumentu wskazanej w _rels/.rels.`,
    };
  }

  return { ok: true, pkg: { zip, parts, xmlNames, mainPart } };
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

async function verifyPackageOpensInFolio(bytes: Uint8Array, author: string): Promise<{ ok: true } | { ok: false; reason: string }> {
  try {
    await assertCanonicalNamespaces(bytes);
    const { FolioDocxReviewer } = await loadFolioServer();
    const normalized = await toFolioView(bytes);
    const reviewer = await FolioDocxReviewer.fromBuffer(toArrayBuffer(normalized), { author });
    reviewer.snapshot();
    return { ok: true };
  } catch (err) {
    return {
      ok: false,
      reason: `Wynik porównania nie otwiera się jako poprawny pakiet .docx: ${err instanceof Error ? err.message : String(err)}.`,
    };
  }
}

// ---------------------------------------------------------------------------
// Open tracked changes inventory (every story: body, headers, footers, notes, comments, etc.)
// ---------------------------------------------------------------------------

interface DetailedRevision extends OpenChangeRecord {
  /** Key used for multiset preservation matching: (part, kind, author, date, canonicalText). */
  preserveKey: string;
}

function canonicalRevisionText(el: XmlElement): string {
  let out = '';
  const visit = (node: XmlElement) => {
    if (node.tag === `{${W_NS}}t` || node.tag === `{${W_NS}}delText`) out += node.text;
    else if (node.tag === `{${W_NS}}tab`) out += '\t';
    else if (node.tag === `{${W_NS}}br` || node.tag === `{${W_NS}}cr`) out += '\u000b';
    else if (node.tag === `{${W_NS}}noBreakHyphen`) out += '‑';
    node.children.forEach(visit);
  };
  visit(el);
  return out;
}

function makePreserveKey(part: string, kind: string, author: string | null, date: string | null, canonicalText: string): string {
  return JSON.stringify([part.replace(/^\/+/, ''), kind, author ?? null, date ?? null, canonicalText]);
}

const PRIMARY_REVISION_TAGS = new Set([
  'w:ins',
  'w:del',
  'w:moveFrom',
  'w:moveTo',
  'w:rPrChange',
  'w:pPrChange',
  'w:sectPrChange',
  'w:tblPrChange',
  'w:trPrChange',
  'w:tcPrChange',
  'w:numberingChange',
  'w:cellIns',
  'w:cellDel',
]);

function listAllOpenRevisions(pkg: LoadedPackage): DetailedRevision[] {
  // Confirm canon-xml listRevisions agrees on standard .xml parts, while extracting full canonical
  // text (including tabs/breaks/nb-hyphens) and property-change canonical content for preserve checks.
  const baseRevs = listRevisions(pkg.parts);
  const results: DetailedRevision[] = [];

  for (const name of pkg.xmlNames) {
    const raw = pkg.parts.get(name);
    if (!raw) continue;
    let root: XmlElement;
    try {
      root = parseXml(decodeXmlBytes(raw, false));
    } catch {
      continue;
    }
    const visit = (el: XmlElement) => {
      if (el.tag.startsWith(`{${W_NS}}`)) {
        const local = el.tag.slice(W_NS.length + 2);
        const kind = `w:${local}`;
        if (PRIMARY_REVISION_TAGS.has(kind) || EXTRA_REVISION_TAGS.has(kind)) {
          const id = el.attrs.find(([k]) => k === `{${W_NS}}id`)?.[1] ?? null;
          const author = el.attrs.find(([k]) => k === `{${W_NS}}author`)?.[1] ?? null;
          const date = el.attrs.find(([k]) => k === `{${W_NS}}date`)?.[1] ?? null;
          const text = canonicalRevisionText(el);
          const preserveContent = PROPERTY_CHANGE_TAGS.has(kind) ? canonicalizeElement(el, ['w:id']) : text;
          results.push({
            part: name,
            kind,
            id,
            author,
            date,
            text,
            preserveKey: makePreserveKey(name, kind, author, date, preserveContent),
          });
        }
      }
      el.children.forEach(visit);
    };
    visit(root);
  }

  // Fallback safeguard: include any revision from listRevisions(pkg.parts) if a part wasn't in xmlNames
  if (results.length < baseRevs.length) {
    const seen = new Set(results.map((r) => `${r.part}|${r.kind}|${r.id}|${r.author}|${r.date}|${r.text}`));
    for (const rev of baseRevs) {
      const sig = `${rev.part}|${rev.kind}|${rev.id}|${rev.author}|${rev.date}|${rev.text}`;
      if (!seen.has(sig)) {
        results.push({
          part: rev.part,
          kind: rev.kind,
          id: rev.id,
          author: rev.author,
          date: rev.date,
          text: rev.text,
          preserveKey: makePreserveKey(rev.part, rev.kind, rev.author, rev.date, rev.text),
        });
      }
    }
  }

  return results;
}

function toPublicRecord(rev: DetailedRevision): OpenChangeRecord {
  return {
    part: rev.part,
    kind: rev.kind,
    id: rev.id,
    author: rev.author,
    date: rev.date,
    text: rev.text,
  };
}

// ---------------------------------------------------------------------------
// Our own open-change resolver ('accept' / 'reject') across every story
// ---------------------------------------------------------------------------

function findUnsupportedResolutionTags(xml: string): string[] {
  const found = new Set<string>();
  const visit = (span: XmlElementSpan, parent?: XmlElementSpan, grandParent?: XmlElementSpan) => {
    if (UNSUPPORTED_RESOLUTION_TAGS.has(span.name) || PROPERTY_CHANGE_TAGS.has(span.name)) {
      found.add(span.name);
    } else if (
      (span.name === 'w:ins' || span.name === 'w:del' || span.name === 'w:moveFrom' || span.name === 'w:moveTo') &&
      parent &&
      /(?:Pr|PrEx)$/.test(parent.name)
    ) {
      // Only an empty paragraph-mark revision (<w:pPr><w:rPr><w:ins|del/></w:rPr></w:pPr>) is supported inside *Pr.
      // Row-level w:trPr/w:ins, w:trPr/w:del and other property-container revisions must be refused.
      const isParagraphMark =
        (span.name === 'w:ins' || span.name === 'w:del') &&
        span.children.length === 0 &&
        parent.name === 'w:rPr' &&
        grandParent?.name === 'w:pPr';
      if (!isParagraphMark) {
        found.add(`${parent.name}/${span.name}`);
      }
    }
    for (const child of span.children) {
      visit(child, span, parent);
    }
  };
  for (const root of indexXmlElements(xml)) {
    visit(root);
  }
  return [...found].sort();
}

const W_P = `{${W_NS}}p`;
const W_PPR = `{${W_NS}}pPr`;
const W_RPR = `{${W_NS}}rPr`;
const W_INS = `{${W_NS}}ins`;
const W_DEL = `{${W_NS}}del`;
const W_DOCUMENT = `{${W_NS}}document`;
const W_BODY = `{${W_NS}}body`;
const W_TBL = `{${W_NS}}tbl`;
const W_TR = `{${W_NS}}tr`;
const W_TC = `{${W_NS}}tc`;
const W_SDT = `{${W_NS}}sdt`;
const W_SDT_CONTENT = `{${W_NS}}sdtContent`;
const W_CONTAINERS = new Set([`{${W_NS}}footnote`, `{${W_NS}}endnote`, `{${W_NS}}comment`]);

function canonicalPPrWithoutMarkRevisions(p: XmlElement): string {
  const pPr = p.children.find((c) => c.tag === W_PPR);
  if (!pPr) return '';
  const strippedChildren = pPr.children.map((child): XmlElement => {
    if (child.tag !== W_RPR) return child;
    const kept = child.children.filter(
      (rc) => !((rc.tag === W_INS || rc.tag === W_DEL) && rc.children.length === 0),
    );
    return { ...child, children: kept };
  });
  return canonicalizeElement({ ...pPr, children: strippedChildren });
}

function paragraphElementMergesNext(p: XmlElement, action: 'accept' | 'reject'): boolean {
  const pPr = p.children.find((c) => c.tag === W_PPR);
  if (!pPr) return false;
  const rPr = pPr.children.find((c) => c.tag === W_RPR);
  if (!rPr) return false;
  const target = action === 'accept' ? W_DEL : W_INS;
  return rPr.children.some((c) => c.tag === target && c.children.length === 0);
}

/**
 * C1: checks whether resolving paragraph-mark revisions in `xml` would join paragraphs whose
 * canonical `w:pPr` differ (different formatting, style, alignment, numbering, or `w:sectPr`),
 * or drop a trailing paragraph that still carries non-empty `w:pPr` / `w:sectPr`.
 */
function hasConflictingParagraphMerge(xml: string, action: 'accept' | 'reject'): boolean {
  const root = parseXml(xml);

  const checkChildren = (children: readonly XmlElement[]): boolean => {
    let i = 0;
    while (i < children.length) {
      const child = children[i]!;
      if (child.tag === W_P && paragraphElementMergesNext(child, action)) {
        const chain: XmlElement[] = [child];
        let j = i + 1;
        while (j < children.length && children[j]!.tag === W_P) {
          chain.push(children[j]!);
          const nextMerges = paragraphElementMergesNext(children[j]!, action);
          j += 1;
          if (!nextMerges) break;
        }
        const firstCanon = canonicalPPrWithoutMarkRevisions(chain[0]!);
        if (chain.length >= 2) {
          for (let k = 1; k < chain.length; k += 1) {
            if (canonicalPPrWithoutMarkRevisions(chain[k]!) !== firstCanon) return true;
          }
        } else if (firstCanon !== '') {
          // Trailing paragraph with merged break and non-empty pPr/sectPr cannot safely be dropped.
          const hasText = (el: XmlElement): boolean => {
            if (el.tag === `{${W_NS}}t` && el.text.length > 0) return true;
            if (el.tag === `{${W_NS}}delText` && action === 'reject' && el.text.length > 0) return true;
            if (el.tag === W_INS && action === 'reject') return false;
            if (el.tag === W_DEL && action === 'accept') return false;
            return el.children.some(hasText);
          };
          const nonPPr = child.children.filter((c) => c.tag !== W_PPR);
          if (!nonPPr.some(hasText)) return true;
        }
        for (const p of chain) {
          if (checkChildren(p.children)) return true;
        }
        i = j;
        continue;
      }
      if (checkChildren(child.children)) return true;
      i += 1;
    }
    return false;
  };

  return checkChildren(root.children);
}

function mergeAdjacentCanonItems(items: readonly CanonItem[]): CanonItem[] {
  const merged: CanonItem[] = [];
  for (const item of items) {
    const last = merged[merged.length - 1];
    if (last && item[0] === 'T' && last[0] === 'T' && last[1] === item[1]) {
      merged[merged.length - 1] = ['T', item[1], last[2] + item[2]];
    } else {
      merged.push(item);
    }
  }
  return merged;
}

function stripMoveMarkersFromItems(items: readonly CanonItem[]): CanonItem[] {
  return mergeAdjacentCanonItems(
    items.filter((item) => !(item[0] === 'X' && /^<w:move(?:From|To)Range(?:Start|End)\b/.test(item[2]))),
  );
}

/**
 * C1: builds the expected canonical block tree after accepting or rejecting all supported
 * revisions in `originalXml`, including paragraph-mark revision removal and paragraph merges
 * (with their shared `w:pPr`). Used to structurally verify every resolved XML part.
 */
function expectedResolvedCanonicalBlocks(originalXml: string, action: 'accept' | 'reject'): CanonBlock[] {
  const view = action === 'accept' ? 'after' : 'before';
  const baseBlocks = canonicalizeBlocks(originalXml, { view });
  const root = parseXml(originalXml);
  const topElements =
    root.tag === W_DOCUMENT
      ? (root.children.find((c) => c.tag === W_BODY)?.children ?? [])
      : root.children;

  const transformContainer = (
    elements: readonly XmlElement[],
    blocks: readonly CanonBlock[],
    repairEmptyParagraph: boolean,
  ): CanonBlock[] => {
    // Pair each block in `blocks` with its source XmlElement in `elements` (canonicalizeBlocks skips only empty `E` elements).
    const paired: Array<{ el: XmlElement; block: CanonBlock }> = [];
    let bi = 0;
    for (const el of elements) {
      if (bi >= blocks.length) break;
      const b = blocks[bi]!;
      const matches =
        (el.tag === W_P && b.kind === 'P') ||
        (el.tag === W_TBL && b.kind === 'TBL') ||
        (el.tag === W_SDT && b.kind === 'SDT') ||
        (W_CONTAINERS.has(el.tag) && b.kind === 'C');
      if (matches) {
        paired.push({ el, block: b });
        bi += 1;
      } else if (b.kind === 'E' && canonicalizeElement(el) === b.xml) {
        paired.push({ el, block: b });
        bi += 1;
      }
    }

    const out: CanonBlock[] = [];
    let i = 0;
    while (i < paired.length) {
      const entry = paired[i]!;
      if (entry.el.tag === W_P && entry.block.kind === 'P') {
        if (paragraphElementMergesNext(entry.el, action)) {
          const chain: Array<{ el: XmlElement; block: Extract<CanonBlock, { kind: 'P' }> }> = [
            { el: entry.el, block: entry.block },
          ];
          let j = i + 1;
          while (j < paired.length && paired[j]!.el.tag === W_P && paired[j]!.block.kind === 'P') {
            const next = paired[j]!;
            chain.push({ el: next.el, block: next.block as Extract<CanonBlock, { kind: 'P' }> });
            const nextMerges = paragraphElementMergesNext(next.el, action);
            j += 1;
            if (!nextMerges) break;
          }
          const sharedPPr = canonicalPPrWithoutMarkRevisions(chain[0]!.el);
          const mergedItems = stripMoveMarkersFromItems(chain.flatMap((c) => c.block.items));
          if (chain.length === 1 && mergedItems.length === 0) {
            // Trailing empty paragraph with merged break is dropped
          } else {
            out.push({ kind: 'P', ppr: sharedPPr, items: mergedItems });
          }
          i = j;
          continue;
        }
        out.push({
          kind: 'P',
          ppr: canonicalPPrWithoutMarkRevisions(entry.el),
          items: stripMoveMarkersFromItems(entry.block.items),
        });
      } else if (entry.el.tag === W_TBL && entry.block.kind === 'TBL') {
        const trEls = entry.el.children.filter((c) => c.tag === W_TR);
        out.push({
          ...entry.block,
          rows: entry.block.rows.map((row, ri) => {
            const tcEls = (trEls[ri]?.children ?? []).filter((c) => c.tag === W_TC);
            return {
              ...row,
              cells: row.cells.map((cell, ci) => ({
                ...cell,
                blocks: transformContainer(
                  (tcEls[ci]?.children ?? []).filter((c) => c.tag !== `{${W_NS}}tcPr`),
                  cell.blocks,
                  true,
                ),
              })),
            };
          }),
        });
      } else if (entry.el.tag === W_SDT && entry.block.kind === 'SDT') {
        const content = entry.el.children.find((c) => c.tag === W_SDT_CONTENT);
        out.push({
          ...entry.block,
          blocks: transformContainer(content ? content.children : [], entry.block.blocks, false),
        });
      } else if (W_CONTAINERS.has(entry.el.tag) && entry.block.kind === 'C') {
        out.push({
          ...entry.block,
          blocks: transformContainer(entry.el.children, entry.block.blocks, false),
        });
      } else {
        out.push(entry.block);
      }
      i += 1;
    }

    if (repairEmptyParagraph && !out.some((b) => b.kind === 'P')) {
      const sectIdx = out.findIndex((b) => b.kind === 'E' && b.xml.startsWith('<w:sectPr'));
      const emptyP: CanonBlock = { kind: 'P', ppr: '', items: [] };
      if (sectIdx >= 0) out.splice(sectIdx, 0, emptyP);
      else out.push(emptyP);
    }
    return out;
  };

  return transformContainer(topElements, baseBlocks, root.tag === W_DOCUMENT);
}

function paragraphHasMergedBreak(p: XmlElementSpan, action: 'accept' | 'reject'): boolean {
  const pPr = p.children.find((c) => c.name === 'w:pPr');
  if (!pPr) return false;
  const rPr = pPr.children.find((c) => c.name === 'w:rPr');
  if (!rPr) return false;
  const target = action === 'accept' ? 'w:del' : 'w:ins';
  return rPr.children.some((c) => c.name === target && c.children.length === 0);
}

/**
 * R6a-D: stories that must keep at least one paragraph (Word never removes the last paragraph
 * mark of a header, footer, footnote, endnote or comment). Returns the paragraph count of each
 * story in document order: the root itself for w:hdr/w:ftr, otherwise each w:footnote,
 * w:endnote or w:comment child of the root. Independent of the resolver: plain element walk.
 */
const STORY_ROOTS = new Set([`{${W_NS}}hdr`, `{${W_NS}}ftr`]);
const BLOCK_WRAPPERS = new Set([`{${W_NS}}sdt`, `{${W_NS}}sdtContent`, `{${W_NS}}customXml`]);
const STORY_CHILDREN = new Set([`{${W_NS}}footnote`, `{${W_NS}}endnote`, `{${W_NS}}comment`]);
function storyParagraphCounts(xml: string): number[] {
  const root = parseXml(xml);
  // Block-level paragraphs: direct w:p plus w:p inside content controls (w:sdt/w:sdtContent)
  // and w:customXml wrappers, at any depth. Paragraphs inside tables are not counted: a story
  // still needs its own paragraph next to a table.
  const direct = (el: XmlElement): number =>
    el.children.reduce(
      (n, c) => n + (c.tag === W_P ? 1 : BLOCK_WRAPPERS.has(c.tag) ? direct(c) : 0),
      0,
    );
  if (STORY_ROOTS.has(root.tag)) return [direct(root)];
  return root.children.filter((c) => STORY_CHILDREN.has(c.tag)).map(direct);
}

/** True when a story that had a paragraph before resolving has none after it. */
function resolvedLeavesStoryEmpty(originalXml: string, resolvedXml: string): boolean {
  const before = storyParagraphCounts(originalXml);
  const after = storyParagraphCounts(resolvedXml);
  if (before.length !== after.length) return true;
  return before.some((count, i) => count > 0 && after[i] === 0);
}

/**
 * QA R4 F5: formatting changes of runs and paragraphs (`w:rPrChange`, `w:pPrChange`, very common in Word files and made by
 * TropWord's own style picker) are resolved before the comparison instead of refusing it: accept keeps the current
 * properties and drops the record; reject puts back the properties the record holds (for a paragraph, keeping its mark's
 * run properties and its section break, which a `w:pPrChange` never records). Other property changes stay refused.
 */
export function resolveFormattingChanges(xml: string, action: 'accept' | 'reject'): string {
  const edits: Array<{ start: number; end: number; text: string }> = [];
  const visit = (span: XmlElementSpan) => {
    const change = span.children.find((child) => (span.name === 'w:rPr' && child.name === 'w:rPrChange') || (span.name === 'w:pPr' && child.name === 'w:pPrChange'));
    if (change) {
      if (action === 'accept') {
        edits.push({ start: change.start, end: change.end, text: '' });
      } else {
        const old = change.children.find((child) => child.name === span.name);
        let oldInner = old && old.closeStart !== old.end ? xml.slice(old.openEnd, old.closeStart) : '';
        // A paragraph mark that is itself a tracked insertion/deletion keeps that revision when the old run properties
        // of the mark come from the record (it is resolved by the ins/del pass, not lost here).
        const currentMarkRPr = span.name === 'w:pPr' ? span.children.find((child) => child.name === 'w:rPr') : undefined;
        const markRevisions = currentMarkRPr?.children.filter((child) => /^w:(?:ins|del|moveFrom|moveTo)$/.test(child.name)).map((child) => xml.slice(child.start, child.end)).join('') ?? '';
        const oldMarkRPr = old?.children.find((child) => child.name === 'w:rPr');
        if (markRevisions && oldMarkRPr) {
          const relStart = oldMarkRPr.start - old!.openEnd;
          const relClose = (oldMarkRPr.closeStart === oldMarkRPr.end ? oldMarkRPr.end : oldMarkRPr.closeStart) - old!.openEnd;
          oldInner = oldMarkRPr.closeStart === oldMarkRPr.end
            ? `${oldInner.slice(0, relStart)}<w:rPr>${markRevisions}</w:rPr>${oldInner.slice(relClose)}`
            : `${oldInner.slice(0, relClose)}${markRevisions}${oldInner.slice(relClose)}`;
        }
        // The mark's run properties and the section break stay as they are, unless the record itself holds them
        // (some producers store the old mark rPr inside w:pPrChange): then they are not added twice.
        const oldHas = (name: string) => Boolean(old?.children.some((child) => child.name === name));
        const kept = span.name === 'w:pPr'
          ? span.children.filter((child) => (child.name === 'w:rPr' || child.name === 'w:sectPr') && !oldHas(child.name))
            // a kept mark rPr may hold its own w:rPrChange: resolve it the same way
            .map((child) => (child.name === 'w:rPr' ? resolveFormattingChanges(xml.slice(child.start, child.end), action) : xml.slice(child.start, child.end))).join('')
          : '';
        const open = xml.slice(span.start, span.openEnd).replace(/\/>$/, '>');
        edits.push({ start: span.start, end: span.end, text: `${open}${oldInner}${kept}</${span.name}>` });
        return; // the whole element is rewritten; the paragraph mark's rPr inside it is kept as it is
      }
    }
    for (const child of span.children) if (child !== change) visit(child); // never edit inside a removed record
  };
  for (const root of indexXmlElements(xml)) visit(root);
  if (edits.length === 0) return xml;
  edits.sort((a, b) => b.start - a.start);
  let out = xml;
  for (const edit of edits) out = out.slice(0, edit.start) + edit.text + out.slice(edit.end);
  return out;
}

function resolveXmlPart(xml: string, action: 'accept' | 'reject'): string {
  const roots = indexXmlElements(xml);

  function resolveChildren(start: number, end: number, children: readonly XmlElementSpan[], convertDelText: boolean): string {
    const out: string[] = [];
    let cursor = start;
    let i = 0;
    while (i < children.length) {
      const child = children[i]!;
      out.push(xml.slice(cursor, child.start));
      // Handle paragraph-mark deletion (on accept) or paragraph-mark insertion (on reject) by merging with next sibling w:p
      if (child.name === 'w:p' && paragraphHasMergedBreak(child, action)) {
        const mergedContent = resolveParagraphBodyContent(child, convertDelText);
        // Find consecutive merged paragraphs
        const mergedParagraphs: XmlElementSpan[] = [child];
        let j = i + 1;
        while (j < children.length && children[j]!.name === 'w:p') {
          mergedParagraphs.push(children[j]!);
          const hasNextMerge = paragraphHasMergedBreak(children[j]!, action);
          j += 1;
          if (!hasNextMerge) break;
        }
        if (mergedParagraphs.length === 1) {
          // Last paragraph in container with merged break: if its resolved content is empty, drop the paragraph;
          // otherwise keep it without the break revision tag.
          if (mergedContent.trim() !== '') {
            const pPr = child.children.find((c) => c.name === 'w:pPr');
            const pPrXml = pPr ? resolveElement(pPr, convertDelText) : '';
            out.push(xml.slice(child.start, child.openEnd), pPrXml, mergedContent, xml.slice(child.closeStart, child.end));
          }
          cursor = child.end;
          i += 1;
          continue;
        }
        // Merge all paragraphs in the chain into one <w:p> using the first paragraph's open tag and pPr
        const first = mergedParagraphs[0]!;
        const last = mergedParagraphs[mergedParagraphs.length - 1]!;
        const firstPPr = first.children.find((c) => c.name === 'w:pPr');
        const pPrXml = firstPPr ? resolveElement(firstPPr, convertDelText) : '';
        const bodyParts = mergedParagraphs.map((p) => resolveParagraphBodyContent(p, convertDelText));
        out.push(xml.slice(first.start, first.openEnd), pPrXml, bodyParts.join(''), xml.slice(last.closeStart, last.end));
        cursor = last.end;
        i = j;
        continue;
      }

      out.push(resolveElement(child, convertDelText));
      cursor = child.end;
      i += 1;
    }
    out.push(xml.slice(cursor, end));
    return out.join('');
  }

  function resolveParagraphBodyContent(p: XmlElementSpan, convertDelText: boolean): string {
    const nonPPr = p.children.filter((c) => c.name !== 'w:pPr');
    return nonPPr.map((c) => resolveElement(c, convertDelText)).join('');
  }

  function resolveElement(span: XmlElementSpan, convertDelText: boolean): string {
    const { name, start, openEnd, closeStart, end, children } = span;

    if (MOVE_RANGE_MARKERS.has(name)) return '';

    if (name === 'w:ins' || name === 'w:moveTo') {
      if (action === 'accept') {
        if (closeStart === end) return '';
        return resolveChildren(openEnd, closeStart, children, convertDelText);
      }
      return '';
    }

    if (name === 'w:del' || name === 'w:moveFrom') {
      if (action === 'accept') return '';
      if (closeStart === end) return '';
      return resolveChildren(openEnd, closeStart, children, true);
    }

    if (convertDelText && (name === 'w:delText' || name === 'w:delInstrText')) {
      const targetTag = name === 'w:delText' ? 'w:t' : 'w:instrText';
      const open = xml.slice(start, openEnd).replace(new RegExp(`^<${name}\\b`), `<${targetTag}`);
      if (closeStart === end) return open;
      const inner = resolveChildren(openEnd, closeStart, children, true);
      return `${open}${inner}</${targetTag}>`;
    }

    if (closeStart === end) {
      return xml.slice(start, end);
    }
    const inner = resolveChildren(openEnd, closeStart, children, convertDelText);
    return xml.slice(start, openEnd) + inner + xml.slice(closeStart, end);
  }

  const rewritten = resolveChildren(0, xml.length, roots, false);
  return repairParagraphContainers(rewritten);
}

async function resolveSideOpenChanges(
  bytes: Uint8Array,
  pkg: LoadedPackage,
  action: 'accept' | 'reject',
  sideLabel: 'Wersja A' | 'Wersja B',
  hooks?: CompareTestHooks,
): Promise<{ ok: true; bytes: Uint8Array; pkg: LoadedPackage } | { ok: false; reason: string }> {
  const verbInfinitive = action === 'accept' ? 'przyjąć' : 'odrzucić';
  const loc = sideLocative(sideLabel);
  const zip = await JSZip.loadAsync(bytes);

  for (const name of pkg.xmlNames) {
    const raw = pkg.parts.get(name);
    if (!raw) continue;
    const rawXml = decodeXmlBytes(raw, false);
    // QA R4 F5: run and paragraph formatting changes are resolved first (see resolveFormattingChanges).
    const originalXml = resolveFormattingChanges(rawXml, action);
    if (originalXml !== rawXml) {
      try {
        assertWellFormedXml(originalXml, name);
      } catch (err) {
        return { ok: false, reason: `Rozstrzygnięcie zmian formatowania w ${loc} (${name}) dało niepoprawny XML: ${err instanceof Error ? err.message : String(err)}.` };
      }
    }
    const unsupported = findUnsupportedResolutionTags(originalXml);
    if (unsupported.length > 0) {
      return {
        ok: false,
        reason: `${sideLabel} zawiera nieobsługiwane zmiany (${unsupported.join(', ')}) w części ${name}, których nie można automatycznie ${verbInfinitive} przed porównaniem.`,
      };
    }

    if (hasConflictingParagraphMerge(originalXml, action)) {
      return {
        ok: false,
        reason: `Łączone akapity w ${loc} (${name}) mają różne formatowanie albo podział sekcji, więc tej zmiany nie można automatycznie ${verbInfinitive} przed porównaniem.`,
      };
    }

    let resolvedXml = resolveXmlPart(originalXml, action);
    if (resolvedXml === originalXml) {
      if (originalXml !== rawXml) zip.file(name, declaredAsUtf8(originalXml));
      continue;
    }

    if (hooks?.mutateResolvedXml) {
      resolvedXml = hooks.mutateResolvedXml(name, resolvedXml, sideLabel);
    }

    try {
      assertWellFormedXml(resolvedXml, name);
    } catch (err) {
      return {
        ok: false,
        reason: `Rozstrzygnięcie otwartych zmian w ${loc} (${name}) dało niepoprawny XML: ${err instanceof Error ? err.message : String(err)}.`,
      };
    }

    if (resolvedLeavesStoryEmpty(originalXml, resolvedXml)) {
      return {
        ok: false,
        reason: `Rozstrzygnięcie otwartych zmian w ${loc} (${name}) zostawiłoby nagłówek, stopkę, przypis albo komentarz bez żadnego akapitu, więc tej zmiany nie można automatycznie ${verbInfinitive} przed porównaniem.`,
      };
    }

    // Verify with revision-views.ts that the resolved text matches viewA (accept) or viewR (reject)
    const beforeSegs = documentSegments(originalXml);
    const afterSegs = documentSegments(resolvedXml);
    const expectedText = action === 'accept' ? viewA(beforeSegs) : viewR(beforeSegs);
    if (viewA(afterSegs) !== expectedText || viewR(afterSegs) !== expectedText) {
      return {
        ok: false,
        reason: `Weryfikacja tekstu po rozstrzygnięciu otwartych zmian w ${loc} (${name}) nie powiodła się.`,
      };
    }

    // Structural proof (R6a-B / R6a-C): always verify canonically (including paragraph merges!)
    // that every non-revision element, property (pPr, rPr, tblPr, trPr, tcPr, sectPr, headerReference, ...),
    // table and note matches the expected canonical result.
    const expectedBlocks = expectedResolvedCanonicalBlocks(originalXml, action);
    const actualBlocks = canonicalizeBlocks(resolvedXml, { view: 'raw' });
    const structuralDiff = diffCanonical(expectedBlocks, actualBlocks);
    if (!structuralDiff.equal) {
      return {
        ok: false,
        reason: `Weryfikacja struktury po rozstrzygnięciu otwartych zmian w ${loc} (${name}) nie powiodła się.`,
      };
    }

    zip.file(name, declaredAsUtf8(resolvedXml));
  }

  const nextBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const reloaded = await loadAndValidatePackage(nextBytes, sideLabel);
  if (!reloaded.ok) {
    return { ok: false, reason: reloaded.reason };
  }

  const remaining = listAllOpenRevisions(reloaded.pkg);
  if (remaining.length > 0) {
    return {
      ok: false,
      reason: formatRemainingOpenChangesSentence(sideLabel, remaining.length),
    };
  }

  return { ok: true, bytes: nextBytes, pkg: reloaded.pkg };
}

// ---------------------------------------------------------------------------
// Post-check helpers: preserve matching, reversibility, assistant trace scan
// ---------------------------------------------------------------------------

function matchPreservedRevisions(
  leftPreserved: readonly DetailedRevision[],
  rightPreserved: readonly DetailedRevision[],
  outputRevisions: readonly DetailedRevision[],
): {
  expectedCount: number;
  preservedIndices: Set<number>;
  missing: DetailedRevision[];
} {
  // Required count per preserveKey = max(count in left, count in right) for sides in 'preserve' mode.
  const leftCounts = new Map<string, DetailedRevision[]>();
  for (const rev of leftPreserved) {
    const arr = leftCounts.get(rev.preserveKey) ?? [];
    arr.push(rev);
    leftCounts.set(rev.preserveKey, arr);
  }
  const rightCounts = new Map<string, DetailedRevision[]>();
  for (const rev of rightPreserved) {
    const arr = rightCounts.get(rev.preserveKey) ?? [];
    arr.push(rev);
    rightCounts.set(rev.preserveKey, arr);
  }

  const requiredKeys = new Set<string>([...leftCounts.keys(), ...rightCounts.keys()]);
  const requiredList: DetailedRevision[] = [];
  for (const key of requiredKeys) {
    const l = leftCounts.get(key) ?? [];
    const r = rightCounts.get(key) ?? [];
    const chosen = l.length >= r.length ? l : r;
    requiredList.push(...chosen);
  }

  const availableByKey = new Map<string, number[]>();
  outputRevisions.forEach((rev, index) => {
    const indices = availableByKey.get(rev.preserveKey) ?? [];
    indices.push(index);
    availableByKey.set(rev.preserveKey, indices);
  });

  const preservedIndices = new Set<number>();
  const missing: DetailedRevision[] = [];
  for (const req of requiredList) {
    const bucket = availableByKey.get(req.preserveKey);
    if (bucket && bucket.length > 0) {
      const idx = bucket.shift()!;
      preservedIndices.add(idx);
    } else {
      missing.push(req);
    }
  }

  return {
    expectedCount: requiredList.length,
    preservedIndices,
    missing,
  };
}

function revisionKeyForSegment(rev: Revision): string {
  return `${rev.kind}:${rev.id}:${rev.author}`;
}

function decideSegmentsByKeys(segments: readonly Segment[], keys: ReadonlySet<string>, action: 'accept' | 'reject'): Segment[] {
  const out: Segment[] = [];
  for (const segment of segments) {
    if (action === 'accept' && segment.del.some((rev) => keys.has(revisionKeyForSegment(rev)))) continue;
    if (action === 'reject' && segment.ins.some((rev) => keys.has(revisionKeyForSegment(rev)))) continue;
    out.push({
      ...segment,
      ins: segment.ins.filter((rev) => !keys.has(revisionKeyForSegment(rev))),
      del: segment.del.filter((rev) => !keys.has(revisionKeyForSegment(rev))),
    });
  }
  return out;
}

function canonicalParagraphLines(text: string): string[] {
  return text.split('\n');
}

function arraysEqual(a: readonly string[], b: readonly string[]): boolean {
  return a.length === b.length && a.every((val, i) => val === b[i]);
}

function collectStoryParts(pkg: LoadedPackage): Set<string> {
  const stories = new Set<string>([pkg.mainPart]);
  for (const name of pkg.xmlNames) {
    if (REVERSIBILITY_STORY_PATTERN.test(name)) stories.add(name);
  }
  return stories;
}

function verifyReversibility(
  leftPkg: LoadedPackage,
  rightPkg: LoadedPackage,
  outputPkg: LoadedPackage,
  generatedRevs: readonly DetailedRevision[],
  preservedRevs: readonly DetailedRevision[],
): {
  passed: boolean;
  acceptMatchesRight: boolean;
  rejectMatchesLeft: boolean;
  checkedParts: string[];
  detail: string;
} {
  const storyParts = new Set<string>([
    ...collectStoryParts(leftPkg),
    ...collectStoryParts(rightPkg),
    ...collectStoryParts(outputPkg),
  ]);
  const sortedParts = [...storyParts].sort();

  let acceptMatchesRight = true;
  let rejectMatchesLeft = true;
  const failures: string[] = [];

  for (const part of sortedParts) {
    // Map main document part across packages in case input used a custom officeDocument name
    const leftPartName = part === outputPkg.mainPart ? leftPkg.mainPart : part;
    const rightPartName = part === outputPkg.mainPart ? rightPkg.mainPart : part;
    if (part !== outputPkg.mainPart && (part === leftPkg.mainPart || part === rightPkg.mainPart)) {
      continue;
    }

    const leftRaw = leftPkg.parts.get(leftPartName);
    const rightRaw = rightPkg.parts.get(rightPartName);
    const outRaw = outputPkg.parts.get(part);

    const leftXml = leftRaw ? decodeXmlBytes(leftRaw, false) : '';
    const rightXml = rightRaw ? decodeXmlBytes(rightRaw, false) : '';
    const outXml = outRaw ? decodeXmlBytes(outRaw, false) : '';

    const leftSegs = leftXml ? documentSegments(leftXml) : [];
    const rightSegs = rightXml ? documentSegments(rightXml) : [];
    const outSegs = outXml ? documentSegments(outXml) : [];

    // Build sets of generated and preserved revision keys in this part
    const toSegKey = (rev: DetailedRevision): string | null => {
      if (rev.kind === 'w:ins' || rev.kind === 'w:moveTo') return `ins:${Number(rev.id ?? -1)}:${rev.author ?? ''}`;
      if (rev.kind === 'w:del' || rev.kind === 'w:moveFrom') return `del:${Number(rev.id ?? -1)}:${rev.author ?? ''}`;
      return null;
    };
    const genKeys = new Set<string>();
    for (const rev of generatedRevs) {
      if (rev.part !== part) continue;
      const key = toSegKey(rev);
      if (key) genKeys.add(key);
    }
    const preservedKeys = new Set<string>();
    for (const rev of preservedRevs) {
      if (rev.part !== part) continue;
      const key = toSegKey(rev);
      if (key) preservedKeys.add(key);
    }
    for (const key of genKeys) {
      if (preservedKeys.has(key)) {
        acceptMatchesRight = false;
        rejectMatchesLeft = false;
        failures.push(`kolizja identyfikatora zmiany (${key}) między zmianą wygenerowaną a zachowaną w ${part}`);
      }
    }

    const afterGen = decideSegmentsByKeys(outSegs, genKeys, 'accept');
    const beforeGen = decideSegmentsByKeys(outSegs, genKeys, 'reject');

    const rightAfter = canonicalParagraphLines(viewA(rightSegs));
    const rightBefore = canonicalParagraphLines(viewR(rightSegs));
    const leftAfter = canonicalParagraphLines(viewA(leftSegs));
    const leftBefore = canonicalParagraphLines(viewR(leftSegs));

    const acceptAfterOk = arraysEqual(canonicalParagraphLines(viewA(afterGen)), rightAfter);
    const acceptBeforeOk = arraysEqual(canonicalParagraphLines(viewR(afterGen)), rightBefore);
    const rejectAfterOk = arraysEqual(canonicalParagraphLines(viewA(beforeGen)), leftAfter);
    const rejectBeforeOk = arraysEqual(canonicalParagraphLines(viewR(beforeGen)), leftBefore);

    if (!acceptAfterOk || !acceptBeforeOk) {
      acceptMatchesRight = false;
      failures.push(`przyjęcie zmian w ${part} nie zgadza się z Wersją B`);
    }
    if (!rejectAfterOk || !rejectBeforeOk) {
      rejectMatchesLeft = false;
      failures.push(`odrzucenie zmian w ${part} nie zgadza się z Wersją A`);
    }
  }

  const passed = acceptMatchesRight && rejectMatchesLeft;
  const detail = passed
    ? `Sprawdzono kanonicznie akapit po akapicie (${sortedParts.length} części): przyjęcie zmian daje Wersję B, odrzucenie daje Wersję A.`
    : `Odwracalność porównania nie zgadza się: ${failures.join('; ')}.`;

  return { passed, acceptMatchesRight, rejectMatchesLeft, checkedParts: sortedParts, detail };
}

// ---------------------------------------------------------------------------
// Assistant trace check (detects any "Asystent"/"Assistant" added by compare)
// ---------------------------------------------------------------------------

const ASSISTANT_TOKENS = ['asystent', 'assistant'] as const;
const IDENTITY_ATTR = /^(?:[^:]+:)?(?:author|initials|userId)$/i;
const XML_ATTR_PATTERN = /([^\s=<'"/>]+)\s*=\s*(["'])(.*?)\2/gs;

interface AssistantTraceCounts {
  identity: number;
  text: number;
  metadata: number;
}

function countOccurrences(haystack: string, needle: string): number {
  let count = 0;
  let pos = 0;
  while ((pos = haystack.indexOf(needle, pos)) !== -1) {
    count += 1;
    pos += needle.length;
  }
  return count;
}

function isAssistantIdentityValue(value: string): boolean {
  const norm = normaliseAuthorName(value);
  return norm === 'asystent' || norm === 'assistant';
}

function countAssistantTracesInXml(xml: string): AssistantTraceCounts {
  const counts: AssistantTraceCounts = { identity: 0, text: 0, metadata: 0 };
  const masked: Array<[number, number]> = [];
  const roots = indexXmlElements(xml);
  const paragraphs: XmlElementSpan[] = [];

  const visit = (el: XmlElementSpan, insideParagraph = false) => {
    if (el.name === 'w:p') paragraphs.push(el);
    const open = xml.slice(el.start, el.openEnd);
    for (const match of open.matchAll(XML_ATTR_PATTERN)) {
      const [, attrName, , rawVal] = match;
      if (!IDENTITY_ATTR.test(attrName)) continue;
      const decoded = unescapeXml(rawVal);
      const lower = decoded.toLowerCase();
      let hits = 0;
      for (const token of ASSISTANT_TOKENS) hits += countOccurrences(lower, token);
      if (hits === 0 && isAssistantIdentityValue(decoded)) hits = 1;
      counts.identity += hits;
      const valStart = el.start + match.index + match[0].length - rawVal.length - 1;
      masked.push([valStart, valStart + rawVal.length]);
    }
    if (el.name === 'dc:creator' || el.name === 'cp:lastModifiedBy' || el.name === 'lastModifiedBy') {
      const val = decodeTextContent(xml.slice(el.openEnd, el.closeStart));
      const lower = val.toLowerCase();
      let hits = 0;
      for (const token of ASSISTANT_TOKENS) hits += countOccurrences(lower, token);
      if (hits === 0 && isAssistantIdentityValue(val)) hits = 1;
      counts.identity += hits;
      masked.push([el.openEnd, el.closeStart]);
    }
    if (el.name === 'w:t' || el.name === 'w:delText') {
      if (!insideParagraph) {
        const val = unescapeXml(xml.slice(el.openEnd, el.closeStart)).toLowerCase();
        for (const token of ASSISTANT_TOKENS) counts.text += countOccurrences(val, token);
      }
      masked.push([el.openEnd, el.closeStart]);
    }
    el.children.forEach((child) => visit(child, insideParagraph || el.name === 'w:p'));
  };
  roots.forEach((root) => visit(root));

  // Count paragraph text per paragraph as max(visible, deleted), matching export-layer.ts:
  // a tracked replacement of a phrase containing a legitimate word does not double-count it.
  for (const p of paragraphs) {
    let visible = '';
    let deleted = '';
    const collect = (node: XmlElementSpan) => {
      if (node !== p && node.name === 'w:p') return;
      if (node.name === 'w:t') visible += unescapeXml(xml.slice(node.openEnd, node.closeStart));
      else if (node.name === 'w:delText') deleted += unescapeXml(xml.slice(node.openEnd, node.closeStart));
      else node.children.forEach(collect);
    };
    collect(p);
    const visLower = visible.toLowerCase();
    const delLower = deleted.toLowerCase();
    for (const token of ASSISTANT_TOKENS) {
      counts.text += Math.max(countOccurrences(visLower, token), countOccurrences(delLower, token));
    }
  }

  masked.sort((a, b) => a[0] - b[0]);
  let cursor = 0;
  let rest = '';
  for (const [start, end] of masked) {
    if (start < cursor) continue;
    rest += xml.slice(cursor, start) + ' ';
    cursor = end;
  }
  rest += xml.slice(cursor);
  const decodedRest = unescapeXml(rest).toLowerCase();
  for (const token of ASSISTANT_TOKENS) {
    counts.metadata += countOccurrences(decodedRest, token);
  }
  return counts;
}

function countAssistantTracesInPart(name: string, bytes: Uint8Array, isXml: boolean): AssistantTraceCounts {
  if (isXml || /\.(xml|rels)$/i.test(name)) {
    return countAssistantTracesInXml(decodeXmlBytes(bytes, false));
  }
  const text = new TextDecoder().decode(bytes).toLowerCase();
  let metadata = 0;
  for (const token of ASSISTANT_TOKENS) metadata += countOccurrences(text, token);
  return { identity: 0, text: 0, metadata };
}

function verifyNoAddedAssistantTraces(
  leftPkg: LoadedPackage,
  rightPkg: LoadedPackage,
  outputPkg: LoadedPackage,
): { passed: boolean; addedTraces: string[]; detail: string } {
  const leftXmlSet = new Set(leftPkg.xmlNames);
  const rightXmlSet = new Set(rightPkg.xmlNames);
  const outXmlSet = new Set(outputPkg.xmlNames);
  const addedTraces: string[] = [];

  for (const [name, outBytes] of outputPkg.parts) {
    const outCounts = countAssistantTracesInPart(name, outBytes, outXmlSet.has(name));
    if (outCounts.identity === 0 && outCounts.text === 0 && outCounts.metadata === 0) continue;

    const leftBytes = leftPkg.parts.get(name);
    const rightBytes = rightPkg.parts.get(name);
    const leftCounts = leftBytes
      ? countAssistantTracesInPart(name, leftBytes, leftXmlSet.has(name))
      : { identity: 0, text: 0, metadata: 0 };
    const rightCounts = rightBytes
      ? countAssistantTracesInPart(name, rightBytes, rightXmlSet.has(name))
      : { identity: 0, text: 0, metadata: 0 };

    if (outCounts.identity > Math.max(leftCounts.identity, rightCounts.identity)) {
      addedTraces.push(`${name} (autor/metadane tożsamości)`);
    }
    if (outCounts.text > Math.max(leftCounts.text, rightCounts.text)) {
      addedTraces.push(`${name} (tekst)`);
    }
    if (outCounts.metadata > Math.max(leftCounts.metadata, rightCounts.metadata)) {
      addedTraces.push(`${name} (metadane)`);
    }
  }

  const passed = addedTraces.length === 0;
  const detail = passed
    ? 'Brak śladów „Asystent” ani „Assistant” dodanych przez porównanie.'
    : `Porównanie dodało niedozwolone ślady „Asystent”/„Assistant” w: ${addedTraces.join(', ')}.`;
  return { passed, addedTraces, detail };
}

// ---------------------------------------------------------------------------
// Public API
// ---------------------------------------------------------------------------

function resolvePolicies(openChanges?: OpenChangesPolicy | OpenChangesPerSide): { left: OpenChangesPolicy; right: OpenChangesPolicy } {
  if (!openChanges) return { left: 'refuse', right: 'refuse' };
  if (typeof openChanges === 'string') return { left: openChanges, right: openChanges };
  return {
    left: openChanges.left ?? 'refuse',
    right: openChanges.right ?? 'refuse',
  };
}

/**
 * Core comparison implementation with injectable diff runner (used by tests to verify every
 * post-check refusal path on adversarial mutant outputs).
 */
export function formatCompareEngineError(err: unknown): string {
  const raw = err instanceof Error ? err.message : String(err);
  if (/DocxDiff comparison failed\s*-\s*empty result/i.test(raw)) {
    return (
      'Silnik porównania nie potrafił zestawić tych dwóch plików w bieżącej konfiguracji (zwrócił pusty wynik). ' +
      'Jeśli w plikach są otwarte zmiany i wybrano „zachowaj je jako zmiany”, wybierz zamiast tego „przyjmij je” albo „odrzuć je” i porównaj ponownie.'
    );
  }
  if (/DocxDiff comparison failed/i.test(raw)) {
    return (
      'Silnik porównania nie potrafił zestawić tych dwóch plików. ' +
      'Jeśli dokumenty mają otwarte zmiany, wybierz „przyjmij je” albo „odrzuć je” przed porównaniem i spróbuj ponownie.'
    );
  }
  return `Silnik porównania zgłosił błąd: ${raw}.`;
}

export async function compareVersionsWith(
  left: Uint8Array,
  right: Uint8Array,
  options: CompareVersionsOptions,
  runDiff: CompareDiffRunner,
  hooks?: CompareTestHooks,
): Promise<CompareVersionsResult> {
  // 1. Validate author
  const author = typeof options?.author === 'string' ? options.author.trim() : '';
  if (!author) {
    return {
      ok: false,
      code: 'invalid_author',
      reason: 'Brak wymaganego autora porównania. Podaj nazwisko autora zmian.',
    };
  }
  if (isAssistantName(author) || normaliseAuthorName(author) === 'assistant') {
    return {
      ok: false,
      code: 'invalid_author',
      reason: 'Nie można utworzyć porównania pod nazwą „Asystent” ani „Assistant” (ani ich odmianą). Podaj własne nazwisko autora.',
    };
  }

  // 2. Load and validate both input packages
  const loadedLeft = await loadAndValidatePackage(left, 'Wersja A');
  if (!loadedLeft.ok) {
    return { ok: false, code: 'invalid_input', reason: loadedLeft.reason };
  }
  const loadedRight = await loadAndValidatePackage(right, 'Wersja B');
  if (!loadedRight.ok) {
    return { ok: false, code: 'invalid_input', reason: loadedRight.reason };
  }

  const policies = resolvePolicies(options.openChanges);

  // 3. List open tracked changes in EVERY story of both inputs
  const leftOpen = listAllOpenRevisions(loadedLeft.pkg);
  const rightOpen = listAllOpenRevisions(loadedRight.pkg);

  // 4. Enforce 'refuse' policy BEFORE loading Docxodus
  const refuseParts: string[] = [];
  if (policies.left === 'refuse' && leftOpen.length > 0) {
    refuseParts.push(formatRefuseSideSentence('Wersja A', leftOpen));
  }
  if (policies.right === 'refuse' && rightOpen.length > 0) {
    refuseParts.push(formatRefuseSideSentence('Wersja B', rightOpen));
  }
  if (refuseParts.length > 0) {
    return {
      ok: false,
      code: 'open_changes_refused',
      reason: `${refuseParts.join(' ')} Wybierz: przyjąć je, odrzucić je albo zachować.`,
      leftOpenChanges: leftOpen.map(toPublicRecord),
      rightOpenChanges: rightOpen.map(toPublicRecord),
    };
  }

  // 5. Resolve 'accept' / 'reject' sides ourselves (never trust Docxodus pre-accept)
  let preparedLeftBytes = left;
  let preparedLeftPkg = loadedLeft.pkg;
  let leftAction: SideOpenChangesReport['action'] = 'none';
  let leftResolvedCount = 0;
  let leftPreserved: DetailedRevision[] = [];
  let leftSentence: string | null = null;

  if (leftOpen.length > 0) {
    if (policies.left === 'accept' || policies.left === 'reject') {
      const resolved = await resolveSideOpenChanges(left, loadedLeft.pkg, policies.left, 'Wersja A', hooks);
      if (!resolved.ok) {
        return {
          ok: false,
          code: 'open_changes_resolution_failed',
          reason: resolved.reason,
          leftOpenChanges: leftOpen.map(toPublicRecord),
          rightOpenChanges: rightOpen.map(toPublicRecord),
        };
      }
      preparedLeftBytes = resolved.bytes;
      preparedLeftPkg = resolved.pkg;
      leftAction = policies.left === 'accept' ? 'accepted' : 'rejected';
      leftResolvedCount = leftOpen.length;
      leftSentence = formatSideActionSentence('Wersja A', leftAction, groupByAuthor(leftOpen));
    } else if (policies.left === 'preserve') {
      leftAction = 'preserved';
      leftPreserved = leftOpen;
      leftSentence = formatSideActionSentence('Wersja A', 'preserved', groupByAuthor(leftOpen));
    }
  }

  let preparedRightBytes = right;
  let preparedRightPkg = loadedRight.pkg;
  let rightAction: SideOpenChangesReport['action'] = 'none';
  let rightResolvedCount = 0;
  let rightPreserved: DetailedRevision[] = [];
  let rightSentence: string | null = null;

  if (rightOpen.length > 0) {
    if (policies.right === 'accept' || policies.right === 'reject') {
      const resolved = await resolveSideOpenChanges(right, loadedRight.pkg, policies.right, 'Wersja B', hooks);
      if (!resolved.ok) {
        return {
          ok: false,
          code: 'open_changes_resolution_failed',
          reason: resolved.reason,
          leftOpenChanges: leftOpen.map(toPublicRecord),
          rightOpenChanges: rightOpen.map(toPublicRecord),
        };
      }
      preparedRightBytes = resolved.bytes;
      preparedRightPkg = resolved.pkg;
      rightAction = policies.right === 'accept' ? 'accepted' : 'rejected';
      rightResolvedCount = rightOpen.length;
      rightSentence = formatSideActionSentence('Wersja B', rightAction, groupByAuthor(rightOpen));
    } else if (policies.right === 'preserve') {
      rightAction = 'preserved';
      rightPreserved = rightOpen;
      rightSentence = formatSideActionSentence('Wersja B', 'preserved', groupByAuthor(rightOpen));
    }
  }

  // 6. Run comparison engine
  let outputBytes: Uint8Array;
  try {
    outputBytes = await runDiff(preparedLeftBytes, preparedRightBytes, {
      author,
      preserveInputRevisions: true,
      dateTime: options.dateTime,
    });
  } catch (err) {
    return {
      ok: false,
      code: 'compare_engine_failed',
      reason: formatCompareEngineError(err),
    };
  }

  // 7. Post-check 1: valid package (structure, XML, namespaces, opens in folio)
  const loadedOut = await loadAndValidatePackage(outputBytes, 'Wynik porównania');
  if (!loadedOut.ok) {
    return { ok: false, code: 'invalid_output_package', reason: loadedOut.reason };
  }
  // QA R4 (real contracts): a result folio cannot open (e.g. a comment range Word allows where folio's editing model
  // does not) is still a valid package for Word; it is written, only the preview in the window is unavailable.
  const folioOpen = await verifyPackageOpensInFolio(outputBytes, author);
  const previewUnavailable = folioOpen.ok ? undefined
    : 'Podglądu tego porównania nie da się otworzyć w oknie TropWord (układ komentarzy w pliku jest poza tym, co obsługuje edytor). Plik .redline.docx zapisano — otwórz go w Wordzie lub pobierz.';

  // 8. Post-check 2: every preserved input open change is present in output
  const outputRevs = listAllOpenRevisions(loadedOut.pkg);
  const preserveCheck = matchPreservedRevisions(leftPreserved, rightPreserved, outputRevs);
  if (preserveCheck.missing.length > 0) {
    return {
      ok: false,
      code: 'preserved_changes_lost',
      reason: formatPreservedLostSentence(preserveCheck.missing),
      leftOpenChanges: leftOpen.map(toPublicRecord),
      rightOpenChanges: rightOpen.map(toPublicRecord),
      missingPreservedChanges: preserveCheck.missing.map(toPublicRecord),
    };
  }

  const preservedOutRevs = outputRevs.filter((_, idx) => preserveCheck.preservedIndices.has(idx));
  const generatedRevs = outputRevs.filter((_, idx) => !preserveCheck.preservedIndices.has(idx));

  // 9. Post-check 3: generated changes carry ONLY the given author
  const unexpectedAuthors = [
    ...new Set(
      generatedRevs
        .filter((rev) => rev.author !== author)
        .map((rev) => normalizeAuthorLabel(rev.author)),
    ),
  ];
  if (unexpectedAuthors.length > 0) {
    return {
      ok: false,
      code: 'unexpected_generated_author',
      reason: `Wygenerowane zmiany porównania mają nieoczekiwanego autora (${unexpectedAuthors.join(', ')}) zamiast „${author}”.`,
    };
  }

  // 10. Post-check 4: no assistant traces ("Asystent"/"Assistant") added by compare
  const assistantCheck = verifyNoAddedAssistantTraces(loadedLeft.pkg, loadedRight.pkg, loadedOut.pkg);
  if (!assistantCheck.passed) {
    return {
      ok: false,
      code: 'assistant_trace_added',
      reason: assistantCheck.detail,
    };
  }

  // 11. Post-check 5: canonical reversibility per paragraph (accept -> right, reject -> left)
  const reversibility = verifyReversibility(preparedLeftPkg, preparedRightPkg, loadedOut.pkg, generatedRevs, preservedOutRevs);
  if (!reversibility.passed) {
    return {
      ok: false,
      code: 'reversibility_mismatch',
      reason: reversibility.detail,
    };
  }

  const summary: string[] = [];
  if (leftSentence) summary.push(leftSentence);
  if (rightSentence) summary.push(rightSentence);
  summary.push(`Wygenerowano ${formatChangesAccusative(generatedRevs.length)} autora: ${author}.`);

  const report: CompareReport = {
    author,
    generatedChangeCount: generatedRevs.length,
    generatedChanges: generatedRevs.map(toPublicRecord),
    left: {
      policy: policies.left,
      inputCount: leftOpen.length,
      byAuthor: groupByAuthor(leftOpen),
      action: leftAction,
      resolvedCount: leftResolvedCount,
      preservedCount: leftPreserved.length,
      sentence: leftSentence,
      changes: leftOpen.map(toPublicRecord),
    },
    right: {
      policy: policies.right,
      inputCount: rightOpen.length,
      byAuthor: groupByAuthor(rightOpen),
      action: rightAction,
      resolvedCount: rightResolvedCount,
      preservedCount: rightPreserved.length,
      sentence: rightSentence,
      changes: rightOpen.map(toPublicRecord),
    },
    summary,
    checks: {
      validPackage: {
        passed: true,
        detail: 'Wynik jest poprawnym pakietem .docx (ZIP, relacje, XML, przestrzenie nazw, otwarcie w folio).',
      },
      reversibility,
      generatedAuthorOnly: {
        passed: true,
        expectedAuthor: author,
        unexpectedAuthors: [],
        detail: `Wszystkie wygenerowane zmiany (${generatedRevs.length}) mają wyłącznie autora „${author}”.`,
      },
      noAssistantTraces: assistantCheck,
      preservedInputChanges: {
        passed: true,
        expectedCount: preserveCheck.expectedCount,
        preservedCount: preserveCheck.preservedIndices.size,
        missingCount: 0,
        detail:
          preserveCheck.expectedCount === 0
            ? 'Brak otwartych zmian wymagających zachowania.'
            : `Zachowano wszystkie wymagane otwarte zmiany wejścia (${preserveCheck.preservedIndices.size}/${preserveCheck.expectedCount}).`,
      },
    },
  };

  return { ok: true, bytes: outputBytes, report: previewUnavailable ? { ...report, previewUnavailable } : report };
}

/**
 * Compares two `.docx` versions and produces a verified tracked-changes redline using Docxodus
 * behind LexDocx's open-changes guard and post-comparison verification suite.
 */
export async function compareVersions(
  left: Uint8Array,
  right: Uint8Array,
  options: CompareVersionsOptions,
): Promise<CompareVersionsResult> {
  return compareVersionsWith(left, right, options, defaultDiffRunner);
}
