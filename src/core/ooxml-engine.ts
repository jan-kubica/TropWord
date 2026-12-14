import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { assistantExportNameMessage, isAssistantName, normaliseAuthorName } from './author-name';
import { declaredAsUtf8, decodeXmlBytes, escapeXml, unescapeXml } from './xml-text';
import {
  authorlessRevisionMessage,
  conflictingRevisionAuthorMessage,
  deriveInitials,
  displayRevisionAuthor,
  inlineRevisionBlockMessage,
  isAuthorlessProtectedElement,
  nestedRevisionBlockMessage,
  propertyRevisionName,
  readRevisionAuthor,
  readRevisionAuthorship,
  revisionAuthorAttributes,
  revisionAuthorBlockMessage,
  revisionAuthorIssue,
  segmentRevisionAuthorBlockMessage,
  segmentRevisionAuthorIssue,
  xmlAttributePattern,
} from './revision-authors';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { rejectBlockSdtInsertedMarkXml } from './block-sdt-mark';
import type {
  ApplyResult,
  CommentThread,
  DocumentBlock,
  DocumentMetadata,
  DocumentModel,
  ExportMode,
  ParagraphBlock,
  ParagraphStyle,
  RunText,
  TableBlock,
  TextSegment,
  LeakPositionClass,
  TrackedChangeSummary,
  ZipLeakAudit,
} from './types';
import { buildInitialVerifications, detectLegalCitations } from './legal-audit';
import {
  clientExportBlockerListsFromParts,
  exportBytesForClient,
  unresolvedContentControlsMessage,
  type ExportBytesOptions,
  type ExportBytesResult,
} from './export-layer';
export {
  bodyPropertyRevisions,
  documentParagraphPlaces,
  foreignChangeKeys,
  foreignChangeKeysByChange,
  nestedRevisionSummaries,
  paragraphContainerViolation,
  paragraphContainerViolations,
  type ForeignChangeKey,
} from './ooxml-structure';
import {
  applyXmlEdits,
  bodyPartName,
  collectUpfrontRevisions,
  commentPart,
  customXmlRangeName,
  extractTextFromXmlFragment,
  getAttr,
  getStoryChanges,
  indexDocumentBodySpans,
  insertedControlRejectMessage,
  moveMarkerName,
  nestedInPropertyChangeLabel,
  packageExportParts,
  packagePlace,
  passiveWordParts,
  repairParagraphContainers,
  storyPartName,
  storyPartsByDocument,
  storyRevisionName,
  unsupportedStoryChange,
  upfrontCustomRangeLabel,
  upfrontPackageLabel,
  upfrontPropertyLabel,
  upfrontSectionPropertyLabel,
  wordXmlPart,
  type ParagraphSpan,
  type StoryChange,
  type StoryPart,
  type XmlEdit,
} from './ooxml-structure';



const fieldMarkup = /<w:(?:fldChar|instrText|delInstrText)\b/;
const preservedRevisionMarkup = /<w:(?:fldSimple|fldChar|instrText|delInstrText|hyperlink|sdt|customXml\w*Range(?:Start|End)|move(?:From|To)Range(?:Start|End)|bookmark(?:Start|End)|comment\w*|proofErr)\b/;

export function revisionHidesInnerMarkup(rawXml: string): boolean {
  const roots = indexXmlElements(rawXml);
  if (roots.length === 0) return false;
  const marked = (name: string) =>
    storyRevisionName.test(name) ||
    propertyRevisionName.test(name) ||
    /^w:(?:drawing|pict)$/.test(name) ||
    name === 'w:txbxContent' ||
    name === 'v:textbox';
  const visit = (element: XmlElementSpan, top: boolean): boolean => {
    if ((!top || roots.length > 1) && marked(element.name)) return true;
    return element.children.some((child) => visit(child, false));
  };
  return roots.some((root) => visit(root, true));
}
const fieldElement = /^(?:w:fldChar|w:instrText|w:delInstrText)$/;
const opaqueRunElement = /^w:(?:footnoteReference|endnoteReference|footnoteRef|endnoteRef|tab|br|cr|sym|drawing|pict|object|noBreakHyphen|softHyphen|lastRenderedPageBreak|separator|continuationSeparator)$/;
const opaqueInlineElement = /^(?:m:oMath(?:Para)?|mc:AlternateContent)$/;

function parseParagraphXml(
  pXml: string,
  anchorId: string,
  commentAnchorMap: Map<string, string>,
  fieldState = { depth: 0 },
  styleNumbering?: StyleNumberingIndex
): ParagraphBlock {
  const paragraph = indexXmlElements(pXml)[0];
  const elements = paragraph?.children ?? [];
  const raw = (el: XmlElementSpan) => pXml.slice(el.start, el.end);
  const pPr = elements.find((element) => element.name === 'w:pPr');
  const rawPPrXml = pPr && raw(pPr);

  const pStyleEl = pPr?.children.find((child) => child.name === 'w:pStyle');
  const explicitStyleId = pStyleEl ? getAttr(pXml.slice(pStyleEl.start, pStyleEl.openEnd), 'w:val') : undefined;
  const rawStyle = explicitStyleId ?? 'Normal';
  const style: ParagraphStyle =
    rawStyle === 'Heading1' || rawStyle === 'Nagwek1'
      ? 'Heading1'
      : rawStyle === 'Heading2' || rawStyle === 'Nagwek2'
        ? 'Heading2'
        : rawStyle === 'ListParagraph'
          ? 'ListParagraph'
          : 'Normal';

  // Detect Word automatic numbering (<w:numPr>), including style-inherited numbering via styles.xml / w:basedOn (R-AUD-PL / TC-08).
  const directNumPr = pPr?.children.find((child) => child.name === 'w:numPr');
  const directNumIdEl = directNumPr?.children.find((child) => child.name === 'w:numId');
  const directIlvlEl = directNumPr?.children.find((child) => child.name === 'w:ilvl');
  const directNumId = directNumIdEl ? getAttr(pXml.slice(directNumIdEl.start, directNumIdEl.openEnd), 'w:val') : undefined;
  const directIlvlRaw = directIlvlEl ? getAttr(pXml.slice(directIlvlEl.start, directIlvlEl.openEnd), 'w:val') : undefined;
  const directIlvl = directIlvlRaw !== undefined && /^\d+$/.test(directIlvlRaw) ? Number(directIlvlRaw) : undefined;

  const resolvedNum = resolveEffectiveNumbering(
    directNumPr !== undefined,
    directNumId,
    directIlvl,
    explicitStyleId,
    styleNumbering
  );
  const hasAutoNumbering = resolvedNum.hasAutoNumbering;
  const numId = resolvedNum.numId;
  const ilvl = resolvedNum.ilvl;

  let paragraphRewriteBlocker: string | undefined;
  const segments: TextSegment[] = [];
  let segCounter = 0;
  const nextId = () => `seg_${anchorId}_${segCounter++}`;
  function blockElement(name: string) {
    paragraphRewriteBlocker ??= `nieobsługiwany element OOXML ${name}`;
  }
  function hasOtherXml(parent: XmlElementSpan): boolean {
    const nonWhitespace = /[^\t\n\r ]/;
    let cursor = parent.openEnd;
    for (const child of parent.children) {
      if (nonWhitespace.test(pXml.slice(cursor, child.start))) return true;
      cursor = child.end;
    }
    return nonWhitespace.test(pXml.slice(cursor, parent.closeStart));
  }
  function plainTextElement(element: XmlElementSpan, tag: string): boolean {
    return element.name === tag &&
      /^<[^\s/>]+(?:\s+xml:space\s*=\s*(?:"(?:default|preserve)"|'(?:default|preserve)'))?\s*\/?>$/
        .test(pXml.slice(element.start, element.openEnd)) &&
      !pXml.slice(element.openEnd, element.closeStart).includes('<');
  }
  function formatOf(run: XmlElementSpan): NonNullable<RunText['runFormat']> {
    const properties = run.children[0]?.name === 'w:rPr' ? raw(run.children[0]) : undefined;
    return { openXml: pXml.slice(run.start, run.openEnd), propertiesXml: properties };
  }
  function runText(run: XmlElementSpan, node: XmlElementSpan): RunText {
    const text = unescapeXml(pXml.slice(node.openEnd, node.closeStart));
    return { text, runFormat: formatOf(run), originalTextXml: { text, xml: raw(node), deleted: node.name === 'w:delText' } };
  }
  function simpleRevisionRuns(revision: XmlElementSpan, textTag: string): RunText[] | undefined {
    if (!revision.children.length || hasOtherXml(revision) ||
      /\sxmlns(?=[:\s=])/.test(pXml.slice(revision.start, revision.openEnd))) return undefined;
    const runs: RunText[] = [];
    for (const run of revision.children) {
      const children = run.children[0]?.name === 'w:rPr' ? run.children.slice(1) : run.children;
      if (run.name !== 'w:r' || !children.length || hasOtherXml(run) ||
        (run.children[0]?.name === 'w:rPr' && hasRunPropertyRevision(run.children[0])) ||
        !children.every((node) => plainTextElement(node, textTag))) return undefined;
      runs.push(...children.map((node) => runText(run, node)));
    }
    return runs;
  }
  /** The comments whose range starts inside this XML belong to this paragraph (even when a revision wraps the marker). */
  function commentRangesIn(xml: string): string[] {
    const ids = [...xml.matchAll(/<w:commentRangeStart\b[^>]*>/g)].flatMap(([tag]) => getAttr(tag, 'w:id') ?? []);
    for (const id of ids) commentAnchorMap.set(id, anchorId);
    return ids;
  }
  function appendOpaque(xml: string, rawInlineKind?: TextSegment['rawInlineKind'], text = '', inlineElementName?: string) {
    const commentRangeIds = commentRangesIn(xml);
    segments.push({ id: nextId(), type: 'text', text, rawInlineXml: xml, rawInlineKind, inlineElementName, commentRangeIds });
  }
  function isTextBox(element: XmlElementSpan): boolean {
    return ['mc:AlternateContent', 'w:drawing', 'w:pict'].includes(element.name) &&
      raw(element).includes('<w:txbxContent');
  }
  function opaqueElementName(element: XmlElementSpan): string | undefined {
    // Alternate text-box representations already allow ranges across their zero-width anchor.
    return element.name === 'mc:AlternateContent' && isTextBox(element) ? undefined : element.name;
  }
  function revisionText(element: XmlElementSpan, textTag: string): string {
    if (isTextBox(element) || element.name === 'w:p' ||
      (textTag === 'w:t' && (element.name === 'w:del' || element.name === 'w:moveFrom'))) return '';
    if (element.name === textTag) return unescapeXml(pXml.slice(element.openEnd, element.closeStart));
    return element.children.map((child) => revisionText(child, textTag)).join('');
  }

  // Splitting a run must not duplicate a pending change to its properties.
  function hasRunPropertyRevision(element: XmlElementSpan): boolean {
    return propertyRevisionName.test(element.name) || element.children.some(hasRunPropertyRevision);
  }

  /** QA R2 P1-5: active w:vanish / w:specVanish / w:webHidden inside w:rPr (not switched off with val 0/false/off). */
  function isHiddenRunProperties(properties: XmlElementSpan | undefined): boolean {
    if (!properties) return false;
    return properties.children.some((child) => {
      if (child.name !== 'w:vanish' && child.name !== 'w:specVanish' && child.name !== 'w:webHidden') return false;
      const val = (getAttr(pXml.slice(child.start, child.openEnd), 'w:val') ?? '').trim().toLowerCase();
      return val !== '0' && val !== 'false' && val !== 'off';
    });
  }

  function parseInline(element: XmlElementSpan): void {
    const { name: tag, start, openEnd } = element;
    const attrs = pXml.slice(start, openEnd);
    if (/^w:(?:commentRangeStart|commentRangeEnd|commentReference|bookmarkStart|bookmarkEnd|proofErr)$/.test(tag)) {
      appendOpaque(raw(element));
      return;
    }
    if (opaqueRunElement.test(tag) || opaqueInlineElement.test(tag)) {
      appendOpaque(raw(element), undefined, '', opaqueElementName(element));
      return;
    }
    if (tag === 'w:pPr' && element === elements[0]) return;

    if (tag === 'w:fldSimple' || tag === 'w:hyperlink' || tag === 'w:sdt') {
      const kind = tag === 'w:fldSimple' ? 'field' : tag === 'w:hyperlink' ? 'hyperlink' : undefined;
      appendOpaque(raw(element), kind, revisionText(element, 'w:t'));
      return;
    }

    if (moveMarkerName.test(tag) || customXmlRangeName.test(tag)) {
      appendOpaque(raw(element));
      return;
    }
    if (tag === 'w:moveFrom' || tag === 'w:moveTo') {
      const deleted = tag === 'w:moveFrom';
      const commentRangeIds = commentRangesIn(raw(element));
      segments.push({
        id: nextId(),
        type: deleted ? 'del' : 'ins',
        text: (deleted && revisionText(element, 'w:delText')) || element.children.map((child) => revisionText(child, 'w:t')).join(''),
        author: displayRevisionAuthor(readRevisionAuthor(attrs)),
        date: getAttr(attrs, 'w:date'),
        ooxmlId: getAttr(attrs, 'w:id'),
        rawRevisionXml: raw(element),
        moveRevision: true,
        ...(commentRangeIds.length ? { commentRangeIds } : {}),
      });
      return;
    }

    if (tag === 'w:ins') {
      const commentRangeIds = commentRangesIn(raw(element));
      const text = revisionText(element, 'w:t');
      const ooxmlId = getAttr(attrs, 'w:id');
      const id = ooxmlId || `ins_${anchorId}_${segCounter}`;
      const author = displayRevisionAuthor(readRevisionAuthor(attrs));
      const revisionRuns = simpleRevisionRuns(element, 'w:t');
      const preservesMarkup = !revisionRuns || revisionHidesInnerMarkup(raw(element));
      const date = getAttr(attrs, 'w:date') || new Date().toISOString();
      const detectedCitations = detectLegalCitations(text);
      const verifications =
        author === 'Asystent' && detectedCitations.length > 0
          ? buildInitialVerifications(detectedCitations)
          : [];
      segments.push({
        id: `seg_${anchorId}_${segCounter++}`,
        type: 'ins',
        text,
        ooxmlId,
        rawRevisionXml: author !== 'Asystent' || preservesMarkup ? raw(element) : undefined,
        revisionRuns,
        author,
        date,
        changeId: `chg_${id}`,
        needsVerification: verifications.length > 0,
        detectedCitations,
        verifications,
        ...(commentRangeIds.length ? { commentRangeIds } : {}),
      });
    } else if (tag === 'w:del') {
      const commentRangeIds = commentRangesIn(raw(element));
      const text = revisionText(element, 'w:delText');
      const ooxmlId = getAttr(attrs, 'w:id');
      const id = ooxmlId || `del_${anchorId}_${segCounter}`;
      const author = displayRevisionAuthor(readRevisionAuthor(attrs));
      const revisionRuns = simpleRevisionRuns(element, 'w:delText');
      const preservesMarkup = !revisionRuns || revisionHidesInnerMarkup(raw(element));
      const date = getAttr(attrs, 'w:date') || new Date().toISOString();
      segments.push({
        id: `seg_${anchorId}_${segCounter++}`,
        type: 'del',
        text,
        ooxmlId,
        rawRevisionXml: author !== 'Asystent' || preservesMarkup ? raw(element) : undefined,
        revisionRuns,
        author,
        date,
        changeId: `chg_${id}`,
        ...(commentRangeIds.length ? { commentRangeIds } : {}),
      });
    } else if (tag === 'w:r') {
      const properties = element.children[0]?.name === 'w:rPr' ? element.children[0] : undefined;
      const hidden = isHiddenRunProperties(properties);
      if (properties && hasRunPropertyRevision(properties)) {
        appendOpaque(raw(element), undefined, revisionText(element, 'w:t'));
        if (hidden && segments.length > 0) segments[segments.length - 1]!.hidden = true;
        return;
      }
      if (element.children.some((child) => child.name === 'w:commentReference')) {
        appendOpaque(raw(element), undefined, revisionText(element, 'w:t'));
        if (hidden && segments.length > 0) segments[segments.length - 1]!.hidden = true;
        return;
      }
      const children = properties ? element.children.slice(1) : element.children;
      const unsupported = children.find((child) => !plainTextElement(child, 'w:t') &&
        !fieldElement.test(child.name) && !opaqueRunElement.test(child.name) &&
        !opaqueInlineElement.test(child.name));
      if (unsupported || hasOtherXml(element)) {
        if (unsupported) blockElement(unsupported.name);
        else paragraphRewriteBlocker ??= 'treść XML poza elementami runu w:r';
        appendOpaque(raw(element), undefined, revisionText(element, 'w:t'));
        if (hidden && segments.length > 0) segments[segments.length - 1]!.hidden = true;
        return;
      }
      if (children.length === 0) appendOpaque(raw(element));
      for (const child of children) {
        if (child.name === 'w:t') {
          segments.push({ id: nextId(), type: 'text', ...runText(element, child), ...(hidden ? { hidden: true } : {}) });
        } else {
          const content = children.length === 1 ? raw(element) :
            `${attrs}${properties ? raw(properties) : ''}${raw(child)}</w:r>`;
          appendOpaque(content, undefined, '', opaqueElementName(child));
        }
      }
    } else {
      blockElement(tag);
      appendOpaque(raw(element), undefined, revisionText(element, 'w:t'));
    }
  }

  // Keep contiguous complex-field runs together, including the original whitespace
  // between runs. Revision wrappers remain individual segments for review decisions.
  let pendingField: XmlElementSpan[] = [];
  function flushField() {
    if (!pendingField.length) return;
    appendOpaque(pXml.slice(pendingField[0].start, pendingField.at(-1)!.end), 'field',
      pendingField.map((element) => revisionText(element, 'w:t')).join(''));
    pendingField = [];
  }
  function scanField(span: XmlElementSpan): { control: boolean; revision: boolean } {
    if (span.name === 'w:pPr' || span.name === 'w:fldSimple' ||
        opaqueRunElement.test(span.name) || opaqueInlineElement.test(span.name)) {
      return { control: false, revision: false };
    }
    let control = fieldElement.test(span.name);
    let revision = storyRevisionName.test(span.name) || moveMarkerName.test(span.name) || customXmlRangeName.test(span.name);
    if (span.name === 'w:fldChar') {
      const type = getAttr(pXml.slice(span.start, span.openEnd), 'w:fldCharType');
      if (type === 'begin') fieldState.depth += 1;
      if (type === 'end') fieldState.depth = Math.max(0, fieldState.depth - 1);
    }
    for (const child of span.children) {
      const flags = scanField(child);
      control ||= flags.control;
      revision ||= flags.revision;
    }
    return { control, revision };
  }
  for (const element of elements) {
    const inField = fieldState.depth > 0;
    const { control, revision } = scanField(element);
    if (element.name !== 'w:pPr' && !revision && (inField || control)) {
      pendingField.push(element);
      if (fieldState.depth === 0) flushField();
    } else {
      flushField();
      parseInline(element);
    }
  }
  flushField();
  if (paragraph && hasOtherXml(paragraph)) {
    paragraphRewriteBlocker ??= 'treść XML poza elementami akapitu w:p';
  }

  for (let i = 0; i < segments.length - 1; i++) {
    const cur = segments[i];
    const next = segments[i + 1];
    if (
      cur.type === 'del' &&
      next.type === 'ins' &&
      !cur.moveRevision && !next.moveRevision &&
      cur.author === next.author &&
      segmentRevisionAuthorIssue(cur) === segmentRevisionAuthorIssue(next) &&
      cur.date === next.date
    ) {
      next.changeId = cur.changeId;
    }
  }

  // A legacy zero-width marker may separate the deletion runs of a proposal.
  // Keep the marker outside the revisions so both accepted and rejected views retain it.
  let prior: TextSegment | undefined;
  let acrossMarker = false;
  let deletionChangeId: string | undefined;
  for (const segment of segments) {
    if (segment.rawInlineXml && !segment.text && !segment.inlineElementName) {
      acrossMarker = true;
      continue;
    }
    if (segment.type === 'del' && acrossMarker && deletionChangeId && prior?.revisionRuns && segment.revisionRuns &&
      segment.ooxmlId && prior.ooxmlId && Number(segment.ooxmlId) === Number(prior.ooxmlId) + 1 &&
      segment.author === prior.author && segment.date === prior.date && /\.\d{3}Z$/.test(segment.date ?? '')) {
      segment.changeId = deletionChangeId;
    }
    if (segment.type === 'del') deletionChangeId = segment.changeId;
    else if (segment.changeId !== deletionChangeId) deletionChangeId = undefined;
    prior = segment;
    acrossMarker = false;
  }

  if (segments.length === 0) {
    segments.push({ id: `seg_${anchorId}_0`, type: 'text', text: '' });
  }

  const spanSegments = segments.filter((segment) => !segment.rawInlineXml);
  const insertion = spanSegments.length === 1 && spanSegments[0].type === 'ins' &&
    !spanSegments[0].moveRevision && spanSegments[0].text.trim()
    ? spanSegments[0]
    : undefined;

  return {
    kind: 'paragraph',
    anchorId,
    style,
    segments,
    rawPPrXml,
    rawParagraphOpenXml: paragraph && pXml.slice(paragraph.start, paragraph.openEnd).replace(/\/>$/, '>'),
    paragraphRewriteBlocker: paragraphRewriteBlocker
      ? `Nie można przepisać akapitu ${anchorId}. TropWord wykrył ${paragraphRewriteBlocker}.` : undefined,
    hasAutoNumbering,
    numId,
    ilvl,
    dirty: false,
    isNewTrackedParagraph: Boolean(insertion),
    trackedAuthor: insertion?.author,
    trackedDate: insertion?.date,
    trackedChangeId: insertion?.changeId,
  };
}

function parseCommentsXml(
  commentsXml: string | null,
  commentAnchorMap: Map<string, string>,
  fallbackAnchorId: string
): CommentThread[] {
  if (!commentsXml) return [];
  const threads: CommentThread[] = [];
  const byId = new Map<string, CommentThread>();

  const root = indexXmlElements(commentsXml).find((element) => element.name === 'w:comments');
  for (const element of root?.children ?? []) {
    if (element.name !== 'w:comment') continue;
    const attrs = commentsXml.slice(element.start, element.openEnd);
    const inner = commentsXml.slice(element.openEnd, element.closeStart);
    const rawComment = commentsXml.slice(element.start, element.end);
    const ooxmlId = getAttr(attrs, 'w:id');
    const id = ooxmlId || String(threads.length + 1);
    const author = displayRevisionAuthor(readRevisionAuthor(attrs));
    const initials = getAttr(attrs, 'w:initials') || deriveInitials(author);
    const date = getAttr(attrs, 'w:date') || new Date().toISOString();
    const rawBody = extractTextFromXmlFragment(inner, 'w:t').trim();

    const replyPrefix = rawBody.match(/^\[reply:([^\]]+)\]\s*([\s\S]*)$/);
    if (replyPrefix) {
      const parentId = replyPrefix[1];
      const cleanBody = replyPrefix[2].trim();
      const parent = byId.get(parentId);
      const citations = detectLegalCitations(cleanBody);
      const verifs =
        author === 'Asystent' && citations.length > 0 ? buildInitialVerifications(citations) : [];
      if (parent) {
        parent.replies.push({
          id: `c_${id}`,
          ooxmlId,
          rawCommentXml: author !== 'Asystent' ? rawComment : undefined,
          author,
          initials,
          date,
          body: cleanBody,
          needsVerification: verifs.length > 0,
          detectedCitations: citations,
          verifications: verifs,
        });
        continue;
      }
    }

    const citations = detectLegalCitations(rawBody);
    const verifs =
      author === 'Asystent' && citations.length > 0 ? buildInitialVerifications(citations) : [];
    const thread: CommentThread = {
      id: `c_${id}`,
      ooxmlId,
      rawCommentXml: author !== 'Asystent' ? rawComment : undefined,
      anchorId: commentAnchorMap.get(id) || fallbackAnchorId,
      ...(commentAnchorMap.has(id) ? {} : { noRangeInFile: true }),
      quote: '',
      author,
      initials,
      date,
      body: rawBody,
      category: rawBody.includes('?') ? 'question' : 'risk',
      needsVerification: verifs.length > 0,
      detectedCitations: citations,
      verifications: verifs,
      replies: [],
    };
    threads.push(thread);
    byId.set(id, thread);
    byId.set(`c_${id}`, thread);
  }

  return threads;
}

/**
 * Walks top-level <w:p> and <w:tbl> spans inside <w:body> with exact character offsets
 * so in-place patching can replace ONLY modified paragraphs byte-for-byte.
 */
interface NumberingLevel {
  text: string;
  start: number;
}

interface StyleNumberingEntry {
  basedOn?: string;
  numId?: string;
  ilvl?: number;
}

interface StyleNumberingIndex {
  stylesById: Map<string, StyleNumberingEntry>;
  defaultParagraphStyleId?: string;
  levelStyleLinks: Map<string, { numId: string; ilvl: number }>;
}

function indexNumberingLevels(xml: string): {
  levels: Map<string, NumberingLevel>;
  levelStyleLinks: Map<string, { numId: string; ilvl: number }>;
} {
  const values = new Map<string, NumberingLevel>();
  const levelStyleLinks = new Map<string, { numId: string; ilvl: number }>();
  const root = indexXmlElements(xml).find((element) => element.name === 'w:numbering');
  const attr = (element: XmlElementSpan, name: string) =>
    getAttr(xml.slice(element.start, element.openEnd), name);
  const levels = (element: XmlElementSpan) => element.children.filter((child) => child.name === 'w:lvl');
  const childValue = (element: XmlElementSpan | undefined, name: string) => {
    const child = element?.children.find((item) => item.name === name);
    return child && attr(child, 'w:val');
  };

  const abstracts = new Map(root?.children
    .filter((child) => child.name === 'w:abstractNum')
    .map((child) => [attr(child, 'w:abstractNumId'), child]));
  for (const num of root?.children ?? []) {
    if (num.name !== 'w:num') continue;
    const id = attr(num, 'w:numId');
    const abstractId = num.children.find((child) => child.name === 'w:abstractNumId');
    const abstract = abstractId && abstracts.get(attr(abstractId, 'w:val'));
    if (!id || id === '0' || !abstract) continue;

    const overrides = new Map(num.children
      .filter((child) => child.name === 'w:lvlOverride')
      .map((child) => [attr(child, 'w:ilvl'), child]));
    for (const level of levels(abstract)) {
      const index = attr(level, 'w:ilvl');
      const override = overrides.get(index);
      const effectiveLevel = override ? levels(override)[0] ?? level : level;
      const text = childValue(effectiveLevel, 'w:lvlText');
      const start = Number(childValue(override, 'w:startOverride') ?? childValue(effectiveLevel, 'w:start') ?? 0);
      if (index !== undefined && text !== undefined && Number.isSafeInteger(start)) {
        values.set(`${id}:${index}`, { text, start });
      }
      const linkedStyle = childValue(effectiveLevel, 'w:pStyle');
      if (linkedStyle && index !== undefined && /^\d+$/.test(index) && !levelStyleLinks.has(linkedStyle)) {
        levelStyleLinks.set(linkedStyle, { numId: id, ilvl: Number(index) });
      }
    }
  }
  return { levels: values, levelStyleLinks };
}

function indexStyleNumbering(
  stylesXml: string | undefined,
  levelStyleLinks: Map<string, { numId: string; ilvl: number }>
): StyleNumberingIndex {
  const stylesById = new Map<string, StyleNumberingEntry>();
  let defaultParagraphStyleId: string | undefined;

  if (stylesXml) {
    const root = indexXmlElements(stylesXml).find((element) => element.name === 'w:styles');
    const attr = (element: XmlElementSpan, name: string) =>
      getAttr(stylesXml.slice(element.start, element.openEnd), name);
    const childValue = (element: XmlElementSpan | undefined, name: string) => {
      const child = element?.children.find((item) => item.name === name);
      return child && attr(child, 'w:val');
    };

    for (const styleEl of root?.children ?? []) {
      if (styleEl.name !== 'w:style') continue;
      const type = attr(styleEl, 'w:type');
      if (type && type !== 'paragraph') continue;
      const styleId = attr(styleEl, 'w:styleId');
      if (!styleId) continue;

      const isDefault = attr(styleEl, 'w:default');
      if ((isDefault === '1' || isDefault === 'true') && !defaultParagraphStyleId) {
        defaultParagraphStyleId = styleId;
      }

      const basedOn = childValue(styleEl, 'w:basedOn');
      const pPr = styleEl.children.find((child) => child.name === 'w:pPr');
      const numPr = pPr?.children.find((child) => child.name === 'w:numPr');
      const numId = childValue(numPr, 'w:numId');
      const ilvlRaw = childValue(numPr, 'w:ilvl');
      const ilvl = ilvlRaw !== undefined && /^\d+$/.test(ilvlRaw) ? Number(ilvlRaw) : undefined;

      stylesById.set(styleId, { basedOn, numId, ilvl });
    }
  }

  return { stylesById, defaultParagraphStyleId, levelStyleLinks };
}

function resolveEffectiveNumbering(
  hasDirectNumPr: boolean,
  directNumId: string | undefined,
  directIlvl: number | undefined,
  explicitStyleId: string | undefined,
  styleIndex: StyleNumberingIndex | undefined
): { hasAutoNumbering: boolean; numId?: string; ilvl?: number } {
  // ECMA-376 §17.3.1.19: numId="0" explicitly suppresses numbering inherited from styles.
  if (directNumId === '0') {
    return { hasAutoNumbering: false };
  }

  let resolvedNumId = directNumId;
  let resolvedIlvl = directIlvl;

  if (styleIndex && (resolvedNumId === undefined || resolvedIlvl === undefined)) {
    let current = explicitStyleId ?? styleIndex.defaultParagraphStyleId;
    const visited = new Set<string>();
    while (current && !visited.has(current) && visited.size < 64) {
      visited.add(current);
      const entry = styleIndex.stylesById.get(current);
      if (entry) {
        if (resolvedNumId === undefined && entry.numId !== undefined) {
          if (entry.numId === '0') {
            return { hasAutoNumbering: false };
          }
          resolvedNumId = entry.numId;
        }
        if (resolvedIlvl === undefined && entry.ilvl !== undefined) {
          resolvedIlvl = entry.ilvl;
        }
      }
      if (resolvedNumId === undefined) {
        const linked = styleIndex.levelStyleLinks.get(current);
        if (linked) {
          resolvedNumId = linked.numId;
          if (resolvedIlvl === undefined) {
            resolvedIlvl = linked.ilvl;
          }
        }
      }
      if (resolvedNumId !== undefined && resolvedIlvl !== undefined) break;
      current = entry?.basedOn;
    }
  }

  if (resolvedNumId && resolvedNumId !== '0') {
    return {
      hasAutoNumbering: true,
      numId: resolvedNumId,
      ilvl: resolvedIlvl ?? 0,
    };
  }

  // Fallback for direct <w:numPr> without <w:numId> (legacy tests)
  return {
    hasAutoNumbering: hasDirectNumPr,
    numId: directNumId,
    ilvl: directIlvl,
  };
}

function parseDocumentRelsTargets(relsXml: string | undefined): Map<string, string> {
  const targets = new Map<string, string>();
  if (!relsXml) return targets;
  const root = indexXmlElements(relsXml).find((el) => el.name === 'Relationships');
  for (const child of root?.children ?? []) {
    if (child.name !== 'Relationship') continue;
    const open = relsXml.slice(child.start, child.openEnd);
    const id = getAttr(open, 'Id');
    const target = getAttr(open, 'Target');
    if (id !== undefined && target !== undefined) {
      targets.set(id, target);
    }
  }
  return targets;
}

function collectDocumentBookmarks(documentXml: string): Set<string> {
  const names = new Set<string>();
  for (const match of documentXml.matchAll(/<w:bookmarkStart\b[^>]*>/g)) {
    const name = getAttr(match[0], 'w:name');
    if (name) names.add(name.toLowerCase());
  }
  return names;
}

function classifyHyperlinkUrl(target: string): {
  issue?: TextSegment['hyperlinkIssue'];
  detail?: string;
} {
  const trimmed = target.trim();
  if (!trimmed || trimmed === '#') {
    return { issue: 'empty_target', detail: trimmed || '(pusty adres)' };
  }
  if (/^(?:file:\/\/|[a-zA-Z]:[\\/]|\\\\|\/(?:Users|home|var|tmp|mnt|Volumes|opt|etc)\/)/i.test(trimmed)) {
    return { issue: 'local_file', detail: trimmed };
  }
  if (/^mailto:/i.test(trimmed)) {
    const addr = trimmed.slice('mailto:'.length).split('?')[0].trim();
    if (!addr || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(addr)) {
      return { issue: 'invalid_url', detail: trimmed };
    }
    return {};
  }
  if (/^tel:/i.test(trimmed)) {
    const num = trimmed.slice('tel:'.length).trim();
    if (!/\d{3,}/.test(num)) {
      return { issue: 'invalid_url', detail: trimmed };
    }
    return {};
  }
  if (/^https?:\/\//i.test(trimmed)) {
    if (/\s/.test(trimmed)) {
      return { issue: 'invalid_url', detail: trimmed };
    }
    try {
      const parsed = new URL(trimmed);
      if (!parsed.hostname || !parsed.hostname.includes('.')) {
        return { issue: 'invalid_url', detail: trimmed };
      }
      return {};
    } catch {
      return { issue: 'invalid_url', detail: trimmed };
    }
  }
  if (/^[a-z][a-z0-9+.-]*:\/\//i.test(trimmed)) {
    return { issue: 'invalid_url', detail: trimmed };
  }
  return {};
}

function extractHyperlinkFieldInstruction(rawInlineXml: string): string | undefined {
  const fldSimpleOpen = rawInlineXml.match(/<w:fldSimple\b[^>]*>/)?.[0];
  if (fldSimpleOpen) {
    return getAttr(fldSimpleOpen, 'w:instr');
  }
  const instrParts: string[] = [];
  for (const m of rawInlineXml.matchAll(/<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>/g)) {
    instrParts.push(unescapeXml(m[1]));
  }
  return instrParts.length > 0 ? instrParts.join('') : undefined;
}

function annotateParagraphHyperlinks(
  paragraph: ParagraphBlock,
  relsTargets: Map<string, string>,
  bookmarks: Set<string>
): void {
  for (const seg of paragraph.segments) {
    if (!seg.rawInlineXml) continue;

    if (seg.rawInlineKind === 'hyperlink') {
      const openTag = seg.rawInlineXml.match(/<w:hyperlink\b[^>]*>/)?.[0];
      if (!openTag) continue;
      const rId = getAttr(openTag, 'r:id');
      const anchor = getAttr(openTag, 'w:anchor');

      if (rId !== undefined) {
        if (!relsTargets.has(rId)) {
          seg.hyperlinkIssue = 'missing_rel';
          seg.hyperlinkDetail = rId;
        } else {
          const target = relsTargets.get(rId)!;
          seg.hyperlinkTarget = target;
          const classified = classifyHyperlinkUrl(target);
          if (classified.issue) {
            seg.hyperlinkIssue = classified.issue;
            seg.hyperlinkDetail = classified.detail;
          }
        }
      } else if (anchor !== undefined) {
        const cleanAnchor = anchor.trim();
        seg.hyperlinkTarget = `#${cleanAnchor}`;
        if (!cleanAnchor) {
          seg.hyperlinkIssue = 'empty_target';
          seg.hyperlinkDetail = '(pusta zakładka)';
        } else if (!bookmarks.has(cleanAnchor.toLowerCase())) {
          seg.hyperlinkIssue = 'missing_anchor';
          seg.hyperlinkDetail = cleanAnchor;
        }
      } else {
        seg.hyperlinkIssue = 'no_target';
      }
      continue;
    }

    if (seg.rawInlineKind === 'field') {
      const instr = extractHyperlinkFieldInstruction(seg.rawInlineXml);
      if (!instr) continue;
      const hlMatch = instr.match(/^\s*HYPERLINK\b([\s\S]*)$/i);
      if (!hlMatch) continue;
      const rest = hlMatch[1];
      const anchorSwitch = rest.match(/\\l\s+(?:"([^"]*)"|(\S+))/i);
      const restWithoutSwitches = rest.replace(/\\[a-z]\s+(?:"[^"]*"|\S+)/gi, '').trim();
      const targetMatch = restWithoutSwitches.match(/^"([^"]*)"|^(\S+)/);
      const target = targetMatch ? (targetMatch[1] ?? targetMatch[2] ?? '') : '';

      if (target) {
        seg.hyperlinkTarget = target;
        const classified = classifyHyperlinkUrl(target);
        if (classified.issue) {
          seg.hyperlinkIssue = classified.issue;
          seg.hyperlinkDetail = classified.detail;
        }
      } else if (anchorSwitch) {
        const anchor = (anchorSwitch[1] ?? anchorSwitch[2] ?? '').trim();
        seg.hyperlinkTarget = `#${anchor}`;
        if (!anchor) {
          seg.hyperlinkIssue = 'empty_target';
          seg.hyperlinkDetail = '(pusta zakładka)';
        } else if (!bookmarks.has(anchor.toLowerCase())) {
          seg.hyperlinkIssue = 'missing_anchor';
          seg.hyperlinkDetail = anchor;
        }
      } else {
        seg.hyperlinkIssue = 'empty_target';
        seg.hyperlinkDetail = '(pusty adres w polu HYPERLINK)';
      }
    }
  }
}


const bodyPropertyChange = /<w:(?:\w+Pr(?:Ex)?Change|tblGridChange)[\s/>]/;

export function getStoryChangeSummaries(model: DocumentModel, lawyerAuthor?: string): TrackedChangeSummary[] {
  const changes = getStoryChanges(model, lawyerAuthor).map(({ summary }) => summary);
  const seen = new Set(changes.map((change) => change.changeId));
  const extra: TrackedChangeSummary[] = [];
  const passiveRanges: TrackedChangeSummary[] = [];
  const add = (summary: TrackedChangeSummary) => {
    if (seen.has(summary.changeId)) return;
    seen.add(summary.changeId);
    extra.push(summary);
  };
  for (const [file, part] of storyPartsByDocument.get(model) ?? []) {
    if (file === bodyPartName) {
      if (!bodyPropertyChange.test(part.xml)) continue;
      const paragraphs = indexDocumentBodySpans(part.xml, part.bodyAnchors)
        .flatMap((block) => block.kind === 'paragraph' ? [block] : block.rows.flat(2));
      if (part.xml.includes('<w:sectPrChange')) {
        for (const summary of collectUpfrontRevisions(file, part.xml, 'treść główna', upfrontSectionPropertyLabel, {
          paragraphAnchor: (span) => paragraphs.find(({ start, end }) => start <= span.start && span.end <= end)?.anchorId,
        })) add(summary);
      }
      // Section and table changes sit outside paragraphs, so the paragraph model never sees what they hold.
      for (const summary of collectUpfrontRevisions(file, part.xml, 'treść główna', upfrontPropertyLabel, {
        nestedInPropertyChange: nestedInPropertyChangeLabel,
        outsideParagraphs: true,
      })) add(summary);
    } else if (/^word\/numbering\.xml$/i.test(file)) {
      const names = {
        ...upfrontPropertyLabel,
        ...upfrontCustomRangeLabel,
        'w:ins': 'wstawienie',
        'w:del': 'usunięcie',
        'w:moveFrom': 'przeniesienie',
        'w:moveTo': 'przeniesienie',
      };
      for (const summary of collectUpfrontRevisions(file, part.xml, 'Numeracja', names, { unresolvedRanges: passiveRanges })) add(summary);
    } else {
      // The story index lists insertions and deletions nested in a property change, so they are not repeated here.
      for (const summary of collectUpfrontRevisions(file, part.xml, packagePlace(file), upfrontPropertyLabel)) add(summary);
    }
  }
  for (const part of passiveWordParts.get(model) ?? []) {
    if (commentPart.test(part.file)) continue;
    for (const summary of collectUpfrontRevisions(part.file, part.xml, packagePlace(part.file), upfrontPackageLabel, {
      unresolvedRanges: passiveRanges,
    })) add(summary);
  }
  if (passiveRanges.length > 0) {
    const message = unresolvedContentControlsMessage(passiveRanges.map(({ partName }) => partName!));
    for (const range of passiveRanges) range.resolutionMessage = message;
  }
  return [...changes, ...extra];
}

function isDeletedRevision(span: XmlElementSpan): boolean {
  return span.name === 'w:del' || span.name === 'w:moveFrom';
}

function keepsRevision(span: XmlElementSpan, action: 'accept' | 'reject'): boolean {
  return isDeletedRevision(span) === (action === 'reject');
}

// Promoted children need declarations that were inherited from the revision wrapper.
function unwrapRevision(xml: string, span: XmlElementSpan): string {
  const namespaces = (openTag: string) => new Map(
    [...openTag.matchAll(/\s+([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)]
      .filter(([, name]) => name === 'xmlns' || name.startsWith('xmlns:'))
      .map(([declaration, name]) => [name, declaration])
  );
  const inherited = namespaces(xml.slice(span.start, span.openEnd));
  const edits: XmlEdit[] = [];
  if (inherited.size) {
    for (const child of span.children) {
      const explicit = namespaces(xml.slice(child.start, child.openEnd));
      const declarations = [...inherited].filter(([name]) => !explicit.has(name)).map(([, declaration]) => declaration);
      const start = child.start + child.name.length + 1;
      edits.push({ span: { start, end: start }, replacement: declarations.join('') });
    }
  }
  return applyXmlEdits(xml.slice(span.openEnd, span.closeStart), edits, span.openEnd);
}

function nestedRevisionRanges(xml: string): Array<[number, number]> {
  const ranges: Array<[number, number]> = [];
  const visit = (element: XmlElementSpan) => {
    if (storyRevisionName.test(element.name) || propertyRevisionName.test(element.name) || element.name === 'w:tblGridChange' ||
      /^(?:w:cellIns|w:cellDel|w:cellMerge|w:numberingChange)$/.test(element.name)) {
      ranges.push([element.start, element.end]);
      return;
    }
    element.children.forEach(visit);
  };
  indexXmlElements(xml).forEach(visit);
  return ranges;
}

function revealDeletedText(xml: string): string {
  const ranges = nestedRevisionRanges(xml);
  const inside = (index: number) => ranges.some(([start, end]) => index >= start && index < end);
  return xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<(\/?)w:del(Text|InstrText)(?=[\s/>])/g,
    (tag, slash: string | undefined, name: string | undefined, offset: number) => {
      if (inside(offset) || !name) return tag;
      return `<${slash ?? ''}w:${name === 'Text' ? 't' : 'instrText'}`;
    });
}

/**
 * D15: when a tracked insertion is rejected or a tracked deletion is accepted, any comment range markers or
 * commentReference runs nested inside the discarded revision stay in place in document order as plain markup
 * (never deleted with the discarded text).
 */
function extractCommentMarkers(xml: string, span: XmlElementSpan): string {
  const fragment = xml.slice(span.start, span.end);
  if (!fragment.includes('comment')) return '';
  const namespaces = (openTag: string) => new Map(
    [...openTag.matchAll(/\s+([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)]
      .filter(([, name]) => name === 'xmlns' || name.startsWith('xmlns:'))
      .map(([declaration, name]) => [name, declaration])
  );
  const inherited = namespaces(xml.slice(span.start, span.openEnd));
  const withInherited = (elXml: string, el: XmlElementSpan): string => {
    if (inherited.size === 0) return elXml;
    const explicit = namespaces(xml.slice(el.start, el.openEnd));
    const declarations = [...inherited].filter(([name]) => !explicit.has(name)).map(([, declaration]) => declaration);
    if (declarations.length === 0) return elXml;
    const at = el.name.length + 1;
    return elXml.slice(0, at) + declarations.join('') + elXml.slice(at);
  };
  type MarkerKind = 'start' | 'end' | 'ref';
  const items: Array<{ commentId?: string; kind: MarkerKind; xml: string; order: number }> = [];
  let order = 0;
  const walk = (el: XmlElementSpan): void => {
    if (el.name === 'mc:Fallback' || el.name.endsWith(':Fallback')) return;
    if (el.name === 'w:commentRangeStart' || el.name === 'w:commentRangeEnd') {
      items.push({
        commentId: getAttr(xml.slice(el.start, el.openEnd), 'w:id'),
        kind: el.name === 'w:commentRangeStart' ? 'start' : 'end',
        xml: withInherited(xml.slice(el.start, el.end), el),
        order: order++,
      });
      return;
    }
    if (el.name === 'w:r') {
      const refs = el.children.filter((child) => child.name === 'w:commentReference');
      if (refs.length === 0) return;
      const pure = el.children.every((child) => child.name === 'w:rPr' || child.name === 'w:commentReference');
      let hasText = false;
      if (pure) {
        let cursor = el.openEnd;
        for (const child of el.children) {
          if (xml.slice(cursor, child.start).trim() !== '') { hasText = true; break; }
          cursor = child.end;
        }
        if (xml.slice(cursor, el.closeStart).trim() !== '') hasText = true;
      }
      const refId = refs.length === 1 ? getAttr(xml.slice(refs[0]!.start, refs[0]!.openEnd), 'w:id') : undefined;
      if (pure && !hasText) {
        items.push({ commentId: refId, kind: 'ref', xml: withInherited(xml.slice(el.start, el.end), el), order: order++ });
      } else {
        const rPr = el.children.find((child) => child.name === 'w:rPr');
        const rPrXml = rPr ? xml.slice(rPr.start, rPr.end) : '';
        const refsXml = refs.map((ref) => xml.slice(ref.start, ref.end)).join('');
        items.push({
          commentId: refId,
          kind: 'ref',
          xml: withInherited(`${xml.slice(el.start, el.openEnd)}${rPrXml}${refsXml}</w:r>`, el),
          order: order++,
        });
      }
      return;
    }
    if (el.name === 'w:commentReference') {
      items.push({
        commentId: getAttr(xml.slice(el.start, el.openEnd), 'w:id'),
        kind: 'ref',
        xml: `<w:r>${withInherited(xml.slice(el.start, el.end), el)}</w:r>`,
        order: order++,
      });
      return;
    }
    for (const child of el.children) walk(child);
  };
  for (const child of span.children) walk(child);
  if (items.length <= 1) return items.map((item) => item.xml).join('');

  // Keep any comment whose Start and End both collapsed inside this revision non-interleaved (<Start/><End/><Ref/>).
  const byId = new Map<string, typeof items>();
  for (const item of items) {
    if (!item.commentId) continue;
    const list = byId.get(item.commentId) ?? [];
    list.push(item);
    byId.set(item.commentId, list);
  }
  const collapsed = new Set<string>();
  for (const [id, list] of byId) {
    if (list.some((item) => item.kind === 'start') && list.some((item) => item.kind === 'end')) collapsed.add(id);
  }
  const rank: Record<MarkerKind, number> = { start: 0, end: 1, ref: 2 };
  const emitted = new Set<string>();
  const out: string[] = [];
  for (const item of items) {
    if (item.commentId && collapsed.has(item.commentId)) {
      if (emitted.has(item.commentId)) continue;
      emitted.add(item.commentId);
      for (const grouped of [...byId.get(item.commentId)!].sort((a, b) => rank[a.kind] - rank[b.kind] || a.order - b.order)) {
        out.push(grouped.xml);
      }
    } else {
      out.push(item.xml);
    }
  }
  return out.join('');
}

function revisionEdit(xml: string, span: XmlElementSpan, action: 'accept' | 'reject'): XmlEdit {
  let replacement = keepsRevision(span, action) ? unwrapRevision(xml, span) : extractCommentMarkers(xml, span);
  if (isDeletedRevision(span) && replacement) replacement = revealDeletedText(replacement);
  return { span, replacement };
}

interface FieldControlRecord {
  span: XmlElementSpan;
  delimiter: boolean;
  revision?: XmlElementSpan;
}

function analyzeComplexFields(xml: string): Array<{ controls: FieldControlRecord[]; complete: boolean }> {
  const fields: Array<{ controls: FieldControlRecord[]; complete: boolean }> = [];
  const ancestors: XmlElementSpan[] = [];
  function visit(span: XmlElementSpan, stack: Array<{ controls: FieldControlRecord[]; complete: boolean }>) {
    if (/^w:(?:footnote|endnote|txbxContent|fldSimple)$/.test(span.name)) stack = [];
    ancestors.push(span);
    const revision = [...ancestors].reverse().find((item) => storyRevisionName.test(item.name));
    if (fieldElement.test(span.name)) {
      const type = span.name === 'w:fldChar'
        ? getAttr(xml.slice(span.start, span.openEnd), 'w:fldCharType') : undefined;
      if (type === 'begin') {
        const field = { controls: [] as FieldControlRecord[], complete: false };
        fields.push(field);
        stack.push(field);
      }
      const control: FieldControlRecord = { span, delimiter: type !== undefined, revision };
      const current = stack.at(-1);
      if (current) current.controls.push(control);
      else if (control.delimiter) fields.push({ controls: [control], complete: false });
      if (type === 'end' && current) {
        current.complete = true;
        stack.pop();
      }
    }
    for (const child of span.children) visit(child, stack);
    ancestors.pop();
  }
  const stack: Array<{ controls: FieldControlRecord[]; complete: boolean }> = [];
  for (const root of indexXmlElements(xml)) visit(root, stack);
  return fields;
}

// A Word field split across several w:ins or w:del of one author is one decision.
// A delimiter that still sits in another author's revision stays unresolved.
// Nested content-control markers, move markers, property changes and content
// controls are someone else's structure: joining the field would delete them.
function revisionCannotJoinField(span: XmlElementSpan): boolean {
  const blocksJoin = (child: XmlElementSpan) =>
    storyRevisionName.test(child.name) ||
    customXmlRangeName.test(child.name) ||
    moveMarkerName.test(child.name) ||
    propertyRevisionName.test(child.name) ||
    child.name === 'w:sdt' ||
    /^(?:w:p|w:tbl|w:tr|w:tc)$/.test(child.name);
  const visit = (child: XmlElementSpan): boolean => blocksJoin(child) || child.children.some(visit);
  return span.children.some(visit);
}

function keptFieldNeedsDiscardedPeer(xml: string, spans: XmlElementSpan[], action: 'accept' | 'reject'): boolean {
  if (!spans.some((span) => fieldMarkup.test(xml.slice(span.start, span.end)) && keepsRevision(span, action))) return false;
  const authorOf = (span: XmlElementSpan) => readRevisionAuthor(xml.slice(span.start, span.openEnd));
  const author = authorOf(spans[0]);
  const covers = (outer: XmlElementSpan, inner: XmlElementSpan) => inner.start >= outer.start && inner.end <= outer.end;
  return analyzeComplexFields(xml).some((field) => {
    const touched = field.controls.some((control) => control.delimiter && spans.some((span) => covers(span, control.span)));
    if (!touched) return false;
    return field.controls.some((control) =>
      control.revision !== undefined &&
      authorOf(control.revision) === author &&
      !keepsRevision(control.revision, action) &&
      !spans.some((span) => covers(span, control.revision!)));
  });
}

function sameAuthorFieldGroup(xml: string, seeds: XmlElementSpan[], action: 'accept' | 'reject'): XmlElementSpan[] | undefined {
  if (!seeds.some((span) => fieldMarkup.test(xml.slice(span.start, span.end)))) return seeds;
  if (seeds.some((span) => revisionCannotJoinField(span) || keepsRevision(span, action))) return undefined;
  const authorOf = (span: XmlElementSpan) => readRevisionAuthor(xml.slice(span.start, span.openEnd));
  const author = authorOf(seeds[0]);
  const covers = (outer: XmlElementSpan, inner: XmlElementSpan) =>
    inner.start >= outer.start && inner.end <= outer.end;
  const discarded = [...seeds];
  const included = (span: XmlElementSpan) =>
    discarded.some((item) => item.start === span.start && item.end === span.end);
  const fields = analyzeComplexFields(xml);
  let grew = true;
  while (grew) {
    grew = false;
    for (const field of fields) {
      const touched = field.controls.some((control) =>
        control.delimiter && discarded.some((span) => covers(span, control.span)));
      if (!touched) continue;
      if (!field.complete) return undefined;
      for (const control of field.controls) {
        if (!control.revision || discarded.some((span) => covers(span, control.span))) continue;
        if (authorOf(control.revision) !== author) return undefined;
        if (revisionCannotJoinField(control.revision) || keepsRevision(control.revision, action)) return undefined;
        if (!included(control.revision)) {
          discarded.push(control.revision);
          grew = true;
        }
      }
    }
  }
  return discarded;
}

// Dropping a delimiter from a split field also drops its remaining control and
// instruction elements. Runs with untracked result text stay in the document.
function getFieldRemovalEdits(xml: string, discarded: XmlElementSpan[]): XmlEdit[] | undefined {
  if (!discarded.some((span) => fieldMarkup.test(xml.slice(span.start, span.end)))) return [];
  type Control = { span: XmlElementSpan; delimiter: boolean; inRevision: boolean };
  type Field = { controls: Control[]; complete: boolean };
  const fields: Field[] = [];
  function visit(span: XmlElementSpan, stack: Field[], inRevision: boolean) {
    if (/^w:(?:footnote|endnote|txbxContent|fldSimple)$/.test(span.name)) stack = [];
    inRevision ||= storyRevisionName.test(span.name);
    if (fieldElement.test(span.name)) {
      const type = span.name === 'w:fldChar'
        ? getAttr(xml.slice(span.start, span.openEnd), 'w:fldCharType') : undefined;
      if (type === 'begin') {
        const field = { controls: [], complete: false };
        fields.push(field);
        stack.push(field);
      }
      const control = { span, delimiter: type !== undefined, inRevision };
      const current = stack.at(-1);
      if (current) current.controls.push(control);
      else if (control.delimiter) fields.push({ controls: [control], complete: false });
      if (type === 'end' && current) {
        current.complete = true;
        stack.pop();
      }
    }
    for (const child of span.children) visit(child, stack, inRevision);
  }
  const stack: Field[] = [];
  for (const root of indexXmlElements(xml)) visit(root, stack, false);

  const isDiscarded = ({ span }: Control) => discarded.some((revision) => span.start >= revision.start && span.end <= revision.end);
  const edits: XmlEdit[] = [];
  for (const { controls, complete } of fields) {
    if (!controls.some((control) => control.delimiter && isDiscarded(control))) continue;
    const remaining = controls.filter((control) => !isDiscarded(control));
    if (remaining.length === 0) continue;
    if (!complete || remaining.some((control) => control.inRevision)) return undefined;
    edits.push(...remaining.map(({ span }) => ({ span, replacement: '' })));
  }
  return edits;
}

function fragmentHasRevision(xml: string): boolean {
  const visit = (element: XmlElementSpan): boolean =>
    storyRevisionName.test(element.name) ||
    propertyRevisionName.test(element.name) ||
    element.name === 'w:tblGridChange' ||
    /^(?:w:cellIns|w:cellDel|w:cellMerge|w:numberingChange)$/.test(element.name) ||
    element.children.some(visit);
  return indexXmlElements(xml).some(visit);
}

function segmentsFromInlineXml(xml: string, sourceSegmentId: string): TextSegment[] {
  return parseParagraphXml(`<w:p>${xml}</w:p>`, `${sourceSegmentId}~kept`, new Map()).segments;
}

// Project the body segments to XML to pair delimiters across paragraph boundaries.
// Only segments whose XML changes are updated, preserving IDs and review metadata
// for every other segment, including proposals made during the current session.
export function resolveBodyXmlChange(model: DocumentModel, changeId: string, action: 'accept' | 'reject'): ApplyResult | undefined {
  const paragraphs = model.blocks.flatMap((block) =>
    block.kind === 'paragraph' ? [block] : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)));
  const matches = (segment: TextSegment) => segment.type !== 'text' && (segment.changeId || segment.id) === changeId;
  const needsXmlResolve = (segment: TextSegment) => {
    const raw = segment.rawRevisionXml;
    return raw && (!segment.revisionRuns || preservedRevisionMarkup.test(raw) || revisionHidesInnerMarkup(raw));
  };
  if (!paragraphs.some((para) => para.segments.some((segment) => matches(segment) && needsXmlResolve(segment)))) {
    return undefined;
  }

  let length = 0;
  const pieces = paragraphs.flatMap((para) => para.segments.flatMap((segment) => {
    const raw = segment.rawRevisionXml ?? segment.rawInlineXml;
    if (!raw && !matches(segment)) return [];
    const fragment = raw ?? `<w:${segment.type}>${renderSegmentRuns(segment, para.rawDefaultRPrXml)}</w:${segment.type}>`;
    const start = length;
    length += fragment.length;
    return [{ para, segment, fragment, start, end: length }];
  }));
  const xml = pieces.map(({ fragment }) => fragment).join('');
  const roots = new Map(indexXmlElements(xml).map((span) => [span.start, span]));
  const targets = pieces.filter(({ segment }) => matches(segment));
  const spans = targets.map(({ start }) => roots.get(start)!);
  const seeds = spans.filter((span) => !keepsRevision(span, action));
  if (keptFieldNeedsDiscardedPeer(xml, spans, action)) return { status: 'rejected', reason: unsupportedStoryChange };
  const grouped = sameAuthorFieldGroup(xml, seeds, action);
  if (!grouped) return { status: 'rejected', reason: unsupportedStoryChange };
  const fieldEdits = getFieldRemovalEdits(xml, grouped);
  if (!fieldEdits) return { status: 'rejected', reason: unsupportedStoryChange };
  const edits = new Map(spans.map((span) => [span.start, revisionEdit(xml, span, action)]));
  for (const span of grouped) {
    if (!edits.has(span.start)) edits.set(span.start, revisionEdit(xml, span, action));
  }
  const rewrites = pieces.flatMap((piece) => {
    const revision = edits.get(piece.start);
    const related = revision ? [revision] : fieldEdits.filter(({ span }) => span.start >= piece.start && span.end <= piece.end);
    return related.length ? [{ ...piece, related }] : [];
  });
  for (const { para } of rewrites) {
    const reason = para.paragraphRewriteBlocker;
    if (reason) return { status: 'rejected', reason };
  }
  const dirtyAnchors = new Set(model.dirtyAnchors ?? []);
  for (const { para, segment, fragment, start, related } of rewrites) {
    const replacement = applyXmlEdits(fragment, related, start);
    const index = para.segments.indexOf(segment);
    if (replacement) {
      const promoted = fragmentHasRevision(replacement)
        ? segmentsFromInlineXml(replacement, segment.id)
        : [];
      if (promoted.length > 0) {
        para.segments.splice(index, 1, ...promoted);
      } else {
        const rawInlineKind = fieldMarkup.test(replacement) || /<w:fldSimple\b/.test(replacement) ? 'field' as const
          : /<w:hyperlink\b/.test(replacement) ? 'hyperlink' as const : undefined;
        const rootSpan = roots.get(start);
        const kept = rootSpan ? keepsRevision(rootSpan, action) : true;
        const text = extractTextFromXmlFragment(replacement, 'w:t') || (kept ? segment.text : '');
        const parsed = parseParagraphXml(`<w:p>${replacement}</w:p>`, `${segment.id}~kept`, new Map());
        if (rawInlineKind || parsed.paragraphRewriteBlocker) {
          para.segments[index] = { id: segment.id, type: 'text', text, rawInlineXml: replacement, rawInlineKind };
        } else {
          para.segments.splice(index, 1, ...parsed.segments);
        }
      }
    } else {
      para.segments.splice(index, 1);
    }
    if (para.trackedChangeId === changeId) {
      para.isNewTrackedParagraph = false;
      para.trackedChangeId = undefined;
      para.needsVerification = false;
    }
    para.dirty = true;
    dirtyAnchors.add(para.anchorId);
  }
  model.dirtyAnchors = [...dirtyAnchors];
  model.docRevision += 1;
  const relatedChangeIds = [...new Set(pieces.flatMap(({ segment, start }) => {
    if (!grouped.some((span) => span.start === start)) return [];
    const id = segment.changeId || segment.id;
    return id && id !== changeId ? [id] : [];
  }))];
  return { status: 'applied', changeId, docRevision: model.docRevision,
    ...(relatedChangeIds.length ? { relatedChangeIds } : {}) };
}

function spansOverlap(left: { start: number; end: number }, right: { start: number; end: number }): boolean {
  return left.start < right.end && right.start < left.end;
}

function patchBodyStoryChange(
  model: DocumentModel,
  part: StoryPart,
  removed: XmlElementSpan[],
): boolean {
  const blockSpans = indexDocumentBodySpans(part.xml, part.bodyAnchors);
  const paragraphs = model.blocks.flatMap((block) =>
    block.kind === 'paragraph' ? [block] : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)));
  const originalFragments = new Set(removed.map((span) => part.xml.slice(span.start, span.end)));
  const targetNames = new Set(removed.map((span) => span.name));
  const paragraphSpans = blockSpans.flatMap((span) => span.kind === 'paragraph' ? [span] : span.rows.flat(2));
  const affectedAnchors = new Set(paragraphSpans.filter((span) =>
    removed.some((item) => spansOverlap(span, item))
  ).map(({ anchorId }) => anchorId));
  for (const para of paragraphs) {
    if (!affectedAnchors.has(para.anchorId)) continue;
    para.segments = para.segments.flatMap((segment) => {
      const field = segment.rawInlineXml ? 'rawInlineXml' : 'rawRevisionXml';
      const original = segment[field];
      if (!original || ![...targetNames].some((name) => original.includes(`<${name}`))) return [segment];
      const matches: XmlElementSpan[] = [];
      function visit(span: XmlElementSpan) {
        if (targetNames.has(span.name) && originalFragments.has(original!.slice(span.start, span.end))) {
          matches.push(span);
        } else {
          span.children.forEach(visit);
        }
      }
      indexXmlElements(original).forEach(visit);
      if (!matches.length) return [segment];
      const replacement = applyXmlEdits(original, matches.map((span) => ({ span, replacement: '' })));
      if (!replacement) return [];
      return [{ ...segment, [field]: replacement }];
    });
  }
  return true;
}

function acceptInsertedContentControl(
  model: DocumentModel,
  change: StoryChange,
  changes: StoryChange[],
): string[] | undefined {
  const { part, summary } = change;
  const control = change.customXmlRange?.insertedControl;
  const peers = control
    ? changes.filter((candidate) =>
      candidate !== change &&
      candidate.part === part &&
      candidate.summary.author === summary.author &&
      !candidate.summary.resolutionMessage &&
      candidate.customXmlRange?.insertedControl === control)
    : [];
  const markers = [...change.markers, ...peers.flatMap((peer) => peer.markers)];
  const unique = markers.filter((span, index) => markers.findIndex((item) => item.start === span.start) === index);
  if (summary.partName === bodyPartName && !patchBodyStoryChange(model, part, unique)) return undefined;
  part.xml = applyXmlEdits(part.xml, unique.map((span) => ({ span, replacement: '' })));
  return peers.map((peer) => peer.summary.changeId);
}

function locateModelParagraph(model: DocumentModel, anchorId: string): {
  paragraph: ParagraphBlock;
  drop: () => void;
} | undefined {
  const top = model.blocks.findIndex((block) => block.kind === 'paragraph' && block.anchorId === anchorId);
  if (top >= 0) {
    const paragraph = model.blocks[top];
    if (paragraph.kind !== 'paragraph') return undefined;
    return { paragraph, drop: () => { model.blocks.splice(top, 1); } };
  }
  for (const block of model.blocks) {
    if (block.kind !== 'table') continue;
    for (const row of block.rows) {
      for (const cell of row.cells) {
        const index = cell.paragraphs.findIndex((item) => item.anchorId === anchorId);
        if (index < 0) continue;
        return { paragraph: cell.paragraphs[index], drop: () => { cell.paragraphs.splice(index, 1); } };
      }
    }
  }
  return undefined;
}

function bodyAnchorAt(part: StoryPart, start: number): string | undefined {
  const spans = indexDocumentBodySpans(part.xml, part.bodyAnchors);
  return spans.flatMap((span) => span.kind === 'paragraph' ? [span] : span.rows.flat(2))
    .find((span) => span.start === start)?.anchorId;
}

function paragraphContent(xml: string, paragraph: XmlElementSpan): string {
  const properties = paragraph.children.find((child) => child.name === 'w:pPr');
  return xml.slice(properties ? properties.end : paragraph.openEnd, paragraph.closeStart);
}

function propertiesWithoutMark(xml: string, paragraph: XmlElementSpan, mark: XmlElementSpan): string {
  const properties = paragraph.children.find((child) => child.name === 'w:pPr');
  if (!properties) return '';
  return applyXmlEdits(xml.slice(properties.start, properties.end), [{ span: mark, replacement: '' }], properties.start);
}

function paragraphPropertiesBlockMerge(xml: string, paragraph: XmlElementSpan): boolean {
  const properties = paragraph.children.find((child) => child.name === 'w:pPr');
  if (!properties) return false;
  const blocked = (element: XmlElementSpan): boolean =>
    element.name === 'w:sectPr' ||
    propertyRevisionName.test(element.name) ||
    element.name === 'w:ins' || element.name === 'w:del' ||
    element.name === 'w:moveFrom' || element.name === 'w:moveTo' ||
    element.children.some(blocked);
  return properties.children.some(blocked) || xml.slice(properties.start, properties.end).includes('<w:sectPr');
}

function hasParagraphMark(paragraph: XmlElementSpan): boolean {
  const properties = paragraph.children.find((child) => child.name === 'w:pPr');
  const runProperties = properties?.children.find((child) => child.name === 'w:rPr');
  return Boolean(runProperties?.children.some((child) =>
    (child.name === 'w:ins' || child.name === 'w:del') && child.children.length === 0));
}

// Accepting an inserted paragraph mark keeps the break. Rejecting it, or accepting
// a deleted mark, joins this paragraph with the next one. Anything other than an
// immediate sibling paragraph is left untouched and reported unresolved.
function resolveParagraphMark(model: DocumentModel, change: StoryChange, action: 'accept' | 'reject'): boolean | string {
  const revision = change.revisions[0];
  const paragraph = revision?.paragraph;
  const mark = revision?.span;
  if (!revision?.paragraphMark || !paragraph || !mark) return false;
  const removeOnly = (mark.name === 'w:ins') === (action === 'accept');
  const parent = revision.paragraphParent;
  const following = parent?.children[parent.children.indexOf(paragraph) + 1];
  const { part } = change;
  const isBody = change.summary.partName === bodyPartName;

  if (!removeOnly && following?.name !== 'w:p') {
    // Rejecting an inserted paragraph mark across a block-level <w:sdt> boundary (e.g. Google Docs redline exports).
    if (action !== 'reject' || mark.name !== 'w:ins' || !revision.id || !/^\d+$/.test(revision.id)) return false;
    const patched = rejectBlockSdtInsertedMarkXml(part.xml, Number(revision.id));
    if (!patched) return false;
    const anchor = isBody ? bodyAnchorAt(part, patched.removedParagraph.start) : undefined;
    const located = anchor ? locateModelParagraph(model, anchor) : undefined;
    if (isBody && !located) return false;
    const followingAnchor = isBody ? bodyAnchorAt(part, patched.targetParagraph.start) : undefined;
    const followingLocated = followingAnchor ? locateModelParagraph(model, followingAnchor) : undefined;
    if (isBody && !followingLocated) return false;
    const blocker = located?.paragraph.paragraphRewriteBlocker ?? followingLocated?.paragraph.paragraphRewriteBlocker;
    if (blocker) return blocker;
    if (located && followingLocated && anchor) {
      const wasDirty = located.paragraph.dirty || Boolean(model.dirtyAnchors?.includes(anchor));
      followingLocated.paragraph.segments = [...located.paragraph.segments, ...followingLocated.paragraph.segments];
      located.drop();
      model.dirtyAnchors = model.dirtyAnchors?.filter((id) => id !== anchor);
      if (wasDirty && followingAnchor) {
        followingLocated.paragraph.dirty = true;
        model.dirtyAnchors = [...new Set([...(model.dirtyAnchors ?? []), followingAnchor])];
      }
      if (part.bodyAnchors?.includes(anchor)) {
        part.bodyAnchors = part.bodyAnchors.filter((id) => id !== anchor);
      }
    }
    part.xml = patched.xml;
    return true;
  }

  if (!removeOnly && (
    following?.name !== 'w:p' ||
    hasParagraphMark(following) ||
    following.children.some((child) => child.name === 'w:sectPr') ||
    paragraphPropertiesBlockMerge(change.part.xml, following!)
  )) return false;

  const anchor = isBody ? bodyAnchorAt(part, paragraph.start) : undefined;
  const located = anchor ? locateModelParagraph(model, anchor) : undefined;
  if (isBody && !located) return false;
  const followingAnchor = !removeOnly && isBody ? bodyAnchorAt(part, following!.start) : undefined;
  const followingLocated = followingAnchor ? locateModelParagraph(model, followingAnchor) : undefined;
  if (!removeOnly && isBody && !followingLocated) return false;
  const blocker = !removeOnly && (located?.paragraph.paragraphRewriteBlocker ?? followingLocated?.paragraph.paragraphRewriteBlocker);
  if (blocker) return blocker;

  const properties = propertiesWithoutMark(part.xml, paragraph, mark);
  if (located) located.paragraph.rawPPrXml = properties || undefined;
  if (located && followingLocated && followingAnchor) {
    located.paragraph.segments = [...located.paragraph.segments, ...followingLocated.paragraph.segments];
    followingLocated.drop();
    model.dirtyAnchors = model.dirtyAnchors?.filter((id) => id !== followingAnchor);
    if (part.bodyAnchors?.includes(followingAnchor)) {
      part.bodyAnchors = part.bodyAnchors.filter((id) => id !== followingAnchor);
    }
  }

  const replacement = removeOnly
    ? ''
    : `${part.xml.slice(paragraph.start, paragraph.openEnd)}${properties}${paragraphContent(part.xml, paragraph)}${paragraphContent(part.xml, following!)}</w:p>`;
  const edits: XmlEdit[] = removeOnly
    ? [{ span: mark, replacement }]
    : [{ span: { start: paragraph.start, end: following!.end }, replacement }];
  part.xml = applyXmlEdits(part.xml, edits);
  return true;
}

export function resolveStoryChange(model: DocumentModel, changeId: string, action: 'accept' | 'reject', lawyerAuthor?: string): ApplyResult | undefined {
  if (!changeId.startsWith('part:')) return undefined;
  const changes = getStoryChanges(model, lawyerAuthor);
  const change = changes.find(({ summary }) => summary.changeId === changeId);
  if (!change) return undefined;
  const { part, summary, revisions, markers } = change;
  if (summary.resolutionMessage) return { status: 'rejected', reason: summary.resolutionMessage };

  let relatedChangeIds: string[] | undefined;
  if (change.customXmlRange) {
    if (summary.resolutionMessage) return { status: 'rejected', reason: summary.resolutionMessage };
    if (action === 'reject') return { status: 'rejected', reason: insertedControlRejectMessage(summary.locationLabel) };
    relatedChangeIds = acceptInsertedContentControl(model, change, changes);
    if (!relatedChangeIds) return { status: 'rejected', reason: unsupportedStoryChange };
  } else if (revisions.length === 1 && revisions[0].paragraphMark) {
    const result = resolveParagraphMark(model, change, action);
    if (result !== true) return { status: 'rejected', reason: result || unsupportedStoryChange };
  } else {
    const spans = revisions.map(({ span }) => span);
    const seeds = spans.filter((span) => !keepsRevision(span, action));
    if (keptFieldNeedsDiscardedPeer(part.xml, spans, action)) return { status: 'rejected', reason: unsupportedStoryChange };
    const grouped = sameAuthorFieldGroup(part.xml, seeds, action);
    if (!grouped) return { status: 'rejected', reason: unsupportedStoryChange };
    const fieldEdits = getFieldRemovalEdits(part.xml, grouped);
    if (!fieldEdits) return { status: 'rejected', reason: unsupportedStoryChange };
    const peers = changes.filter((candidate) =>
      candidate !== change && candidate.part === part && candidate.revisions.some((revision) =>
        grouped.some((span) => span.start === revision.span.start && span.end === revision.span.end)));
    const seen = new Set(spans.map((span) => `${span.start}:${span.end}`));
    const extra = peers.flatMap((candidate) => candidate.revisions.map(({ span }) => span))
      .filter((span) => !seen.has(`${span.start}:${span.end}`));
    const edits = [
      ...spans.map((span) => revisionEdit(part.xml, span, action)),
      ...extra.map((span) => revisionEdit(part.xml, span, action)),
      ...markers.map((span) => ({ span, replacement: '' })),
      ...peers.flatMap((candidate) => candidate.markers.map((span) => ({ span, replacement: '' }))),
      ...fieldEdits,
    ];
    part.xml = applyXmlEdits(part.xml, edits);
    const peerIds = peers.map(({ summary }) => summary.changeId);
    relatedChangeIds = [...new Set([...(relatedChangeIds ?? []), ...peerIds])];
  }
  part.dirty = true;
  if (summary.partName === 'word/header1.xml') model.metadata.headerText = extractTextFromXmlFragment(part.xml, 'w:t');
  if (summary.partName === 'word/footer1.xml') model.metadata.footerText = extractTextFromXmlFragment(part.xml, 'w:t');
  model.docRevision += 1;
  return { status: 'applied', changeId, docRevision: model.docRevision,
    ...(relatedChangeIds?.length ? { relatedChangeIds } : {}) };
}

export async function parseDocxBuffer(
  buffer: ArrayBuffer | Buffer | Uint8Array,
  meta: Partial<DocumentModel> = {},
  blockAnchors?: readonly string[],
): Promise<DocumentModel> {
  const zip = await JSZip.loadAsync(buffer);
  const documentXml = await zip.file('word/document.xml')?.async('string');
  if (!documentXml) {
    throw new Error('Nieprawidłowy plik .docx: brak części word/document.xml');
  }

  const commentsXml = (await zip.file('word/comments.xml')?.async('string')) ?? null;
  const storyParts = new Map<string, StoryPart>([[bodyPartName, { xml: documentXml, dirty: false }]]);
  const passive: Array<{ file: string; xml: string }> = [];
  const packageParts: Array<{ file: string; xml: string }> = [];
  for (const entry of Object.values(zip.files)) {
    if (entry.dir) continue;
    if (!wordXmlPart.test(entry.name)) {
      if (!/\.(?:xml|rels)$/i.test(entry.name)) continue;
      const xml = decodeXmlBytes(await entry.async('uint8array'), false);
      packageParts.push({ file: entry.name, xml });
      continue;
    }
    const xml = decodeXmlBytes(await entry.async('uint8array'), false);
    if (storyPartName.test(entry.name) || /^word\/numbering\.xml$/i.test(entry.name)) {
      storyParts.set(entry.name, { xml, dirty: false });
    } else if (entry.name !== bodyPartName) {
      passive.push({ file: entry.name, xml });
    }
  }
  const headerXml = storyParts.get('word/header1.xml')?.xml ?? '';
  const footerXml = storyParts.get('word/footer1.xml')?.xml ?? '';
  const coreXml = (await zip.file('docProps/core.xml')?.async('string')) ?? '';

  const spans = indexDocumentBodySpans(documentXml, blockAnchors);
  storyParts.get(bodyPartName)!.bodyAnchors = spans.map(({ anchorId }) => anchorId);
  const blocks: DocumentBlock[] = [];
  const commentAnchorMap = new Map<string, string>();

  const numberingXml = await zip.file('word/numbering.xml')?.async('string');
  const numberingData = numberingXml
    ? indexNumberingLevels(numberingXml)
    : { levels: new Map<string, NumberingLevel>(), levelStyleLinks: new Map<string, { numId: string; ilvl: number }>() };
  const numbering = numberingData.levels;
  const stylesXml = await zip.file('word/styles.xml')?.async('string');
  const styleNumbering = indexStyleNumbering(stylesXml, numberingData.levelStyleLinks);
  const documentRelsXml = await zip.file('word/_rels/document.xml.rels')?.async('string');
  const relsTargets = parseDocumentRelsTargets(documentRelsXml);
  const documentBookmarks = collectDocumentBookmarks(documentXml);
  const fieldState = { depth: 0 };
  const parseParagraph = ({ rawXml, anchorId }: ParagraphSpan) => {
    const paragraph = parseParagraphXml(rawXml, anchorId, commentAnchorMap, fieldState, styleNumbering);
    if (paragraph.numId) {
      const level = numbering.get(`${paragraph.numId}:${paragraph.ilvl ?? 0}`);
      paragraph.numberingLevelText = level?.text;
      paragraph.numberingStart = level?.start;
    }
    annotateParagraphHyperlinks(paragraph, relsTargets, documentBookmarks);
    return paragraph;
  };

  for (const span of spans) {
    if (span.kind === 'paragraph') {
      const parsed = parseParagraph(span);
      blocks.push(parsed);
    } else {
      const rows = span.rows.map((row, rowIndex) => ({
        rowIndex,
        cells: row.map((cell, colIndex) => ({
          anchorId: `${span.anchorId}.r_${rowIndex}.c_${colIndex}`,
          rowIndex,
          colIndex,
          isHeader: rowIndex === 0,
          paragraphs: cell.map(parseParagraph),
        })),
      }));
      blocks.push({ kind: 'table', tableId: span.anchorId, rows });
    }
  }

  const firstAnchor =
    blocks.find((b): b is ParagraphBlock => b.kind === 'paragraph')?.anchorId ?? 'p_001';
  const comments = parseCommentsXml(commentsXml, commentAnchorMap, firstAnchor);

  for (const comment of comments) {
    if (!comment.quote) {
      const targetPara = findFirstParaText(blocks, comment.anchorId);
      comment.quote = targetPara.slice(0, 64);
    }
  }

  const titleMatch = coreXml.match(/<dc:title>([\s\S]*?)<\/dc:title>/);
  const creatorMatch = coreXml.match(/<dc:creator>([\s\S]*?)<\/dc:creator>/);
  const modByMatch = coreXml.match(/<cp:lastModifiedBy>([\s\S]*?)<\/cp:lastModifiedBy>/);

  const metadata: DocumentMetadata = {
    title: titleMatch ? unescapeXml(titleMatch[1]) : meta.fileName || 'Dokument',
    headerText: extractTextFromXmlFragment(headerXml, 'w:t') || '',
    footerText: extractTextFromXmlFragment(footerXml, 'w:t') || '',
    creator: creatorMatch ? unescapeXml(creatorMatch[1]) : 'Kancelaria Prawna',
    lastModifiedBy: modByMatch ? unescapeXml(modByMatch[1]) : 'Kancelaria Prawna',
  };

  const model: DocumentModel = {
    docId: meta.docId || `doc_${Date.now()}`,
    fileName: meta.fileName || 'dokument.docx',
    originalPath: meta.originalPath || '',
    workingPath: meta.workingPath || '',
    sessionPath: meta.sessionPath || '',
    originalSha256: meta.originalSha256 || '',
    docRevision: meta.docRevision ?? 1,
    mode: meta.mode ?? 'review',
    metadata,
    blocks,
    comments,
    lastCheckpointAt: meta.lastCheckpointAt ?? null,
    dirtyAnchors: [],
    commentsDirty: false,
  };
  storyPartsByDocument.set(model, storyParts);
  passiveWordParts.set(model, passive);
  packageExportParts.set(model, packageParts);
  return model;
}

export interface StoryPartSnapshot {
  file: string;
  xml: string;
  dirty: boolean;
  bodyAnchors?: string[];
}

export function snapshotStoryParts(model: DocumentModel): StoryPartSnapshot[] {
  return [...(storyPartsByDocument.get(model) ?? [])].map(([file, part]) => ({
    file,
    xml: part.xml,
    dirty: part.dirty,
    bodyAnchors: part.bodyAnchors ? [...part.bodyAnchors] : undefined,
  }));
}

export function restoreStoryParts(model: DocumentModel, snapshot: readonly StoryPartSnapshot[]): void {
  const parts = new Map<string, StoryPart>();
  for (const item of snapshot) {
    parts.set(item.file, {
      xml: item.xml,
      dirty: item.dirty,
      bodyAnchors: item.bodyAnchors ? [...item.bodyAnchors] : undefined,
    });
  }
  storyPartsByDocument.set(model, parts);
}

export function rebaseStoryParts(model: DocumentModel, checkpoint: DocumentModel): void {
  const parts = storyPartsByDocument.get(checkpoint);
  if (!parts) return;
  const body = parts.get(bodyPartName);
  if (body) body.bodyAnchors = model.blocks.map((block) => block.kind === 'paragraph' ? block.anchorId : block.tableId);
  storyPartsByDocument.set(model, parts);
  const passive = passiveWordParts.get(checkpoint);
  if (passive) passiveWordParts.set(model, passive);
  const packageParts = packageExportParts.get(checkpoint);
  if (packageParts) packageExportParts.set(model, packageParts);
}


function findFirstParaText(blocks: DocumentBlock[], anchorId: string): string {
  for (const b of blocks) {
    if (b.kind === 'paragraph' && b.anchorId === anchorId) {
      return b.segments
        .filter((s) => s.type !== 'del')
        .map((s) => s.text)
        .join('');
    }
    if (b.kind === 'table') {
      for (const r of b.rows) {
        for (const c of r.cells) {
          for (const p of c.paragraphs) {
            if (p.anchorId === anchorId || c.anchorId === anchorId) {
              return p.segments
                .filter((s) => s.type !== 'del')
                .map((s) => s.text)
                .join('');
            }
          }
        }
      }
    }
  }
  return '';
}

function newCommentRanges(
  para: ParagraphBlock,
  attachedComments: Array<{ numericId: string; thread: CommentThread }>
) {
  const existing = new Set(para.segments.flatMap((segment) => [
    ...(segment.commentRangeIds ?? []),
    ...([...`${segment.rawInlineXml ?? ''}${segment.rawRevisionXml ?? ''}`.matchAll(/<w:commentReference\b[^>]*>/g)]
      .flatMap(([tag]) => getAttr(tag, 'w:id') ?? [])),
  ]));
  // R5b-6: a comment the file has without a range (only a reference) stays without one; its anchor is only a fallback.
  return attachedComments.filter(({ numericId, thread }) => !existing.has(numericId) && !thread.noRangeInFile);
}

function renderSegmentRuns(segment: TextSegment, defaultRPrXml = ''): string {
  const deleted = segment.type === 'del';
  const tag = deleted ? 'delText' : 't';
  return (segment.revisionRuns ?? [segment]).map(({ text, runFormat, originalTextXml }) => {
    let textXml = `<w:${tag} xml:space="preserve">${escapeXml(text)}</w:${tag}>`;
    if (originalTextXml?.text === text) {
      textXml = originalTextXml.deleted === deleted ? originalTextXml.xml
        : originalTextXml.xml.replace(/<(\/?)(?:w:t|w:delText)(?=[\s/>])/g, `<$1w:${tag}`);
    }
    const properties = runFormat ? runFormat.propertiesXml ?? '' : defaultRPrXml;
    return `${runFormat?.openXml ?? '<w:r>'}${properties}${textXml}</w:r>`;
  }).join('');
}

function renderParagraphToOoxml(
  para: ParagraphBlock,
  commentsByAnchor: Map<string, Array<{ numericId: string; thread: CommentThread }>>,
  revIdCounter: { value: number }
): string {
  const blocker = para.paragraphRewriteBlocker;
  if (blocker) throw new Error(blocker);
  const attachedComments = newCommentRanges(para, commentsByAnchor.get(para.anchorId) ?? []);

  // Preserve original <w:pPr> (including w:numPr, spacing, borders, alignment) during in-place patching!
  let pPrXml = '';
  if (para.rawPPrXml) {
    pPrXml = para.rawPPrXml;
  } else if (para.rawParagraphOpenXml) {
    pPrXml = '';
  } else if (para.hasAutoNumbering) {
    const numId = para.numId || '1';
    const ilvl = para.ilvl ?? 0;
    const styleTag = para.style !== 'Normal' ? `<w:pStyle w:val="${escapeXml(para.style)}"/>` : '';
    pPrXml = `<w:pPr>${styleTag}<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${escapeXml(numId)}"/></w:numPr></w:pPr>`;
  } else if (para.style !== 'Normal') {
    pPrXml = `<w:pPr><w:pStyle w:val="${escapeXml(para.style)}"/></w:pPr>`;
  }

  const rangeStarts = attachedComments
    .map((c) => `<w:commentRangeStart w:id="${c.numericId}"/>`)
    .join('');

  const runsXml = para.segments
    .map((seg) => {
      if (seg.type === 'text') {
        if (seg.rawInlineXml) return seg.rawInlineXml;
        return renderSegmentRuns(seg, para.rawDefaultRPrXml);
      }
      if (seg.rawRevisionXml) return seg.rawRevisionXml;
      const rid = seg.ooxmlId ??= String(revIdCounter.value++);
      const author = escapeXml(seg.author || 'Asystent');
      const date = escapeXml(seg.date || new Date().toISOString());
      return `<w:${seg.type} w:id="${rid}" w:author="${author}" w:date="${date}">${renderSegmentRuns(seg, para.rawDefaultRPrXml)}</w:${seg.type}>`;
    })
    .join('');

  const rangeEnds = attachedComments
    .map(
      (c) =>
        `<w:commentRangeEnd w:id="${c.numericId}"/><w:r><w:commentReference w:id="${c.numericId}"/></w:r>`
    )
    .join('');

  return `${para.rawParagraphOpenXml || '<w:p>'}${pPrXml}${rangeStarts}${runsXml}${rangeEnds}</w:p>`;
}

function renderTableToOoxml(
  table: TableBlock,
  commentsByAnchor: Map<string, Array<{ numericId: string; thread: CommentThread }>>,
  revIdCounter: { value: number }
): string {
  const tblPr = `<w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/></w:tblBorders></w:tblPr>`;

  const rowsXml = table.rows
    .map((row) => {
      const cellsXml = row.cells
        .map((cell) => {
          const shd = cell.isHeader
            ? '<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/></w:tcPr>'
            : '';
          const parasXml = cell.paragraphs
            .map((p) => renderParagraphToOoxml(p, commentsByAnchor, revIdCounter))
            .join('');
          return `<w:tc>${shd}${parasXml}</w:tc>`;
        })
        .join('');
      return `<w:tr>${cellsXml}</w:tr>`;
    })
    .join('');

  return `<w:tbl>${tblPr}${rowsXml}</w:tbl>`;
}

function buildCommentsStructures(comments: CommentThread[], idCounter: { value: number }) {
  const commentsByAnchor = new Map<string, Array<{ numericId: string; thread: CommentThread }>>();
  const commentEntriesXml: string[] = [];

  for (const thread of comments) {
    const parentNumId = thread.ooxmlId ??= String(idCounter.value++);
    const list = commentsByAnchor.get(thread.anchorId) ?? [];
    list.push({ numericId: parentNumId, thread });
    commentsByAnchor.set(thread.anchorId, list);

    commentEntriesXml.push(
      thread.rawCommentXml ?? `<w:comment w:id="${parentNumId}" w:author="${escapeXml(thread.author)}" w:date="${escapeXml(thread.date)}" w:initials="${escapeXml(thread.initials || deriveInitials(thread.author))}"><w:p><w:r><w:t xml:space="preserve">${escapeXml(thread.body)}</w:t></w:r></w:p></w:comment>`
    );

    for (const reply of thread.replies) {
      const replyNumId = reply.ooxmlId ??= String(idCounter.value++);
      list.push({ numericId: replyNumId, thread });
      commentEntriesXml.push(
        reply.rawCommentXml ?? `<w:comment w:id="${replyNumId}" w:author="${escapeXml(reply.author)}" w:date="${escapeXml(reply.date)}" w:initials="${escapeXml(reply.initials || deriveInitials(reply.author))}"><w:p><w:r><w:t xml:space="preserve">[reply:${parentNumId}] ${escapeXml(reply.body)}</w:t></w:r></w:p></w:comment>`
      );
    }
  }

  return { commentsByAnchor, commentEntriesXml };
}

/**
 * In-place OOXML patching (PRD review pkt 4):
 * When `baseZipBytes` is provided:
 * - Every untouched ZIP part stays byte-for-byte identical.
 * - Inside `word/document.xml`, ONLY dirty paragraphs (and newly inserted paragraphs) are replaced/inserted.
 * - If no edits occurred (`dirtyAnchors.length === 0 && !commentsDirty`), returns original ZIP untouched!
 */
export async function serializeModelToDocxBuffer(
  model: DocumentModel,
  baseZipBytes?: Uint8Array | Buffer | ArrayBuffer,
  baseBlockAnchors?: readonly string[]
): Promise<Uint8Array> {
  if (baseZipBytes) {
    return patchBaseDocxInPlace(model, baseZipBytes, baseBlockAnchors);
  }
  return buildFreshDocxPackage(model);
}

/**
 * Removes `<w:trackRevisions>` elements (self-closing, expanded `<w:trackRevisions></w:trackRevisions>`,
 * or with attributes like `w:val="1"`) from `word/settings.xml` using exact XML element spans so no
 * orphan closing tag can ever be left behind.
 */
export function stripTrackRevisionsXml(settingsXml: string): string {
  const edits: XmlEdit[] = [];
  const visit = (element: XmlElementSpan): void => {
    if (element.name === 'w:trackRevisions' || element.name === 'trackRevisions' || element.name.endsWith(':trackRevisions')) {
      edits.push({ span: element, replacement: '' });
      return;
    }
    element.children.forEach(visit);
  };
  indexXmlElements(settingsXml).forEach(visit);
  return edits.length ? applyXmlEdits(settingsXml, edits) : settingsXml;
}

async function patchBaseDocxInPlace(
  model: DocumentModel,
  baseZipBytes: Uint8Array | Buffer | ArrayBuffer,
  baseBlockAnchors?: readonly string[]
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(baseZipBytes);
  for (const [file, { xml, dirty }] of storyPartsByDocument.get(model) ?? []) {
    if (dirty) zip.file(file, declaredAsUtf8(repairParagraphContainers(xml)));
  }

  const dirtySet = new Set(model.dirtyAnchors ?? []);

  // Also detect any paragraph flagged dirty or newly inserted / deleted vs base XML
  const modelParagraphMap = new Map<string, ParagraphBlock>();
  const topLevelOrder: Array<{ kind: 'paragraph' | 'table'; anchorId: string; para?: ParagraphBlock }> = [];
  for (const block of model.blocks) {
    if (block.kind === 'paragraph') {
      modelParagraphMap.set(block.anchorId, block);
      if (block.dirty) dirtySet.add(block.anchorId);
      topLevelOrder.push({ kind: 'paragraph', anchorId: block.anchorId, para: block });
    } else {
      topLevelOrder.push({ kind: 'table', anchorId: block.tableId });
      for (const r of block.rows) {
        for (const c of r.cells) {
          for (const p of c.paragraphs) {
            modelParagraphMap.set(p.anchorId, p);
            if (p.dirty) dirtySet.add(p.anchorId);
          }
        }
      }
    }
  }

  const documentXml = await zip.file('word/document.xml')?.async('string');
  if (!documentXml) {
    return buildFreshDocxPackage(model);
  }

  const bodyPart = storyPartsByDocument.get(model)?.get(bodyPartName);
  const spans = indexDocumentBodySpans(documentXml, bodyPart?.dirty ? bodyPart.bodyAnchors : baseBlockAnchors);
  const baseTopAnchors = new Set(spans.map((s) => s.anchorId));

  // Identify newly inserted top-level paragraphs and deleted top-level paragraphs
  const insertedAfter = new Map<string, ParagraphBlock[]>();
  const insertedAtStart: ParagraphBlock[] = [];
  let lastExistingAnchor: string | null = null;
  for (const item of topLevelOrder) {
    if (baseTopAnchors.has(item.anchorId)) {
      lastExistingAnchor = item.anchorId;
    } else if (item.kind === 'paragraph' && item.para) {
      if (lastExistingAnchor) {
        const list = insertedAfter.get(lastExistingAnchor) ?? [];
        list.push(item.para);
        insertedAfter.set(lastExistingAnchor, list);
      } else {
        insertedAtStart.push(item.para);
      }
    }
  }

  const removedTopAnchors = new Set(
    spans
      .filter((s) => s.kind === 'paragraph' && !modelParagraphMap.has(s.anchorId))
      .map((s) => s.anchorId)
  );

  // If literally nothing changed, leave ALL ZIP parts byte-for-byte identical!
  const hasDocChanges =
    dirtySet.size > 0 ||
    insertedAfter.size > 0 ||
    insertedAtStart.length > 0 ||
    removedTopAnchors.size > 0 ||
    Boolean(model.commentsDirty);

  if (!hasDocChanges) {
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  let maxId = 0;
  for (const part of Object.values(zip.files)) {
    if (part.dir || !part.name.toLowerCase().endsWith('.xml')) continue;
    const xml = decodeXmlBytes(await part.async('uint8array'), false);
    for (const id of xml.matchAll(/\bw:id\s*=\s*["'](\d+)["']/g)) {
      maxId = Math.max(maxId, Number(id[1]));
    }
  }
  const revIdCounter = { value: maxId + 1 };
  const { commentsByAnchor, commentEntriesXml } = buildCommentsStructures(model.comments, revIdCounter);
  const needsPatch = (para: ParagraphBlock) =>
    dirtySet.has(para.anchorId) ||
    (model.commentsDirty && newCommentRanges(para, commentsByAnchor.get(para.anchorId) ?? []).length > 0);

  // Build exact character-range replacements in word/document.xml
  const replacements: Array<{ start: number; end: number; replacement: string }> = [];

  if (insertedAtStart.length > 0 && spans.length > 0) {
    const prefixXml = insertedAtStart
      .map((p) => renderParagraphToOoxml(p, commentsByAnchor, revIdCounter))
      .join('');
    replacements.push({ start: spans[0].start, end: spans[0].start, replacement: prefixXml });
  }

  for (const span of spans) {
    const trailingInserts = insertedAfter.get(span.anchorId) ?? [];
    const trailingXml = trailingInserts
      .map((p) => renderParagraphToOoxml(p, commentsByAnchor, revIdCounter))
      .join('');

    if (span.kind === 'paragraph') {
      if (removedTopAnchors.has(span.anchorId)) {
        replacements.push({ start: span.start, end: span.end, replacement: trailingXml });
      } else if (needsPatch(modelParagraphMap.get(span.anchorId)!)) {
        const para = modelParagraphMap.get(span.anchorId)!;
        const nextXml = renderParagraphToOoxml(para, commentsByAnchor, revIdCounter);
        replacements.push({
          start: span.start,
          end: span.end,
          replacement: nextXml + trailingXml,
        });
      } else if (trailingXml) {
        replacements.push({ start: span.end, end: span.end, replacement: trailingXml });
      }
    } else if (span.kind === 'table') {
      // Patch ONLY dirty cells inside the table, leaving all table borders/widths/untouched cells byte-for-byte intact!
      for (const cellSpan of span.rows.flat(2)) {
        const para = modelParagraphMap.get(cellSpan.anchorId);
        if (para && needsPatch(para)) {
          replacements.push({
            start: cellSpan.start,
            end: cellSpan.end,
            replacement: renderParagraphToOoxml(para, commentsByAnchor, revIdCounter),
          });
        }
      }
      if (trailingXml) {
        replacements.push({ start: span.end, end: span.end, replacement: trailingXml });
      }
    }
  }

  // Apply replacements from end to start so offsets remain exact
  replacements.sort((a, b) => b.start - a.start);
  let patchedDocXml = documentXml;
  for (const r of replacements) {
    patchedDocXml =
      patchedDocXml.slice(0, r.start) + r.replacement + patchedDocXml.slice(r.end);
  }

  // When comments were explicitly cleared (e.g. clean .final.docx export), strip leftover range markers
  if (model.commentsDirty && commentEntriesXml.length === 0) {
    patchedDocXml = patchedDocXml
      .replace(/<w:commentRangeStart\b[^>]*\/>/g, '')
      .replace(/<w:commentRangeEnd\b[^>]*\/>/g, '')
      .replace(/<w:r\b[^>]*>\s*<w:commentReference\b[^>]*\/>\s*<\/w:r>/g, '')
      .replace(/<w:commentReference\b[^>]*\/>/g, '');
  }

  zip.file('word/document.xml', repairParagraphContainers(patchedDocXml));

  // When exporting clean draft copy, turn off <w:trackRevisions/> (self-closing, expanded, or with attributes) in word/settings.xml
  if (model.mode === 'draft') {
    const settingsFile = zip.file('word/settings.xml');
    if (settingsFile) {
      const settingsXml = await settingsFile.async('string');
      const strippedSettings = stripTrackRevisionsXml(settingsXml);
      if (strippedSettings !== settingsXml) {
        zip.file('word/settings.xml', strippedSettings);
      }
    }
  }

  // Patch comments.xml ONLY if comments were modified or cleared
  if (model.commentsDirty) {
    if (commentEntriesXml.length > 0) {
      const oldXml = await zip.file('word/comments.xml')?.async('string');
      const root = oldXml && indexXmlElements(oldXml).find((element) => element.name === 'w:comments');
      const commentEntries = commentEntriesXml.join('');
      const newXml = oldXml && root
        ? oldXml.slice(0, root.openEnd).replace(/\/>$/, '>') + commentEntries + '</w:comments>' + oldXml.slice(root.end)
        : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${commentEntries}</w:comments>`;
      zip.file('word/comments.xml', newXml);

      // Ensure relationship and Content_Types override exist for comments.xml
      const relsFile = zip.file('word/_rels/document.xml.rels');
      if (relsFile) {
        const relsXml = await relsFile.async('string');
        if (!relsXml.includes('Target="comments.xml"')) {
          zip.file(
            'word/_rels/document.xml.rels',
            relsXml.replace(
              '</Relationships>',
              `  <Relationship Id="rIdLexComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>\n</Relationships>`
            )
          );
        }
      }
      const ctFile = zip.file('[Content_Types].xml');
      if (ctFile) {
        const ctXml = await ctFile.async('string');
        if (!ctXml.includes('/word/comments.xml')) {
          zip.file(
            '[Content_Types].xml',
            ctXml.replace(
              '</Types>',
              `  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>\n</Types>`
            )
          );
        }
      }
    } else {
      zip.remove('word/comments.xml');
      zip.remove('word/commentsExtended.xml');
      zip.remove('word/commentsIds.xml');
      zip.remove('word/commentsExtensible.xml');
    }
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

async function buildFreshDocxPackage(model: DocumentModel): Promise<Uint8Array> {
  const zip = new JSZip();
  const revIdCounter = { value: 1 };
  const { commentsByAnchor, commentEntriesXml } = buildCommentsStructures(model.comments, revIdCounter);

  const hasComments = commentEntriesXml.length > 0;
  const hasFootnotes = (model.metadata.footnotes?.length ?? 0) > 0;
  const hasEndnotes = (model.metadata.endnotes?.length ?? 0) > 0;
  const hasAutoNumbering = model.blocks.some(
    (b) => b.kind === 'paragraph' && b.hasAutoNumbering
  );

  const bodyXml = model.blocks
    .map((block) =>
      block.kind === 'paragraph'
        ? renderParagraphToOoxml(block, commentsByAnchor, revIdCounter)
        : renderTableToOoxml(block, commentsByAnchor, revIdCounter)
    )
    .join('');

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyXml}
    <w:sectPr w:rsidR="00A1B2C3">
      <w:headerReference w:type="default" r:id="rIdHeader1"/>
      <w:footerReference w:type="default" r:id="rIdFooter1"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:b/><w:sz w:val="30"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:b/><w:sz w:val="24"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph">
    <w:name w:val="List Paragraph"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:left="720"/></w:pPr>
  </w:style>
</w:styles>`;

  const settingsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  ${model.mode === 'review' ? '<w:trackRevisions/>' : ''}
  <w:defaultTabStop w:val="708"/>
  <w:rsids>
    <w:rsidRoot w:val="00A1B2C3"/>
    <w:rsid w:val="00A1B2C3"/>
    <w:rsid w:val="00D4E5F6"/>
  </w:rsids>
</w:settings>`;

  const headerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t xml:space="preserve">${escapeXml(model.metadata.headerText || model.metadata.title)}</w:t></w:r></w:p>
</w:hdr>`;

  const footerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t xml:space="preserve">${escapeXml(model.metadata.footerText || 'Poufne — projekt roboczy')}</w:t></w:r></w:p>
</w:ftr>`;

  const nowIso = new Date().toISOString();
  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${escapeXml(model.metadata.title || model.fileName)}</dc:title>
  <dc:creator>${escapeXml(model.metadata.creator || 'Kancelaria Prawna')}</dc:creator>
  <cp:lastModifiedBy>${escapeXml(model.metadata.lastModifiedBy || 'Asystent')}</cp:lastModifiedBy>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>
</cp:coreProperties>`;

  const appXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Microsoft Office Word</Application>
  <Company>${escapeXml(model.metadata.lastModifiedBy === 'Asystent' ? 'Asystent' : 'Kancelaria Prawna')}</Company>
</Properties>`;

  // Collect all unique authors for word/people.xml (matching real MS Word OOXML)
  const authors = new Set<string>();
  for (const b of model.blocks) {
    if (b.kind === 'paragraph') {
      for (const s of b.segments) if (s.author) authors.add(s.author);
    } else {
      for (const r of b.rows)
        for (const c of r.cells)
          for (const p of c.paragraphs)
            for (const s of p.segments) if (s.author) authors.add(s.author);
    }
  }
  for (const c of model.comments) {
    authors.add(c.author);
    for (const r of c.replies) authors.add(r.author);
  }
  const peopleXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  ${Array.from(authors)
    .map(
      (a) =>
        `<w15:person w15:author="${escapeXml(a)}"><w15:presenceInfo w15:providerId="None" w15:userId="${escapeXml(a)}"/></w15:person>`
    )
    .join('\n  ')}
</w15:people>`;

  const relsEntries = [
    `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    `<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`,
    `<Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>`,
    `<Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>`,
    `<Relationship Id="rIdPeople" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/>`,
  ];
  const contentTypeOverrides = [
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>`,
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>`,
    `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`,
    `<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
    `<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`,
    `<Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/>`,
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`,
    `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`,
  ];

  if (hasAutoNumbering) {
    relsEntries.push(
      `<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`
    );
    contentTypeOverrides.push(
      `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>`
    );
    zip.file(
      'word/numbering.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="§ %1."/><w:lvlJc w:val="left"/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/><w:lvlJc w:val="left"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`
    );
  }

  if (hasComments) {
    relsEntries.push(
      `<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>`
    );
    contentTypeOverrides.push(
      `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>`
    );
    zip.file(
      'word/comments.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${commentEntriesXml.join('')}</w:comments>`
    );
  }

  if (hasFootnotes) {
    relsEntries.push(
      `<Relationship Id="rIdFootnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>`
    );
    contentTypeOverrides.push(
      `<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`
    );
    const fnXml = (model.metadata.footnotes ?? [])
      .map(
        (f, i) =>
          `<w:footnote w:id="${i + 1}"><w:p><w:ins w:id="${revIdCounter.value++}" w:author="${escapeXml(f.author)}" w:date="${nowIso}"><w:r><w:t>${escapeXml(f.text)}</w:t></w:r></w:ins></w:p></w:footnote>`
      )
      .join('');
    zip.file(
      'word/footnotes.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${fnXml}</w:footnotes>`
    );
  }

  if (hasEndnotes) {
    relsEntries.push(
      `<Relationship Id="rIdEndnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>`
    );
    contentTypeOverrides.push(
      `<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>`
    );
    const enXml = (model.metadata.endnotes ?? [])
      .map(
        (e, i) =>
          `<w:endnote w:id="${i + 1}"><w:p><w:ins w:id="${revIdCounter.value++}" w:author="${escapeXml(e.author)}" w:date="${nowIso}"><w:r><w:t>${escapeXml(e.text)}</w:t></w:r></w:ins></w:p></w:endnote>`
      )
      .join('');
    zip.file(
      'word/endnotes.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${enXml}</w:endnotes>`
    );
  }

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${contentTypeOverrides.join('\n  ')}
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`
  );

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${relsEntries.join('\n  ')}
</Relationships>`
  );

  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', stylesXml);
  zip.file('word/settings.xml', settingsXml);
  zip.file('word/header1.xml', headerXml);
  zip.file('word/footer1.xml', footerXml);
  zip.file('word/people.xml', peopleXml);
  zip.file('docProps/core.xml', coreXml);
  zip.file('docProps/app.xml', appXml);

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/**
 * Assistant identities that would stop a client export (the model's cached package parts
 * fed to the byte-level rules of the export layer).
 */
export function getClientExportBlockerLists(model: DocumentModel, lawyerAuthor?: string): { redline: string[]; clean: string[] } {
  return clientExportBlockerListsFromParts({
    story: storyPartsByDocument.get(model) ?? [],
    passive: passiveWordParts.get(model) ?? [],
    package: packageExportParts.get(model) ?? [],
  }, lawyerAuthor);
}

export function getClientExportBlockers(model: DocumentModel, lawyerAuthor?: string): string[] {
  return getClientExportBlockerLists(model, lawyerAuthor).redline;
}

/**
 * Old-engine export: serialise the working copy, then hand the bytes to the export layer.
 */
export async function exportDocxForClient(
  model: DocumentModel,
  options: ExportBytesOptions & {
    baseZipBytes?: Uint8Array | Buffer | ArrayBuffer;
    baseBlockAnchors?: readonly string[];
  }
): Promise<ExportBytesResult> {
  const safeAuthor = options.lawyerAuthor.trim() || 'Radca Prawny';
  if (isAssistantName(safeAuthor)) throw new Error(assistantExportNameMessage);
  const serialized = await serializeModelToDocxBuffer(model, options.baseZipBytes, options.baseBlockAnchors);
  return exportBytesForClient(serialized, options);
}
