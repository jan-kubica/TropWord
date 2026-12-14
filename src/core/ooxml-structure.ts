import { SaxesParser } from 'saxes';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';
import { unescapeXml } from './xml-text';
import {
  authorlessRevisionMessage,
  conflictingRevisionAuthorMessage,
  displayRevisionAuthor,
  isAuthorlessProtectedElement,
  nestedRevisionBlockMessage,
  propertyRevisionName,
  readRevisionAuthor,
  readRevisionAuthorship,
  revisionAuthorBlockMessage,
  revisionAuthorIssue,
  segmentRevisionAuthorIssue,
} from './revision-authors';
import type { ApplyResult, DocumentModel, TrackedChangeSummary } from './types';

/**
 * Structure helpers shared by the OOXML library (docx-model.ts) and the export layer: the index of story
 * revisions (headers, footers, notes, numbering, content-control ranges), the plain-Polish
 * messages that describe them, and the small XML edit helpers. Nothing here parses the body
 * into a DocumentModel, so the export layer can use it on bytes from any engine.
 */

export function getAttr(tag: string, attrName: string): string | undefined {
  const rx = new RegExp(`(?:^|\\s)${attrName}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const m = tag.match(rx);
  return m ? unescapeXml(m[1] ?? m[2]) : undefined;
}

export function escapeRegex(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export const bodyPartName = 'word/document.xml';
export const storyPartName = /^word\/(header[^/]*|footer[^/]*|footnotes|endnotes)\.xml$/i;
export const storyRevisionName = /^w:(?:ins|del|moveFrom|moveTo)$/;
export const moveMarkerName = /^w:(moveFrom|moveTo)Range(Start|End)$/;
export const customXmlRangeName = /^w:customXml(Ins|Del|MoveFrom|MoveTo)Range(Start|End)$/;
export const unsupportedStoryChange = 'TropWord nie może rozstrzygnąć tej zmiany.';

export function contentControlKindLabel(rangeKind: string): string {
  if (rangeKind === 'Del') return 'usunięta kontrolka treści';
  if (rangeKind === 'Ins') return 'wstawiona kontrolka treści';
  return 'przeniesiona kontrolka treści';
}

export function contentControlBlockMessage(location: string, rangeKind: string): string {
  return `Zmiana w miejscu ${location} (${contentControlKindLabel(rangeKind)}) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.`;
}

export function insertedControlRejectMessage(location: string): string {
  return `TropWord nie odrzuca wstawionej kontrolki treści w miejscu ${location} — otwórz plik w Wordzie, odrzuć tę zmianę i wczytaj plik ponownie.`;
}

export interface StoryPart {
  xml: string;
  dirty: boolean;
  bodyAnchors?: string[];
}

export interface StoryRevision {
  span: XmlElementSpan;
  location: string;
  id?: string;
  author: string;
  date: string;
  canResolve: boolean;
  /** Empty w:ins/w:del stored in paragraph properties. It marks the paragraph break, not a text run. */
  paragraphMark?: boolean;
  paragraph?: XmlElementSpan;
  paragraphParent?: XmlElementSpan;
  /** The nearest enclosing property change, which the clean export deletes with everything inside. */
  container?: string;
  protectedAncestor?: string;
  /** The revision itself has no recorded author, which is not the same as an author called Nieznany. */
  authorMissing?: boolean;
}

export interface StoryChange {
  part: StoryPart;
  summary: TrackedChangeSummary;
  revisions: StoryRevision[];
  markers: XmlElementSpan[];
  customXmlRange?: { insertedControl?: XmlElementSpan };
}

export interface RangeMarker {
  span: XmlElementSpan;
  location: string;
  scope: number;
}

export const storyPartsByDocument = new WeakMap<DocumentModel, Map<string, StoryPart>>();

export function indexStoryChanges(file: string, part: StoryPart, lawyerAuthor?: string): StoryChange[] {
  const { xml } = part;
  const isBody = file === bodyPartName;
  const stem = file.match(storyPartName)?.[1] ?? '';
  const kind = stem.toLowerCase();
  const number = stem.match(/\d+$/)?.[0];
  const initialLocation = kind.startsWith('header') ? (number ? `Nagłówek ${number}` : file)
    : kind.startsWith('footer') ? (number ? `Stopka ${number}` : file)
    : isBody ? 'Treść główna' : file;
  const bodySpans = isBody ? indexDocumentBodySpans(xml, part.bodyAnchors) : [];
  const bodyParagraphs = bodySpans.flatMap((span) => span.kind === 'paragraph' ? [span] : span.rows.flat(2));
  const bodyAnchorsByStart = new Map(bodyParagraphs.map(({ start, anchorId }) => [start, anchorId]));
  const revisions: StoryRevision[] = [];
  const moveStarts: XmlElementSpan[] = [];
  const moveEnds: XmlElementSpan[] = [];
  const customRanges = new Map<string, RangeMarker[]>();
  const parents = new Map<XmlElementSpan, XmlElementSpan | undefined>();
  const openTag = (span: XmlElementSpan) => xml.slice(span.start, span.openEnd);
  const attr = (span: XmlElementSpan, key: string) => getAttr(openTag(span), key);
  const authorOf = (span: XmlElementSpan) => readRevisionAuthor(openTag(span));
  const ownAuthors = new Set(['Asystent', ...(lawyerAuthor ? [lawyerAuthor] : [])]);

  function visit(
    span: XmlElementSpan,
    location: string,
    parent?: XmlElementSpan,
    scope = span.start,
    inOpaqueInline = false
  ): boolean {
    const { name, children } = span;
    parents.set(span, parent);
    location = bodyAnchorsByStart.get(span.start) ?? location;
    if (name === 'w:txbxContent') scope = span.start;
    if (name === 'w:footnote' || name === 'w:endnote') {
      scope = span.start;
      const id = attr(span, 'w:id');
      if (id !== undefined) location = `${name === 'w:footnote' ? 'Przypis' : 'Przypis końcowy'} ${id}`;
    }
    const marker = name.match(moveMarkerName);
    if (marker) (marker[2] === 'Start' ? moveStarts : moveEnds).push(span);

    const customRange = name.match(customXmlRangeName);
    if (customRange) {
      const id = attr(span, 'w:id') ?? `offset:${span.start}`;
      const key = `${customRange[1]}:${id}`;
      const range = customRanges.get(key) ?? [];
      range.push({ span, location, scope });
      customRanges.set(key, range);
    }

    const insideProtectedInline = inOpaqueInline ||
      (location !== initialLocation && /^w:(?:sdt|fldSimple|hyperlink)$/.test(name));
    const nested = children.map((child) => visit(child, location, span, scope, insideProtectedInline)).some(Boolean);
    const isRevision = storyRevisionName.test(name);
    const properties = parent?.name === 'w:rPr' ? parents.get(parent) : undefined;
    const markedParagraph = properties?.name === 'w:pPr' ? parents.get(properties) : undefined;
    const paragraphMark = (name === 'w:ins' || name === 'w:del') && children.length === 0 &&
      markedParagraph?.name === 'w:p';
    if (isRevision && (!isBody || inOpaqueInline || /^w:move/.test(name) || paragraphMark)) {
      const directParagraph = !isBody || bodyParagraphs.some((item) => item.start === markedParagraph?.start);
      let container: StoryRevision['container'];
      let protectedAncestor: StoryRevision['protectedAncestor'];
      for (let up = parent; up; up = parents.get(up)) {
        const open = openTag(up);
        container = describePropertyChangeContainer(up.name, open);
        if (container) break;
        if (!isBody && !protectedAncestor && storyRevisionName.test(up.name) &&
            protectsForeignSubtree(up.name, open, 'Asystent', ownAuthors)) {
          protectedAncestor = `${storyRevisionLabel(up.name)} ${describeRevisionOwner(open)}`;
        }
      }
      revisions.push({
        span, location, container, protectedAncestor,
        authorMissing: !authorOf(span)?.trim(),
        id: attr(span, 'w:id'),
        author: displayRevisionAuthor(authorOf(span)),
        date: attr(span, 'w:date') || '',
        // Property markers have structural semantics. An empty paragraph-mark
        // revision is the exception: it only records that the break was inserted
        // or deleted. Resolving a wrapper also must not silently discard open
        // revisions nested within it.
        canResolve: !container && !protectedAncestor && (paragraphMark
          ? directParagraph
          : !nested && Boolean(parent && !/(?:Pr|PrEx)$/.test(parent.name) && !propertyRevisionName.test(parent.name)) &&
            !children.some((child) => /^(?:w:p|w:tbl|w:tr|w:tc)$/.test(child.name))),
        paragraphMark,
        paragraph: paragraphMark ? markedParagraph : undefined,
        paragraphParent: paragraphMark ? parents.get(markedParagraph!) : undefined,
      });
    }
    return isRevision || nested || Boolean(marker || customRange) || propertyRevisionName.test(name);
  }
  indexXmlElements(xml).forEach((root) => visit(root, initialLocation));

  const moveGroups = new Map<string, Array<{ revision: StoryRevision; start: XmlElementSpan; end: XmlElementSpan }>>();
  for (const start of moveStarts) {
    const prefix = start.name.replace(/RangeStart$/, '');
    const id = attr(start, 'w:id');
    const name = attr(start, 'w:name');
    if (!name || id === undefined) continue;
    const ends = moveEnds.filter((end) => end.name === `${prefix}RangeEnd` && attr(end, 'w:id') === id);
    if (ends.length !== 1) continue;
    const [end] = ends;
    const members = revisions.filter(({ span }) => span.name === prefix && span.start >= start.end && span.end <= end.start);
    if (members.length !== 1) continue;
    const [{ span }] = members;
    if (xml.slice(start.end, span.start).trim() || xml.slice(span.end, end.start).trim()) continue;
    const group = moveGroups.get(name) ?? [];
    group.push({ revision: members[0], start, end });
    moveGroups.set(name, group);
  }

  const used = new Set<StoryRevision>();
  const pairedMoves = new Map<StoryRevision, { destination: StoryRevision; markers: XmlElementSpan[] }>();
  for (const group of moveGroups.values()) {
    if (group.length !== 2) continue;
    const source = group.find(({ revision }) => revision.span.name === 'w:moveFrom');
    const destination = group.find(({ revision }) => revision.span.name === 'w:moveTo');
    if (!source || !destination || source.revision.author !== destination.revision.author) continue;
    if ([source, destination].some(({ revision, start }) => authorOf(start) !== revision.author)) continue;
    if (pairedMoves.has(source.revision) || used.has(destination.revision)) continue;
    if (source.end.end > destination.start.start && destination.end.end > source.start.start) continue;
    pairedMoves.set(source.revision, { destination: destination.revision, markers: [source.start, source.end, destination.start, destination.end] });
    used.add(destination.revision);
  }

  const revisionKey = ({ id, span }: StoryRevision) => `${span.name}:${id ?? ''}`;
  const keyCounts = new Map<string, number>();
  for (const revision of revisions) {
    const key = revisionKey(revision);
    keyCounts.set(key, (keyCounts.get(key) ?? 0) + 1);
  }
  const hasUniqueId = (revision: StoryRevision) => revision.id !== undefined && keyCounts.get(revisionKey(revision)) === 1;
  // Ids that cannot rest on w:id use the element's content, never its byte offset, so
  // they survive an unrelated edit; identical elements are told apart by their order.
  const occurrences = new Map<string, number>();
  const changes: StoryChange[] = [];
  for (const revision of revisions) {
    if (used.has(revision)) continue;
    const move = pairedMoves.get(revision);
    const members = move ? [revision, move.destination] : [revision];
    const canResolve = revision.paragraphMark
      ? revision.canResolve && hasUniqueId(revision)
      : !isBody && members.every((member) => member.canResolve && hasUniqueId(member)) &&
        (Boolean(move) || !revision.span.name.startsWith('w:move'));
    const locations = [...new Set(members.map(({ location }) => location))];
    const uniqueKey = hasUniqueId(revision)
      ? revisionKey(revision)
      : revisionOccurrenceId(`${revisionKey(revision)}:${revisionFingerprint(xml.slice(revision.span.start, revision.span.end))}`, occurrences);
    const authorshipIssues = members.map(({ span }) => revisionAuthorIssue(openTag(span)));
    const conflicting = authorshipIssues.includes('conflicting') ||
      move?.markers.some((marker) => readRevisionAuthorship(openTag(marker)).conflicting);
    const authorshipIssue = conflicting ? 'conflicting' : authorshipIssues.find(Boolean);
    const summary: TrackedChangeSummary = {
      changeId: `part:${file}:${uniqueKey}`,
      anchorId: isBody && locations[0] !== initialLocation ? locations[0] : '',
      partName: file,
      locationLabel: locations.join(' / '),
      author: revision.author,
      date: revision.date,
      kind: move || revision.span.name === 'w:ins' || revision.span.name === 'w:moveTo' ? 'edit' : 'delete',
      oldText: '',
      newText: '',
      reason: '',
      legalBasis: [],
      needsVerification: false,
      detectedCitations: [],
      verifications: [],
      resolutionMessage: revisionAuthorBlockMessage(authorshipIssue, locations.join(' / ')) ??
        (canResolve ? undefined : members.map((member) => nestedStoryChangeMessage(member, member.location)).find(Boolean) ?? unsupportedStoryChange),
    };
    // The clean export deletes the enclosing property change with everything inside, so only
    // the author of the nested revision can stop it; that is judged from the author alone.
    // An unpaired move is the exception: cleanDocxParts refuses it wherever it sits (see
    // unpairedMoveStarts), so it must never enable a button that is guaranteed to fail.
    const unpairedMove = !move && /^w:move(?:From|To)$/.test(revision.span.name);
    if (!move && !unpairedMove && revision.container && !authorshipIssue) summary.canAcceptOnCleanExport = true;
    for (const { span } of members) {
      const content = xml.slice(span.openEnd, span.closeStart);
      if (span.name === 'w:del' || span.name === 'w:moveFrom') {
        summary.oldText = extractTextFromXmlFragment(content, 'w:delText') || extractTextFromXmlFragment(content, 'w:t');
      } else {
        summary.newText = extractTextFromXmlFragment(content, 'w:t');
      }
    }
    changes.push({ part, summary, revisions: members, markers: move?.markers ?? [] });
  }
  function contentEdge(control: XmlElementSpan, marker: XmlElementSpan, edge: 'start' | 'end'): boolean {
    const content = control.children.find((child) => child.name === 'w:sdtContent');
    if (!content || marker.start < content.openEnd || marker.end > content.closeStart) return false;
    const region = edge === 'start' ? xml.slice(content.openEnd, marker.start) : xml.slice(marker.end, content.closeStart);
    return /^\s*$/.test(region);
  }

  function closingWrappersOnly(from: number, to: number): boolean {
    return /^(?:\s|<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<\/[\w:.-]+>)*$/.test(xml.slice(from, to));
  }

  function wordBracket(control: XmlElementSpan, start: XmlElementSpan, end: XmlElementSpan): boolean {
    const parent = parents.get(control);
    const index = parent?.children.indexOf(control) ?? -1;
    if (!parent || index < 0) return false;
    const before = parent.children[index - 1];
    const after = parent.children[index + 1];
    const kind = start.name.match(customXmlRangeName)?.[1];
    const author = authorOf(start);
    const scopeOf = (span: XmlElementSpan) => {
      for (const members of customRanges.values()) {
        const marker = members.find((member) => member.span === span);
        if (marker) return marker.scope;
      }
      return undefined;
    };
    const scope = scopeOf(start);
    if (!kind || scope === undefined || scopeOf(end) !== scope || start.start > end.start) return false;
    const brackets: Array<{ start: XmlElementSpan; end: XmlElementSpan }> = [];
    for (const members of customRanges.values()) {
      if (members.length !== 2) continue;
      const rangeStart = members.find((member) => member.span.name.endsWith('RangeStart'));
      const rangeEnd = members.find((member) => member.span.name.endsWith('RangeEnd'));
      if (!rangeStart || !rangeEnd || rangeStart.span.start > rangeEnd.span.start) continue;
      if (rangeStart.scope !== scope || rangeEnd.scope !== scope) continue;
      if (rangeStart.span.name.match(customXmlRangeName)?.[1] !== kind) continue;
      if (authorOf(rangeStart.span) !== author) continue;
      brackets.push({ start: rangeStart.span, end: rangeEnd.span });
    }
    if (before === start && contentEdge(control, end, 'start')) {
      return brackets.some((range) => range.start !== start && contentEdge(control, range.start, 'end') && after === range.end);
    }
    if (after === end && contentEdge(control, start, 'end')) {
      return brackets.some((range) => range.end !== end && contentEdge(control, range.end, 'start') && before === range.start);
    }
    return false;
  }

  function findInsertedControl(start: XmlElementSpan, end: XmlElementSpan): { control?: XmlElementSpan; partial: boolean } {
    const parent = parents.get(start);
    const endParent = parents.get(end);
    const startIndex = parent?.children.indexOf(start) ?? -1;
    const endIndex = endParent?.children.indexOf(end) ?? -1;
    const next = parent?.children[startIndex + 1];
    const previous = endParent?.children[endIndex - 1];
    if (parent === endParent && next?.name === 'w:sdt' && next === previous) return { control: next, partial: false };

    function nearestControl(marker: XmlElementSpan) {
      let ancestor = parents.get(marker);
      while (ancestor && ancestor.name !== 'w:sdt') ancestor = parents.get(ancestor);
      return ancestor;
    }
    const startControl = nearestControl(start);
    const endControl = nearestControl(end);
    const openedOutside = endControl && endControl === next ? endControl : undefined;
    const closedOutside = startControl && startControl === previous ? startControl : undefined;
    const candidate = openedOutside ?? closedOutside;
    if (!candidate) return { partial: false };
    const flush = openedOutside
      ? closingWrappersOnly(end.end, candidate.end) || wordBracket(candidate, start, end)
      : contentEdge(candidate, start, 'start') || wordBracket(candidate, start, end);
    return flush ? { control: candidate, partial: false } : { partial: true };
  }

  for (const members of customRanges.values()) {
    const [first, second] = members;
    const start = first.span;
    const end = second?.span;
    const id = attr(start, 'w:id');
    const [, rangeKind, boundary] = start.name.match(customXmlRangeName)!;
    const paired = members.length === 2 && id !== undefined && boundary === 'Start' &&
      second.scope === first.scope && end?.name === `w:customXml${rangeKind}RangeEnd`;
    const listedMarkers = paired ? [first] : members;
    for (const { span, location: markerLocation } of listedMarkers) {
      const ownMarkers = paired ? [start, end!] : [span];
      const found = paired ? findInsertedControl(start, end!) : undefined;
      const insertedControl = found?.control;
      const partial = Boolean(found?.partial);
      const exactInsertion = paired && rangeKind === 'Ins' && Boolean(insertedControl) && !partial;
      const affectedParagraph = insertedControl && bodyParagraphs.find(({ start, end }) =>
        start < insertedControl.end && insertedControl.start < end);
      const location = affectedParagraph?.anchorId ?? markerLocation;
      const conflicting = ownMarkers.some((marker) => readRevisionAuthorship(openTag(marker)).conflicting);
      const authorshipIssue = conflicting ? 'conflicting' : (exactInsertion ? revisionAuthorIssue(openTag(span)) : undefined);
      const resolutionMessage = revisionAuthorBlockMessage(authorshipIssue, location) ??
        (exactInsertion ? undefined : contentControlBlockMessage(location, rangeKind));
      changes.push({
        part,
        summary: {
          changeId: paired
            ? `part:${file}:${span.name}:${id ?? ''}`
            : `part:${file}:${revisionOccurrenceId(`${span.name}:${id ?? ''}:${revisionFingerprint(xml.slice(span.start, span.end))}`, occurrences)}`,
          anchorId: isBody && location !== initialLocation ? location : '',
          partName: file,
          locationLabel: location,
          author: displayRevisionAuthor(authorOf(span)),
          date: attr(span, 'w:date') || '',
          kind: rangeKind === 'Del' || rangeKind === 'MoveFrom' ? 'delete' : 'edit',
          oldText: rangeKind === 'Del' || rangeKind === 'MoveFrom'
            ? (insertedControl ? extractTextFromXmlFragment(xml.slice(insertedControl.start, insertedControl.end), 'w:t') : '')
            : '',
          newText: rangeKind === 'Del' || rangeKind === 'MoveFrom'
            ? ''
            : (insertedControl ? extractTextFromXmlFragment(xml.slice(insertedControl.start, insertedControl.end), 'w:t') : ''),
          reason: '',
          legalBasis: [],
          needsVerification: false,
          detectedCitations: [],
          verifications: [],
          resolutionMessage,
          unsupportedActions: exactInsertion && !authorshipIssue ? ['reject'] : undefined,
        },
        revisions: [],
        markers: ownMarkers,
        customXmlRange: { insertedControl },
      });
    }
  }
  changes.push(...collectStructureChanges(file, part, initialLocation, bodyParagraphs, occurrences));
  return changes;
}

export const structureChangeLabel: Record<string, { label: string; always: boolean }> = {
  'w:cellIns': { label: 'wstawienie komórki tabeli', always: true },
  'w:cellDel': { label: 'usunięcie komórki tabeli', always: true },
  'w:cellMerge': { label: 'scalenie komórek tabeli', always: true },
  'w:numberingChange': { label: 'zmiana numeracji', always: true },
  'w:tblPrChange': { label: 'zmiana właściwości tabeli', always: false },
  'w:tblPrExChange': { label: 'zmiana wyjątków właściwości tabeli', always: false },
  'w:trPrChange': { label: 'zmiana właściwości wiersza tabeli', always: false },
  'w:tcPrChange': { label: 'zmiana właściwości komórki tabeli', always: false },
  'w:tblGridChange': { label: 'zmiana siatki tabeli', always: false },
};

export function structureBlockMessage(location: string, label: string): string {
  return `Zmiana w miejscu ${location} (${label}) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.`;
}

export function collectStructureChanges(
  file: string,
  part: StoryPart,
  fallbackLocation: string,
  paragraphs: ReadonlyArray<{ start: number; end: number; anchorId: string }>,
  occurrences = new Map<string, number>(),
): StoryChange[] {
  const { xml } = part;
  const found: StoryChange[] = [];
  const visit = (span: XmlElementSpan) => {
    const spec = structureChangeLabel[span.name];
    if (spec) {
      const open = xml.slice(span.start, span.openEnd);
      const author = readRevisionAuthor(open);
      if (spec.always || author !== 'Asystent') {
        const place = paragraphs.find((item) => span.start >= item.start && span.end <= item.end);
        const location = place?.anchorId ?? fallbackLocation;
        const id = getAttr(open, 'w:id') ?? 'missing';
        found.push({
          part,
          summary: {
            changeId: `part:${file}:${revisionOccurrenceId(`${span.name}:${id}:${revisionFingerprint(xml.slice(span.start, span.end))}`, occurrences)}`,
            anchorId: place?.anchorId ?? '',
            partName: file,
            locationLabel: location,
            author: displayRevisionAuthor(author),
            date: getAttr(open, 'w:date') || '',
            kind: span.name === 'w:cellDel' ? 'delete' : 'edit',
            oldText: '',
            newText: '',
            reason: '',
            legalBasis: [],
            needsVerification: false,
            detectedCitations: [],
            verifications: [],
            resolutionMessage: readRevisionAuthorship(open).conflicting
              ? conflictingRevisionAuthorMessage(location)
              : structureBlockMessage(location, spec.label),
            canAcceptOnCleanExport: !spec.always && !revisionAuthorIssue(open),
          },
          revisions: [],
          markers: [],
        });
      }
    }
    span.children.forEach(visit);
  };
  indexXmlElements(xml).forEach(visit);
  return found;
}

export function revisionFingerprint(xml: string): string {
  // FNV-1a over the original UTF-16 code units, independent of the element's offset.
  let hash = 0xcbf29ce484222325n;
  for (let index = 0; index < xml.length; index += 1) {
    hash = BigInt.asUintN(64, (hash ^ BigInt(xml.charCodeAt(index))) * 0x100000001b3n);
  }
  return hash.toString(36);
}

export function revisionOccurrenceId(baseId: string, occurrences: Map<string, number>): string {
  const occurrence = (occurrences.get(baseId) ?? 0) + 1;
  occurrences.set(baseId, occurrence);
  return occurrence === 1 ? baseId : `${baseId}:duplicate:${occurrence}`;
}

export function nestedRevisionSummaries(
  xml: string,
  anchorId: string,
  locationLabel: string,
  occurrences: Map<string, number>,
): TrackedChangeSummary[] {
  const revision = /^(?:w:ins|w:del|w:moveFrom|w:moveTo|w:tblGridChange|w:cellIns|w:cellDel|w:cellMerge|w:numberingChange)$/;
  const summaries: TrackedChangeSummary[] = [];
  const visit = (element: XmlElementSpan, owner: string) => {
    if (revision.test(element.name) || propertyRevisionName.test(element.name)) {
      const open = xml.slice(element.start, element.openEnd);
      const id = getAttr(open, 'w:id') ?? 'missing';
      const fingerprint = revisionFingerprint(`${owner}\0${xml.slice(element.start, element.end)}`);
      const inner = xml.slice(element.openEnd, element.closeStart);
      const author = displayRevisionAuthor(readRevisionAuthor(open));
      const authorshipIssue = revisionAuthorIssue(open);
      summaries.push({
        changeId: revisionOccurrenceId(`nested:${anchorId}:${element.name}:${id}:${fingerprint}`, occurrences),
        anchorId,
        partName: bodyPartName,
        locationLabel,
        author,
        date: getAttr(open, 'w:date') || '',
        kind: element.name === 'w:del' || element.name === 'w:moveFrom' ? 'delete' : 'edit',
        oldText: element.name === 'w:del' || element.name === 'w:moveFrom' ? extractTextFromXmlFragment(inner, 'w:delText') : '',
        newText: element.name === 'w:ins' || element.name === 'w:moveTo' ? extractTextFromXmlFragment(inner, 'w:t') || extractTextFromXmlFragment(inner, 'w:delText') : '',
        reason: '',
        legalBasis: [],
        needsVerification: false,
        detectedCitations: [],
        verifications: [],
        resolutionMessage: revisionAuthorBlockMessage(authorshipIssue, locationLabel) ?? nestedRevisionBlockMessage(locationLabel),
        canAcceptOnCleanExport: !authorshipIssue && (cleanUnwrap.has(element.name) || cleanDelete.has(element.name)),
      });
    }
    element.children.forEach((child) => visit(child, owner));
  };
  for (const root of indexXmlElements(xml)) {
    const owner = xml.slice(root.start, root.openEnd);
    root.children.forEach((child) => visit(child, owner));
  }
  return summaries;
}

export interface ForeignChangeKey {
  part: string;
  name: string;
  revisionId: string;
  author: string;
}

/** Element identities removed or rewritten per change id, computed in one scan of paragraphs and story parts. */
export function foreignChangeKeysByChange(
  model: DocumentModel,
  changeIds: readonly string[],
): Map<string, ForeignChangeKey[]> {
  const byChange = new Map<string, ForeignChangeKey[]>();
  for (const id of changeIds) {
    if (!byChange.has(id)) byChange.set(id, []);
  }
  const paragraphs = model.blocks.flatMap((block) =>
    block.kind === 'paragraph' ? [block] : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)));
  for (const paragraph of paragraphs) {
    for (const segment of paragraph.segments) {
      const changeId = segment.changeId || segment.id;
      if (!changeId || !byChange.has(changeId) || !segment.ooxmlId || !segment.author) continue;
      if (segmentRevisionAuthorIssue(segment)) continue;
      const name = segment.moveRevision
        ? (segment.type === 'del' ? 'w:moveFrom' : 'w:moveTo')
        : (segment.type === 'del' ? 'w:del' : 'w:ins');
      byChange.get(changeId)!.push({ part: bodyPartName, name, revisionId: segment.ooxmlId, author: segment.author });
    }
  }
  // R5b: every change getStoryChanges lists is named `part:<file>:…` (indexStoryChanges, collectStructureChanges);
  // without such an id among the wanted ones the scan of every story part cannot add a key, so it is skipped.
  const storyChanges = changeIds.some((id) => id.startsWith('part:')) ? getStoryChanges(model) : [];
  for (const change of storyChanges) {
    const bucket = byChange.get(change.summary.changeId);
    if (!bucket || !change.summary.partName) continue;
    const { xml } = change.part;
    const part = change.summary.partName;
    for (const revision of change.revisions) {
      const open = xml.slice(revision.span.start, revision.span.openEnd);
      const revisionId = getAttr(open, 'w:id');
      const authored = readRevisionAuthor(open);
      if (revisionId && authored) bucket.push({ part, name: revision.span.name, revisionId, author: authored });
    }
    for (const marker of change.markers) {
      const open = xml.slice(marker.start, marker.openEnd);
      const revisionId = getAttr(open, 'w:id');
      const author = readRevisionAuthor(open);
      if (revisionId && author) bucket.push({ part, name: marker.name, revisionId, author });
    }
  }
  return byChange;
}

/** Element identities removed or rewritten when these change ids are resolved. */
export function foreignChangeKeys(model: DocumentModel, changeIds: readonly string[]): ForeignChangeKey[] {
  const wanted = new Set(changeIds);
  const keys: ForeignChangeKey[] = [];
  const paragraphs = model.blocks.flatMap((block) =>
    block.kind === 'paragraph' ? [block] : block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs)));
  for (const paragraph of paragraphs) {
    for (const segment of paragraph.segments) {
      const changeId = segment.changeId || segment.id;
      if (!changeId || !wanted.has(changeId) || !segment.ooxmlId || !segment.author) continue;
      if (segmentRevisionAuthorIssue(segment)) continue;
      const name = segment.moveRevision
        ? (segment.type === 'del' ? 'w:moveFrom' : 'w:moveTo')
        : (segment.type === 'del' ? 'w:del' : 'w:ins');
      keys.push({ part: bodyPartName, name, revisionId: segment.ooxmlId, author: segment.author });
    }
  }
  // R5b: every change getStoryChanges lists is named `part:<file>:…` (indexStoryChanges, collectStructureChanges);
  // without such an id among the wanted ones the scan of every story part cannot add a key, so it is skipped.
  const storyChanges = changeIds.some((id) => id.startsWith('part:')) ? getStoryChanges(model) : [];
  for (const change of storyChanges) {
    if (!wanted.has(change.summary.changeId) || !change.summary.partName) continue;
    const { xml } = change.part;
    const part = change.summary.partName;
    for (const revision of change.revisions) {
      const open = xml.slice(revision.span.start, revision.span.openEnd);
      const revisionId = getAttr(open, 'w:id');
      const authored = readRevisionAuthor(open);
      if (revisionId && authored) keys.push({ part, name: revision.span.name, revisionId, author: authored });
    }
    for (const marker of change.markers) {
      const open = xml.slice(marker.start, marker.openEnd);
      const revisionId = getAttr(open, 'w:id');
      const author = readRevisionAuthor(open);
      if (revisionId && author) keys.push({ part, name: marker.name, revisionId, author });
    }
  }
  return keys;
}

export function getStoryChanges(model: DocumentModel, lawyerAuthor?: string): StoryChange[] {
  return [...(storyPartsByDocument.get(model) ?? [])].flatMap(([file, part]) =>
    /^word\/numbering\.xml$/i.test(file)
      ? collectStructureChanges(file, part, 'Numeracja', [])
      : indexStoryChanges(file, part, lawyerAuthor));
}

export function unpairedMoveStarts(file: string, xml: string): Set<number> {
  const starts = new Set<number>();
  if (!/<w:move(?:From|To)[\s/>]/.test(xml)) return starts;
  for (const { revisions } of indexStoryChanges(file, { xml, dirty: false })) {
    const [revision] = revisions;
    if (revisions.length === 1 && /^w:move(?:From|To)$/.test(revision.span.name)) starts.add(revision.span.start);
  }
  return starts;
}

export function unpairedMoveBlockMessage(file: string, location: string): string {
  return `Eksport czysty (.final.docx) jest zablokowany. Zmiana przeniesienia w miejscu ${location} (${file}) nie ma pary źródło–cel, którą TropWord potrafi dopasować. Rozstrzygnij zmianę w Wordzie i wczytaj plik ponownie.`;
}

export const upfrontParagraphPropertyLabel: Record<string, string> = {
  'w:rPrChange': 'zmiana formatu',
  'w:pPrChange': 'zmiana właściwości akapitu',
};

export const upfrontSectionPropertyLabel = { 'w:sectPrChange': 'zmiana właściwości sekcji' };
export const upfrontPropertyLabel = { ...upfrontParagraphPropertyLabel, ...upfrontSectionPropertyLabel };

export const upfrontCustomRangeLabel = Object.fromEntries(
  ['Ins', 'Del', 'MoveFrom', 'MoveTo'].flatMap((kind) =>
    ['Start', 'End'].map((boundary) => [`w:customXml${kind}Range${boundary}`, 'zmiana kontrolki treści'])),
);

export const upfrontPackageLabel: Record<string, string> = {
  ...upfrontPropertyLabel,
  ...upfrontCustomRangeLabel,
  'w:ins': 'wstawienie',
  'w:del': 'usunięcie',
  'w:moveFrom': 'przeniesienie',
  'w:moveTo': 'przeniesienie',
  'w:tblPrChange': 'zmiana właściwości tabeli',
  'w:tblPrExChange': 'zmiana wyjątków właściwości tabeli',
  'w:trPrChange': 'zmiana właściwości wiersza tabeli',
  'w:tcPrChange': 'zmiana właściwości komórki tabeli',
  'w:tblGridChange': 'zmiana siatki tabeli',
  'w:cellIns': 'wstawienie komórki tabeli',
  'w:cellDel': 'usunięcie komórki tabeli',
  'w:cellMerge': 'scalenie komórek tabeli',
  'w:numberingChange': 'zmiana numeracji',
};

export function upfrontRevisionMessage(location: string, label: string): string {
  return `Eksport czysty (.final.docx) jest zablokowany. Zmiana w miejscu ${location} (${label}) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.`;
}

export function packagePlace(file: string): string {
  if (/^word\/styles\.xml$/i.test(file)) return 'Style';
  if (/^word\/glossary\//i.test(file)) return 'Glosariusz';
  if (/^word\/numbering\.xml$/i.test(file)) return 'Numeracja';
  if (/^word\/settings\.xml$/i.test(file)) return 'Ustawienia';
  const header = file.match(/^word\/header(\d*)\.xml$/i);
  if (header) return header[1] ? `Nagłówek ${header[1]}` : 'nagłówek';
  const footer = file.match(/^word\/footer(\d*)\.xml$/i);
  if (footer) return footer[1] ? `Stopka ${footer[1]}` : 'stopka';
  if (/footnotes\.xml$/i.test(file)) return 'przypis';
  if (/endnotes\.xml$/i.test(file)) return 'przypis końcowy';
  return 'treść poza głównym tekstem';
}

export interface UpfrontRevisionOptions {
  occurrences?: Map<string, number>;
  paragraphAnchor?: (span: XmlElementSpan) => string | undefined;
  unresolvedRanges?: TrackedChangeSummary[];
  /** Listed only when nested inside a property change, which the clean export deletes with everything inside. */
  nestedInPropertyChange?: Record<string, string>;
  /** Skip paragraphs: their own property changes are listed from the paragraph model. */
  outsideParagraphs?: boolean;
}

// The property changes that the clean export deletes together with everything inside.
export const propertyChangeContainerLabel: Record<string, string> = {
  'w:rPrChange': 'zmiana formatowania',
  'w:pPrChange': 'zmiana formatowania',
  'w:sectPrChange': 'zmiana właściwości sekcji',
  'w:tblPrChange': 'zmiana właściwości tabeli',
  'w:tblPrExChange': 'zmiana wyjątków właściwości tabeli',
  'w:trPrChange': 'zmiana właściwości wiersza tabeli',
  'w:tcPrChange': 'zmiana właściwości komórki tabeli',
  'w:tblGridChange': 'zmiana siatki tabeli',
};

export function describePropertyChangeContainer(name: string, open: string): string | undefined {
  const label = propertyChangeContainerLabel[name] ?? (propertyRevisionName.test(name) ? 'zmiana formatowania' : undefined);
  return label && `${label} ${describeRevisionOwner(open)}`;
}

// Moves are already listed by the story-change index, so only insertions and deletions are added here.
export const nestedInPropertyChangeLabel: Record<string, string> = {
  'w:ins': 'wstawienie',
  'w:del': 'usunięcie',
};

export function describeRevisionOwner(open: string): string {
  const { author, conflicting } = readRevisionAuthorship(open);
  if (conflicting) return 'ze sprzecznymi wartościami w atrybutach autora';
  if (!author?.trim()) return 'bez zapisanego autora';
  return author === 'Asystent' ? 'Asystenta' : `autora ${author}`;
}

export function nestedInPropertyChangeMessage(
  location: string,
  label: string,
  container: string,
  inner: { author: string; missing: boolean },
): string {
  const who = inner.missing ? 'bez zapisanego autora' : `autora ${inner.author}`;
  const kept = inner.missing ? 'tej zmiany' : 'zmiany tego autora';
  return `Eksport czysty (.final.docx) jest zablokowany. W miejscu ${location} ${container} zawiera zmianę ${who} (${label}). Eksport czysty usuwa tę zmianę razem z jej wnętrzem, więc nie może zachować ${kept} — otwórz plik w Wordzie, przyjmij lub odrzuć ją i wczytaj plik ponownie.`;
}

export function storyRevisionLabel(name: string): string {
  return nestedInPropertyChangeLabel[name] ?? 'przeniesienie';
}

export function nestedStoryChangeMessage(revision: StoryRevision, location: string): string | undefined {
  if (revision.protectedAncestor) {
    return `W miejscu ${location} ${revision.protectedAncestor} zawiera zmianę autora ${revision.author} (${storyRevisionLabel(revision.span.name)}). TropWord nie może jej rozstrzygnąć bez zmiany zapisu, w którym się znajduje — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.`;
  }
  const label = nestedInPropertyChangeLabel[revision.span.name];
  if (!revision.container || !label || revision.author === 'Asystent') return undefined;
  return nestedInPropertyChangeMessage(location, label, revision.container, { author: revision.author, missing: Boolean(revision.authorMissing) });
}

export function collectUpfrontRevisions(
  file: string,
  xml: string,
  fallbackLocation: string,
  names: Record<string, string>,
  { occurrences = new Map(), paragraphAnchor, unresolvedRanges, nestedInPropertyChange, outsideParagraphs }: UpfrontRevisionOptions = {},
): TrackedChangeSummary[] {
  const found: TrackedChangeSummary[] = [];
  const rangeStarts = new Set<string>();
  const unpairedMoves = names['w:moveFrom'] ? unpairedMoveStarts(file, xml) : new Set<number>();
  const visit = (span: XmlElementSpan, container?: string) => {
    if (outsideParagraphs && span.name === 'w:p') return;
    const insidePropertyChange = container !== undefined;
    const nestedLabel = !names[span.name] && insidePropertyChange ? nestedInPropertyChange?.[span.name] : undefined;
    const label = names[span.name] ?? nestedLabel;
    if (label) {
      const open = xml.slice(span.start, span.openEnd);
      const recorded = readRevisionAuthor(open);
      const authorshipIssue = revisionAuthorIssue(open);
      const revisionId = getAttr(open, 'w:id');
      const range = span.name.match(customXmlRangeName);
      const rangeKey = range && revisionId !== undefined ? `${range[1]}:${revisionId}` : undefined;
      const pairedEnd = rangeKey !== undefined && range?.[2] === 'End' && rangeStarts.has(rangeKey);
      if (rangeKey !== undefined && range?.[2] === 'Start') rangeStarts.add(rangeKey);
      const unpairedMove = unpairedMoves.has(span.start);
      const canAcceptOnCleanExport = !authorshipIssue && !unpairedMove &&
        (cleanUnwrap.has(span.name) || cleanDelete.has(span.name));
      if ((!pairedEnd || authorshipIssue === 'conflicting') && (recorded !== 'Asystent' || !canAcceptOnCleanExport)) {
        const id = revisionId ?? 'missing';
        const anchorId = paragraphAnchor?.(span) ?? '';
        const fingerprint = revisionFingerprint(`${anchorId}\0${xml.slice(span.start, span.end)}`);
        const summary: TrackedChangeSummary = {
          changeId: revisionOccurrenceId(`pkg:${file}:${span.name}:${id}:${fingerprint}`, occurrences),
          anchorId,
          partName: file,
          locationLabel: fallbackLocation,
          author: displayRevisionAuthor(recorded),
          date: getAttr(open, 'w:date') || '',
          kind: span.name === 'w:del' || span.name === 'w:moveFrom' || span.name === 'w:cellDel' ? 'delete' : 'edit',
          oldText: '',
          newText: '',
          reason: '',
          legalBasis: [],
          needsVerification: false,
          detectedCitations: [],
          verifications: [],
          resolutionMessage: authorshipIssue === 'conflicting'
            ? conflictingRevisionAuthorMessage(fallbackLocation)
            : unpairedMove ? unpairedMoveBlockMessage(file, fallbackLocation)
              : nestedLabel ? nestedInPropertyChangeMessage(fallbackLocation, label, container!, { author: displayRevisionAuthor(recorded), missing: authorshipIssue === 'missing' })
                : upfrontRevisionMessage(fallbackLocation, label),
          canAcceptOnCleanExport,
        };
        if (range && authorshipIssue !== 'conflicting') unresolvedRanges?.push(summary);
        found.push(summary);
      }
    }
    const inside = describePropertyChangeContainer(span.name, xml.slice(span.start, span.openEnd)) ?? container;
    span.children.forEach((child) => visit(child, inside));
  };
  indexXmlElements(xml).forEach((root) => visit(root));
  return found;
}

export function bodyPropertyRevisions(
  xml: string,
  anchorId: string,
  location: string,
  occurrences: Map<string, number>,
): TrackedChangeSummary[] {
  return collectUpfrontRevisions(bodyPartName, xml, location, upfrontParagraphPropertyLabel, {
    occurrences,
    paragraphAnchor: () => anchorId,
    nestedInPropertyChange: nestedInPropertyChangeLabel,
  });
}

export const passiveWordParts = new WeakMap<DocumentModel, Array<{ file: string; xml: string }>>();
// The other XML and relationship parts can carry assistant identities or changes that
// the clean export is unable to remove, even when they carry no identity attribute.
export const packageExportParts = new WeakMap<DocumentModel, Array<{ file: string; xml: string }>>();

export interface XmlEdit {
  span: { start: number; end: number };
  replacement: string;
}

export function applyXmlEdits(xml: string, edits: XmlEdit[], offset = 0): string {
  let end = offset + xml.length;
  const chunks = [];
  for (const { span, replacement } of edits.sort((a, b) => b.span.start - a.span.start)) {
    chunks.push(xml.slice(span.end - offset, end - offset), replacement);
    end = span.start;
  }
  chunks.push(xml.slice(0, end - offset));
  return chunks.reverse().join('');
}

export function containerBlocks(element: XmlElementSpan): XmlElementSpan[] {
  const blocks: XmlElementSpan[] = [];
  const walk = (node: XmlElementSpan) => {
    for (const child of node.children) {
      if (child.name === 'w:sdt') {
        const content = child.children.find((item) => item.name === 'w:sdtContent');
        if (content) walk(content);
      } else if (child.name === 'mc:AlternateContent' || child.name === 'mc:Choice' || child.name === 'mc:Fallback') {
        walk(child);
      } else if (child.name === 'w:customXml' || /^w:(?:ins|del|moveFrom|moveTo)$/.test(child.name)) {
        walk(child);
      } else if (child.name === 'w:p' || child.name === 'w:tbl') {
        blocks.push(child);
      }
    }
  };
  walk(element);
  return blocks;
}

export function paragraphContainerLabel(name: string): string | undefined {
  if (name === 'w:tc') return 'komórka tabeli';
  return undefined;
}

export function containerSentence(text: string): string {
  return `${text.charAt(0).toUpperCase()}${text.slice(1)}.`;
}

/** Every lawyer-facing container defect, in document order. */
export function paragraphContainerViolations(xml: string): string[] {
  const messages: string[] = [];
  const visit = (element: XmlElementSpan) => {
    const label = paragraphContainerLabel(element.name);
    if (label) {
      const blocks = containerBlocks(element);
      const paragraphs = blocks.filter((block) => block.name === 'w:p');
      const tableWithoutParagraph = element.name === 'w:tc' && blocks.some((block) =>
        block.name === 'w:tbl' && !paragraphs.some((paragraph) => paragraph.start >= block.end));
      if (tableWithoutParagraph) messages.push(containerSentence('komórka tabeli zawiera tabelę, a za tą tabelą nie ma akapitu'));
      else if (paragraphs.length === 0) messages.push(containerSentence(`${label} nie zawiera akapitu`));
    }
    element.children.forEach(visit);
  };
  indexXmlElements(xml).forEach(visit);
  return messages;
}

/** Lawyer-facing reason when a story container has no paragraph Word can keep. */
export function paragraphContainerViolation(xml: string): string | undefined {
  return paragraphContainerViolations(xml)[0];
}

const PARAGRAPH_CONTAINERS = new Set(['w:body', 'w:tc']);
const STORY_CONTAINERS = new Set(['w:body', 'w:tc', 'w:hdr', 'w:ftr', 'w:footnote', 'w:endnote', 'w:txbxContent']);

/** `stories` (QA R4, clean export): also headers, footers, notes and text boxes get back a paragraph if emptied. */
export function repairParagraphContainers(xml: string, options: { stories?: boolean } = {}): string {
  const containers = options.stories ? STORY_CONTAINERS : PARAGRAPH_CONTAINERS;
  const edits: XmlEdit[] = [];
  const visit = (element: XmlElementSpan) => {
    // QA R4: headers, footers, notes and text boxes need a paragraph too (the clean export may empty them).
    if (containers.has(element.name) && element.closeStart < element.end) {
      const blocks = containerBlocks(element);
      const paragraphs = blocks.filter((block) => block.name === 'w:p');
      if (paragraphs.length === 0) {
        const section = element.name === 'w:body'
          ? element.children.find((child) => child.name === 'w:sectPr')
          : undefined;
        const at = section?.start ?? element.closeStart;
        edits.push({ span: { start: at, end: at }, replacement: '<w:p/>' });
      } else if (element.name === 'w:tc') {
        const table = [...blocks].reverse().find((block) =>
          block.name === 'w:tbl' && !paragraphs.some((paragraph) => paragraph.start >= block.end));
        if (table) edits.push({ span: { start: table.end, end: table.end }, replacement: '<w:p/>' });
      }
    }
    element.children.forEach(visit);
  };
  indexXmlElements(xml).forEach(visit);
  return edits.length ? applyXmlEdits(xml, edits) : xml;
}

export interface ParagraphSpan {
  anchorId: string;
  start: number;
  end: number;
  rawXml: string;
}

export type XmlBodyNodeSpan =
  | (ParagraphSpan & { kind: 'paragraph' })
  | (ParagraphSpan & { kind: 'table'; rows: ParagraphSpan[][][] });

export function indexDocumentBodySpans(documentXml: string, blockAnchors?: readonly string[]): XmlBodyNodeSpan[] {
  const document = indexXmlElements(documentXml).find((element) => element.name === 'w:document');
  const body = document?.children.find((element) => element.name === 'w:body');
  if (!body) {
    throw new Error('Nieprawidłowy plik word/document.xml: brak elementu <w:body>');
  }

  const span = ({ start, end }: XmlElementSpan, anchorId: string): ParagraphSpan => ({
    anchorId, start, end, rawXml: documentXml.slice(start, end),
  });

  let paraIndex = 1;
  let tableIndex = 0;
  const spans: XmlBodyNodeSpan[] = [];
  function* bodyBlocks(elements: XmlElementSpan[]): Generator<XmlElementSpan> {
    for (const element of elements) {
      if (element.name === 'w:sdt') {
        const content = element.children.find((child) => child.name === 'w:sdtContent');
        if (content) yield* bodyBlocks(content.children);
      } else {
        yield element;
      }
    }
  }

  function cellParagraphs(elements: XmlElementSpan[]): XmlElementSpan[] {
    const paragraphs: XmlElementSpan[] = [];
    for (const element of elements) {
      if (element.name === 'w:sdt') {
        const content = element.children.find((child) => child.name === 'w:sdtContent');
        if (content) paragraphs.push(...cellParagraphs(content.children));
      } else if (element.name === 'mc:AlternateContent' || element.name === 'mc:Choice' || element.name === 'mc:Fallback') {
        paragraphs.push(...cellParagraphs(element.children));
      } else if (element.name === 'w:p') {
        paragraphs.push(element);
      }
    }
    return paragraphs;
  }

  for (const element of bodyBlocks(body.children)) {
    if (element.name === 'w:p') {
      const anchorId = blockAnchors?.[spans.length] ?? `p_${String(paraIndex).padStart(3, '0')}`;
      paraIndex += 1;
      spans.push({ ...span(element, anchorId), kind: 'paragraph' });
    } else if (element.name === 'w:tbl') {
      const tableId = blockAnchors?.[spans.length] ?? `tbl_${tableIndex}`;
      tableIndex += 1;
      const rows = element.children.filter((row) => row.name === 'w:tr').map((row, rowIdx) =>
        row.children.filter((cell) => cell.name === 'w:tc').map((cell, colIdx) =>
          cellParagraphs(cell.children).map((p, paraIdx) =>
            span(p, `${tableId}.r_${rowIdx}.c_${colIdx}.p_${paraIdx}`)
          )
        )
      );
      spans.push({ ...span(element, tableId), kind: 'table', rows });
    }
  }
  return spans;
}

export function documentParagraphPlaces(documentXml: string): Array<{ start: number; end: number; anchorId: string }> {
  const places: Array<{ start: number; end: number; anchorId: string }> = [];
  for (const span of indexDocumentBodySpans(documentXml)) {
    if (span.kind === 'paragraph') {
      places.push({ start: span.start, end: span.end, anchorId: span.anchorId });
    } else {
      for (const row of span.rows) {
        for (const cell of row) {
          for (const paragraph of cell) places.push({ start: paragraph.start, end: paragraph.end, anchorId: paragraph.anchorId });
        }
      }
    }
  }
  return places;
}

export function extractTextFromXmlFragment(xml: string, tagName: 'w:t' | 'w:delText'): string {
  const rx = new RegExp(`<${tagName}\\b[^>]*>([\\s\\S]*?)<\\/${tagName}>`, 'g');
  let result = '';
  let m: RegExpExecArray | null;
  while ((m = rx.exec(xml)) !== null) {
    result += unescapeXml(m[1]);
  }
  return result;
}

export const cleanUnwrap = new Set(['w:ins', 'w:moveTo']);
export const cleanDelete = new Set([
  'w:del', 'w:moveFrom', 'w:moveFromRangeStart', 'w:moveFromRangeEnd', 'w:moveToRangeStart',
  'w:moveToRangeEnd', 'w:trackRevisions', 'w:rPrChange', 'w:pPrChange', 'w:tblPrChange',
  'w:tblGridChange', 'w:trPrChange', 'w:tcPrChange', 'w:sectPrChange', 'w:tblPrExChange',
]);
export function protectsForeignSubtree(
  name: string,
  openTag: string,
  fromAuthor: string,
  ownAuthors: ReadonlySet<string> = new Set([fromAuthor]),
): boolean {
  const { author, conflicting } = readRevisionAuthorship(openTag);
  if (conflicting) return true;
  if (author !== undefined) return author !== fromAuthor && !ownAuthors.has(author);
  return isAuthorlessProtectedElement(name);
}

export const wordXmlPart = /^word\/.+\.xml$/i;
export const commentPart = /^word\/(?:.*\/)?comments[^/]*\.xml(?:\.rels)?$/i;
