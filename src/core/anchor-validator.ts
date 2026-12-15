import type {
  CitationVerification,
  DocumentBlock,
  DocumentModel,
  ParagraphBlock,
  ParagraphStyle,
  ProposeCommentInput,
  ProposeEditInput,
  ProposeInsertParagraphInput,
  ValidatedCommentCommand,
  ValidatedEditCommand,
  ValidatedInsertParagraphCommand,
} from './types';
import {
  buildInitialVerifications,
  citationLookupKey,
  detectLegalCitations,
  hasOpenVerificationFlag,
  normalizeCitationVerifications,
} from './legal-audit';
import { polishCount } from './polish';
import { normaliseAuthorName } from './author-name';
import { propertyRevisionName, readRevisionAuthor, segmentRevisionAuthorIssue } from './revision-authors';
import { indexXmlElements, type XmlElementSpan } from './xml-spans';

/**
 * The first character of `text` that XML 1.0 does not allow in a document (a control character other
 * than tab, line feed and carriage return, U+FFFE, U+FFFF or a lone surrogate), as `U+XXXX`.
 * Word would refuse the file, so the text must be refused before it reaches the working copy (audit A6).
 */
export function findXmlIllegalCharacter(text: string): string | undefined {
  for (let index = 0; index < text.length; index += 1) {
    const code = text.charCodeAt(index);
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = text.charCodeAt(index + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        index += 1;
        continue;
      }
    } else if (code === 0x9 || code === 0xa || code === 0xd || (code >= 0x20 && code < 0xd800) || (code >= 0xe000 && code <= 0xfffd)) {
      continue;
    }
    return `U+${code.toString(16).toUpperCase().padStart(4, '0')}`;
  }
  return undefined;
}

export function xmlIllegalCharacterMessage(field: string, code: string): string {
  return `nie zastosowano: pole ${field} zawiera znak niedozwolony w XML (${code}), którego Word nie zapisze. Usuń ten znak z tekstu.`;
}

/**
 * QA R2 P2-8 (Trojan-Source): dangerous bidirectional override / embedding / isolate control characters
 * (U+202A–U+202E, U+2066–U+2069) can reverse visible reading order without changing the stored text.
 * Ordinary LRM/RLM marks (U+200E/U+200F) are allowed because legitimate multilingual documents use them.
 */
export function findBidiControlCharacter(text: string): string | undefined {
  for (let index = 0; index < text.length; index += 1) {
    const code = text.charCodeAt(index);
    if ((code >= 0x202a && code <= 0x202e) || (code >= 0x2066 && code <= 0x2069)) {
      return `U+${code.toString(16).toUpperCase().padStart(4, '0')}`;
    }
  }
  return undefined;
}

export function bidiControlCharacterMessage(field: string, code: string): string {
  return `nie zastosowano: pole ${field} zawiera ukryty znak sterujący kierunkiem tekstu (${code}), który może odwrócić lub ukryć kolejność czytania tekstu (ryzyko Trojan-Source). Usuń ten znak z tekstu.`;
}

export const MAX_LAWYER_AUTHOR_LENGTH = 200;

/**
 * QA R3 P1: validates a lawyer author name before writing to w:author or remembering in author.json.
 * Rejects newlines, overly long strings, XML-illegal characters, and Trojan-Source bidi control chars.
 */
export function validateLawyerAuthorName(author: string): string | null {
  const trimmed = author.trim();
  if (!trimmed) return 'Podaj swoje imię i nazwisko prawnika.';
  if (/[\r\n]/.test(trimmed)) {
    return 'Nazwisko autora nie może zawierać znaku nowej linii.';
  }
  if (trimmed.length > MAX_LAWYER_AUTHOR_LENGTH) {
    return `Nazwisko autora jest za długie (maksymalnie ${MAX_LAWYER_AUTHOR_LENGTH} znaków).`;
  }
  const illegal = findXmlIllegalCharacter(trimmed);
  if (illegal) {
    return `Nazwisko autora zawiera znak niedozwolony w XML (${illegal}), którego Word nie zapisze.`;
  }
  const bidi = findBidiControlCharacter(trimmed);
  if (bidi) {
    return `Nazwisko autora zawiera ukryty znak sterujący kierunkiem tekstu (${bidi}), który może odwrócić kolejność czytania (ryzyko Trojan-Source). Usuń ten znak.`;
  }
  return null;
}

/** True when `[rangeStart, rangeEnd)` in `getNormalizedParagraphText(paragraph)` overlaps any hidden text segment. */
export function rangeOverlapsHiddenSegment(
  paragraph: ParagraphBlock,
  rangeStart: number,
  rangeEnd: number,
): boolean {
  let visiblePos = 0;
  for (const seg of paragraph.segments) {
    const segStart = visiblePos;
    const segEnd = segStart + (seg.type === 'del' ? 0 : seg.text.length);
    visiblePos = segEnd;
    if (segStart >= rangeEnd || segEnd <= rangeStart) continue;
    if (seg.hidden) return true;
  }
  return false;
}

export type ValidationResult<T> =
  | { ok: true; command: T }
  | { ok: false; reason: string };

const VALID_STYLES: ReadonlySet<ParagraphStyle> = new Set([
  'Normal',
  'Heading1',
  'Heading2',
  'ListParagraph',
]);

/**
 * Normalizes paragraph text by concatenating visible OOXML runs
 * (plain text + active insertions, excluding deleted w:del runs).
 */
export function getNormalizedParagraphText(paragraph: ParagraphBlock): string {
  return paragraph.segments
    .filter((seg) => seg.type !== 'del')
    .map((seg) => seg.text)
    .join('');
}

/**
 * Finds a paragraph either at top-level (p_001) or inside a table cell (tbl_0.r_1.c_2.p_0).
 */
export function findParagraphByAnchor(
  blocks: DocumentBlock[],
  anchorId: string
): { paragraph: ParagraphBlock; locationLabel: string; isTableCell: boolean } | null {
  for (const block of blocks) {
    if (block.kind === 'paragraph') {
      if (block.anchorId === anchorId) {
        return {
          paragraph: block,
          locationLabel: deriveLocationLabel(block, anchorId),
          isTableCell: false,
        };
      }
    } else if (block.kind === 'table') {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          for (const para of cell.paragraphs) {
            if (para.anchorId === anchorId || cell.anchorId === anchorId) {
              return {
                paragraph: para,
                locationLabel: `Tabela ${block.tableId.replace('tbl_', '')}, w.${row.rowIndex + 1} kol.${cell.colIndex + 1}`,
                isTableCell: true,
              };
            }
          }
        }
      }
    }
  }
  return null;
}

export function deriveLocationLabel(paragraph: ParagraphBlock, fallback: string): string {
  const text = getNormalizedParagraphText(paragraph).trim();
  const sectionMatch = text.match(/^(§\s*\d+[a-z]?|Załącznik\s+nr\s+\d+|Art\.\s*\d+)/i);
  if (sectionMatch) {
    return `${sectionMatch[1]} (${fallback})`;
  }
  const numMatch = text.match(/^(\d+\.\d*\.?|\d+\)|[a-z]\))/);
  if (numMatch) {
    return `ust. ${numMatch[1]} (${fallback})`;
  }
  return fallback;
}

// The outer revision tag is this change. Only markup inside it can belong to someone else.
function nestedOwnChangeBlock(raw: string, owner: string): string | null {
  const [root] = indexXmlElements(raw);
  if (!root) return null;
  const walk = (element: XmlElementSpan): string | null => {
    for (const child of element.children) {
      if (/^w:(?:drawing|pict)$/.test(child.name) || child.name === 'w:txbxContent' || child.name === 'v:textbox') {
        return 'nie zastosowano: zakres edycji obejmuje rysunek albo pole tekstowe.';
      }
      if (/^w:(?:ins|del|moveFrom|moveTo)$/.test(child.name) || propertyRevisionName.test(child.name)) {
        if (readRevisionAuthor(raw.slice(child.start, child.openEnd)) !== owner) {
          return 'nie zastosowano: zakres edycji obejmuje zmianę innego autora zapisaną wewnątrz tej zmiany.';
        }
      }
      const found = walk(child);
      if (found) return found;
    }
    return null;
  };
  return walk(root);
}

/** A23: a non-breaking space (also the narrow one) in the document matches an ordinary space typed by the agent. */
const foldSpaces = (text: string) => text.replace(/[\u00a0\u202f]/g, ' ');

/**
 * R2d (S1): literal matches win; only when there is none, a non-breaking space matches an ordinary one. Occurrences
 * are counted within the mode that found them, so adding folding never renumbers a literal match.
 */
/**
 * R2e: a proposal must not reach into the still pending insertion of another proposal by the same author. The old
 * engine and folio both lose text when the outer proposal is decided first (folio removes text inside its own
 * pending insertion without tracking it). Ranges are in the visible text (what inspect_document shows).
 */
function findOwnPendingInsertion(paragraph: ParagraphBlock, start: number, end: number, author: string): string | null {
  let at = 0;
  for (const seg of paragraph.segments) {
    if (seg.type === 'del') continue;
    const segStart = at;
    const segEnd = at + seg.text.length;
    at = segEnd;
    if (seg.type !== 'ins') continue;
    // R2f (item 4): a proposal is known by what the session recorded for it (every proposal has a reason); the
    // author label only says whether the engine would treat the insertion as its own and edit it without tracking.
    const recorded = Boolean(seg.reason?.trim());
    const sameLabel = normaliseAuthorName(seg.author ?? '') === normaliseAuthorName(author);
    if (!sameLabel) continue; // another author's insertion is findOverlappingEditBlock's case
    const overlaps = start === end ? segStart < start && start < segEnd : start < segEnd && end > segStart;
    if (!overlaps) continue;
    const changeId = seg.changeId ?? seg.id;
    if (recorded) {
      return `nie zastosowano: zakres nachodzi na wstawienie z nierozstrzygniętej propozycji ${changeId} tego samego autora (sprawdzono zakresy wstawień w tekście kotwicy ${paragraph.anchorId}); najpierw przyjmij albo odrzuć tamtą propozycję.`;
    }
    return `nie zastosowano: zakres nachodzi na nierozstrzygnięte wstawienie ${changeId} podpisane tym samym autorem („${seg.author}”), którego ta sesja nie zapisała jako propozycji (sprawdzono zakresy wstawień w tekście kotwicy ${paragraph.anchorId} i uzasadnienia zapisane dla propozycji); najpierw przyjmij albo odrzuć to wstawienie.`;
  }
  return null;
}

export function findAllOccurrences(text: string, wanted: string): number[] {
  const literal = occurrences(text, wanted);
  // One character for one character: the indices found in the folded text are indices in the original text.
  return literal.length > 0 ? literal : occurrences(foldSpaces(text), foldSpaces(wanted));
}

function occurrences(haystack: string, needle: string): number[] {
  const indices: number[] = [];
  if (!needle) return indices;
  let pos = 0;
  while (pos <= haystack.length - needle.length) {
    const idx = haystack.indexOf(needle, pos);
    if (idx === -1) break;
    indices.push(idx);
    pos = idx + 1;
  }
  return indices;
}

/**
 * A deletion occupies a point in the visible text. Only ranges crossing
 * that point overlap it; an edit ending or starting there can proceed.
 */
export function findOverlappingEditBlock(
  paragraph: ParagraphBlock,
  matchStart: number,
  matchEnd: number,
  actingAuthor: string
): string | null {
  const blocker = paragraph.paragraphRewriteBlocker;
  if (blocker) return blocker;
  let visiblePos = 0;
  for (const seg of paragraph.segments) {
    const segStart = visiblePos;
    const segEnd = segStart + (seg.type === 'del' ? 0 : seg.text.length);
    visiblePos = segEnd;

    if (segStart >= matchEnd || segEnd <= matchStart) continue;
    if (seg.hidden) {
      return 'nie zastosowano: zakres edycji obejmuje tekst ukryty (w:vanish/w:webHidden); nie można edytować ukrytego tekstu.';
    }
    if (seg.inlineElementName) {
      return `Nie można zastosować edycji. Zakres przecina nietekstowy element OOXML ${seg.inlineElementName}.`;
    }
    if (seg.rawRevisionXml && /<w:(?:hyperlink|fldSimple|fldChar|instrText|delInstrText)\b/.test(seg.rawRevisionXml)) {
      return 'nie zastosowano: zakres edycji obejmuje hiperłącze/pole programu Word.';
    }
    if (seg.rawRevisionXml && /<w:(?:bookmark(?:Start|End)|comment\w*|sdt|proofErr|customXml\w*Range(?:Start|End)|move(?:From|To)Range(?:Start|End))\b/.test(seg.rawRevisionXml)) {
      return 'nie zastosowano: zakres edycji obejmuje zakładkę, komentarz, kontrolkę treści albo inne oznaczenie programu Word.';
    }
    if (seg.rawInlineKind) {
      const element = seg.rawInlineKind === 'field' ? 'pole programu Word' : 'hiperłącze';
      return `nie zastosowano: zakres edycji obejmuje ${element}.`;
    }
    if (seg.rawInlineXml && seg.text) {
      return 'nie zastosowano: zakres edycji obejmuje fragment zachowany w oryginalnym formacie programu Word.';
    }
    const authorshipIssue = segmentRevisionAuthorIssue(seg);
    if (authorshipIssue === 'conflicting') {
      return 'nie zastosowano: zakres edycji obejmuje zmianę ze sprzecznymi wartościami w atrybutach autora.';
    }
    if (authorshipIssue === 'missing') {
      return 'nie zastosowano: zakres edycji obejmuje zmianę bez zapisanego autora.';
    }
    if (!seg.author) continue;
    if (seg.moveRevision) {
      return `nie zastosowano: zakres edycji obejmuje przeniesienie tekstu (autor: ${seg.author}).`;
    }
    if (seg.author === actingAuthor && seg.rawRevisionXml) {
      const nested = nestedOwnChangeBlock(seg.rawRevisionXml, seg.author);
      if (nested) return nested;
      if (!seg.revisionRuns) {
        return 'Nie można zastosować edycji. Zakres obejmuje zmianę zapisaną jako niepodzielny fragment OOXML.';
      }
    }
    if (seg.type !== 'text' && seg.author !== actingAuthor) {
      return `nie zastosowano: kotwica wewnątrz zmiany innego autora (${seg.author}) — najpierw przyjmij lub odrzuć cudzą zmianę albo dodaj komentarz`;
    }
  }
  return null;
}

function mergeVerifications(
  provided: CitationVerification[] | undefined,
  detectedCitations: string[],
  legalBasis: string[]
): CitationVerification[] {
  const result: CitationVerification[] = Array.isArray(provided) ? normalizeCitationVerifications(provided) : [];
  const covered = new Set(result.map((v) => citationLookupKey(v.citation.text)));
  const extra = buildInitialVerifications(
    Array.from(new Set([...detectedCitations, ...legalBasis])).filter(
      (c) => !covered.has(citationLookupKey(c))
    )
  );
  return [...result, ...extra];
}

export function validateProposeEdit(
  model: DocumentModel,
  input: ProposeEditInput
): ValidationResult<ValidatedEditCommand> {
  if (!input.anchorId || !input.anchorId.trim()) {
    return { ok: false, reason: 'nie zastosowano: brak wymaganego identyfikatora kotwicy (anchorId)' };
  }

  if (typeof input.oldText !== 'string' || input.oldText.length === 0) {
    return {
      ok: false,
      reason:
        'nie zastosowano: pole oldText nie może być puste (nowy akapit wstawia się osobno)',
    };
  }

  if (typeof input.newText !== 'string') {
    return { ok: false, reason: 'nie zastosowano: pole newText musi być tekstem (do usunięcia użyj "")' };
  }

  if (/[\r\n]/.test(input.newText)) {
    return {
      ok: false,
      reason:
        'nie zastosowano: zabroniony podział akapitu znakiem nowej linii. Nowy akapit wstaw osobno.',
    };
  }

  const illegalInNewText = findXmlIllegalCharacter(input.newText);
  if (illegalInNewText) return { ok: false, reason: xmlIllegalCharacterMessage('newText', illegalInNewText) };
  const bidiInNewText = findBidiControlCharacter(input.newText);
  if (bidiInNewText) return { ok: false, reason: bidiControlCharacterMessage('newText', bidiInNewText) };

  if (!input.reason || !input.reason.trim()) {
    return { ok: false, reason: 'nie zastosowano: wymagane uzasadnienie zmiany (reason)' };
  }
  const illegalInReason = findXmlIllegalCharacter(input.reason);
  if (illegalInReason) return { ok: false, reason: xmlIllegalCharacterMessage('reason', illegalInReason) };
  const bidiInReason = findBidiControlCharacter(input.reason);
  if (bidiInReason) return { ok: false, reason: bidiControlCharacterMessage('reason', bidiInReason) };

  const found = findParagraphByAnchor(model.blocks, input.anchorId);
  if (!found) {
    return {
      ok: false,
      reason: `nie zastosowano: nie znaleziono kotwicy "${input.anchorId}" w aktualnej rewizji dokumentu (rev.${model.docRevision})`,
    };
  }

  const blocker = found.paragraph.paragraphRewriteBlocker;
  if (blocker) return { ok: false, reason: blocker };
  const normalizedText = getNormalizedParagraphText(found.paragraph);
  let matches = findAllOccurrences(normalizedText, input.oldText);

  if (matches.length === 0) {
    return {
      ok: false,
      reason: `nie zastosowano: cytowany fragment oldText nie występuje w kotwicy ${input.anchorId} (tekst mógł zostać ręcznie zmieniony przez prawnika)`,
    };
  }

  if (matches.length > 1 && (input.prefix || input.suffix)) {
    const filtered = matches.filter((idx) => {
      const before = normalizedText.slice(0, idx);
      const after = normalizedText.slice(idx + input.oldText.length);
      const prefixOk = !input.prefix || foldSpaces(before).endsWith(foldSpaces(input.prefix));
      const suffixOk = !input.suffix || foldSpaces(after).startsWith(foldSpaces(input.suffix));
      return prefixOk && suffixOk;
    });
    if (filtered.length === 0) {
      return {
        ok: false,
        reason: `nie zastosowano: kontekst prefix/suffix nie pasuje do żadnego z ${matches.length} wystąpień w ${input.anchorId}`,
      };
    }
    matches = filtered;
  }

  let selectedStart: number;

  if (matches.length > 1) {
    if (typeof input.occurrence === 'number' && Number.isInteger(input.occurrence)) {
      if (input.occurrence < 1 || input.occurrence > matches.length) {
        return {
          ok: false,
          reason: `nie zastosowano: parametr occurrence=${input.occurrence} poza zakresem (znaleziono ${polishCount(matches.length, 'wystąpienie', 'wystąpienia', 'wystąpień')})`,
        };
      }
      selectedStart = matches[input.occurrence - 1];
    } else {
      return {
        ok: false,
        reason: `nie zastosowano: niejednoznaczne dopasowanie (znaleziono ${polishCount(matches.length, 'wystąpienie', 'wystąpienia', 'wystąpień')}) — podaj occurrence lub rozróżniający prefix/suffix`,
      };
    }
  } else {
    if (
      typeof input.occurrence === 'number' &&
      Number.isInteger(input.occurrence) &&
      input.occurrence !== 1
    ) {
      return {
        ok: false,
        reason: `nie zastosowano: parametr occurrence=${input.occurrence} poza zakresem (znaleziono 1 wystąpienie)`,
      };
    }
    selectedStart = matches[0];
  }

  const actingAuthor = input.author?.trim() || 'Asystent';
  const matchEnd = selectedStart + input.oldText.length;

  // Explicit guard (team review pkt 4 / 9): never nest tracked edit inside another author's open tracked change
  const editBlock = findOverlappingEditBlock(
    found.paragraph,
    selectedStart,
    matchEnd,
    actingAuthor
  );
  if (editBlock) return { ok: false, reason: editBlock };
  const nested = findOwnPendingInsertion(found.paragraph, selectedStart, matchEnd, actingAuthor);
  if (nested) return { ok: false, reason: nested };

  const legalBasis = Array.isArray(input.legalBasis)
    ? input.legalBasis.map((s) => s.trim()).filter(Boolean)
    : [];
  for (const basis of legalBasis) {
    const illegalInBasis = findXmlIllegalCharacter(basis);
    if (illegalInBasis) return { ok: false, reason: xmlIllegalCharacterMessage('legalBasis', illegalInBasis) };
    const bidiInBasis = findBidiControlCharacter(basis);
    if (bidiInBasis) return { ok: false, reason: bidiControlCharacterMessage('legalBasis', bidiInBasis) };
  }

  const citationPool = [input.newText, input.reason, ...legalBasis].join(' ');
  const detectedCitations = detectLegalCitations(citationPool);
  const verifications = mergeVerifications(input.verifications, detectedCitations, legalBasis);
  const needsVerification = hasOpenVerificationFlag(verifications);

  return {
    ok: true,
    command: {
      docId: model.docId,
      anchorId: found.paragraph.anchorId,
      oldText: input.oldText,
      newText: input.newText,
      matchStart: selectedStart,
      matchEnd,
      reason: input.reason.trim(),
      legalBasis,
      author: actingAuthor,
      needsVerification,
      detectedCitations,
      verifications,
    },
  };
}

export function validateInsertParagraph(
  model: DocumentModel,
  input: ProposeInsertParagraphInput
): ValidationResult<ValidatedInsertParagraphCommand> {
  if (!input.afterAnchorId || !input.afterAnchorId.trim()) {
    return { ok: false, reason: 'nie zastosowano: brak wymaganej kotwicy afterAnchorId' };
  }

  const targetExists = model.blocks.some((b) => {
    if (b.kind === 'paragraph') return b.anchorId === input.afterAnchorId;
    if (b.kind === 'table') return b.tableId === input.afterAnchorId;
    return false;
  });

  if (!targetExists) {
    return {
      ok: false,
      reason: `nie zastosowano: nie znaleziono kotwicy afterAnchorId "${input.afterAnchorId}" (wstawianie akapitu wymaga kotwicy akapitu głównego lub tabeli)`,
    };
  }

  if (typeof input.afterText === 'string' && input.afterText.trim()) {
    const target = model.blocks.find((b) => (b.kind === 'paragraph' ? b.anchorId : b.tableId) === input.afterAnchorId);
    const norm = (value: string) => value.replace(/\s+/g, ' ').trim();
    const targetText = !target ? undefined : target.kind === 'paragraph'
      ? getNormalizedParagraphText(target)
      : target.rows.flatMap((row) => row.cells.flatMap((cell) => cell.paragraphs.map(getNormalizedParagraphText))).join(' ');
    if (targetText !== undefined && !norm(targetText).includes(norm(input.afterText))) {
      return {
        ok: false,
        reason: `nie zastosowano: akapit ${input.afterAnchorId} nie zawiera tekstu afterText „${input.afterText.trim().slice(0, 80)}” — kotwice przesuwają się po każdym wstawionym akapicie; wywołaj ponownie inspect_document i podaj aktualną kotwicę`,
      };
    }
  }

  if (typeof input.text !== 'string' || !input.text.trim()) {
    return { ok: false, reason: 'nie zastosowano: treść nowego akapitu (text) nie może być pusta' };
  }

  if (/[\r\n]/.test(input.text.trim())) {
    return {
      ok: false,
      reason:
        'nie zastosowano: nowy akapit może zawierać tylko jedną linię (usuń znaki nowej linii)',
    };
  }

  const illegalInText = findXmlIllegalCharacter(input.text);
  if (illegalInText) return { ok: false, reason: xmlIllegalCharacterMessage('text', illegalInText) };
  const bidiInText = findBidiControlCharacter(input.text);
  if (bidiInText) return { ok: false, reason: bidiControlCharacterMessage('text', bidiInText) };

  if (!input.reason || !input.reason.trim()) {
    return { ok: false, reason: 'nie zastosowano: wymagane uzasadnienie nowej klauzuli (reason)' };
  }
  const illegalInReason = findXmlIllegalCharacter(input.reason);
  if (illegalInReason) return { ok: false, reason: xmlIllegalCharacterMessage('reason', illegalInReason) };
  const bidiInReason = findBidiControlCharacter(input.reason);
  if (bidiInReason) return { ok: false, reason: bidiControlCharacterMessage('reason', bidiInReason) };

  const style: ParagraphStyle = input.style ?? 'Normal';
  if (!VALID_STYLES.has(style)) {
    return { ok: false, reason: `nie zastosowano: nieobsługiwany styl akapitu "${String(style)}"` };
  }

  const legalBasis = Array.isArray(input.legalBasis)
    ? input.legalBasis.map((s) => s.trim()).filter(Boolean)
    : [];
  for (const basis of legalBasis) {
    const illegalInBasis = findXmlIllegalCharacter(basis);
    if (illegalInBasis) return { ok: false, reason: xmlIllegalCharacterMessage('legalBasis', illegalInBasis) };
    const bidiInBasis = findBidiControlCharacter(basis);
    if (bidiInBasis) return { ok: false, reason: bidiControlCharacterMessage('legalBasis', bidiInBasis) };
  }

  const citationPool = [input.text, input.reason, ...legalBasis].join(' ');
  const detectedCitations = detectLegalCitations(citationPool);
  const verifications = mergeVerifications(input.verifications, detectedCitations, legalBasis);
  const needsVerification = hasOpenVerificationFlag(verifications);

  return {
    ok: true,
    command: {
      docId: model.docId,
      afterAnchorId: input.afterAnchorId,
      text: input.text.trim(),
      style,
      styleGiven: input.style !== undefined,
      reason: input.reason.trim(),
      legalBasis,
      author: input.author?.trim() || 'Asystent',
      needsVerification,
      detectedCitations,
      verifications,
    },
  };
}

export function validateProposeComment(
  model: DocumentModel,
  input: ProposeCommentInput
): ValidationResult<ValidatedCommentCommand> {
  if (!input.body || !input.body.trim()) {
    return { ok: false, reason: 'nie zastosowano: treść komentarza (body) nie może być pusta' };
  }

  const illegalInBody = findXmlIllegalCharacter(input.body);
  if (illegalInBody) return { ok: false, reason: xmlIllegalCharacterMessage('body', illegalInBody) };
  const bidiInBody = findBidiControlCharacter(input.body);
  if (bidiInBody) return { ok: false, reason: bidiControlCharacterMessage('body', bidiInBody) };

  if (input.replyToCommentId) {
    const parent = model.comments.find(
      (c) => c.id === input.replyToCommentId || c.replies.some((r) => r.id === input.replyToCommentId),
    );
    if (!parent) {
      return {
        ok: false,
        reason: `nie zastosowano: nie znaleziono wątku komentarza "${input.replyToCommentId}"`,
      };
    }

    const legalBasis = Array.isArray(input.legalBasis)
      ? input.legalBasis.map((s) => s.trim()).filter(Boolean)
      : [];
    const detectedCitations = detectLegalCitations([input.body, ...legalBasis].join(' '));
    const verifications = mergeVerifications(input.verifications, detectedCitations, legalBasis);
    const needsVerification = hasOpenVerificationFlag(verifications);

    return {
      ok: true,
      command: {
        docId: model.docId,
        anchorId: parent.anchorId,
        quote: parent.quote,
        body: input.body.trim(),
        replyToCommentId: parent.id,
        category: input.category ?? parent.category,
        legalBasis,
        author: input.author?.trim() || 'Asystent',
        needsVerification,
        detectedCitations,
        verifications,
      },
    };
  }

  const found = findParagraphByAnchor(model.blocks, input.anchorId);
  if (!found) {
    return {
      ok: false,
      reason: `nie zastosowano: nie znaleziono kotwicy "${input.anchorId}" dla komentarza`,
    };
  }

  const blocker = found.paragraph.paragraphRewriteBlocker;
  if (blocker) return { ok: false, reason: blocker };
  const normalizedText = getNormalizedParagraphText(found.paragraph);
  if (!input.quote || !input.quote.trim()) {
    return { ok: false, reason: 'nie zastosowano: wymagany cytat kotwiczący komentarz (quote)' };
  }

  const quoteHits = findAllOccurrences(normalizedText, input.quote);
  if (quoteHits.length === 0) {
    return {
      ok: false,
      reason: `nie zastosowano: cytat "${input.quote}" nie występuje w kotwicy ${input.anchorId}`,
    };
  }
  if (quoteHits.every((at) => rangeOverlapsHiddenSegment(found.paragraph, at, at + input.quote.length))) {
    return {
      ok: false,
      reason: 'nie zastosowano: cytat komentarza obejmuje tekst ukryty (w:vanish/w:webHidden); wskaż cytat z widocznego tekstu akapitu.',
    };
  }
  // Break-it 1.3: a quote that stands in the paragraph more than once is refused like an ambiguous oldText of propose_edit; the
  // comment would otherwise be anchored to the first occurrence without a word. The agent gives a longer quote (one that stands once).
  const visibleHits = quoteHits.filter((at) => !rangeOverlapsHiddenSegment(found.paragraph, at, at + input.quote.length));
  if (visibleHits.length > 1) {
    return {
      ok: false,
      reason: `nie zastosowano: niejednoznaczne dopasowanie cytatu (znaleziono ${polishCount(visibleHits.length, 'wystąpienie', 'wystąpienia', 'wystąpień')} w kotwicy ${input.anchorId}) — podaj dłuższy cytat (quote), który występuje w akapicie tylko raz`,
    };
  }

  const legalBasis = Array.isArray(input.legalBasis)
    ? input.legalBasis.map((s) => s.trim()).filter(Boolean)
    : [];
  for (const basis of legalBasis) {
    const illegalInBasis = findXmlIllegalCharacter(basis);
    if (illegalInBasis) return { ok: false, reason: xmlIllegalCharacterMessage('legalBasis', illegalInBasis) };
    const bidiInBasis = findBidiControlCharacter(basis);
    if (bidiInBasis) return { ok: false, reason: bidiControlCharacterMessage('legalBasis', bidiInBasis) };
  }
  const detectedCitations = detectLegalCitations([input.body, ...legalBasis].join(' '));
  const verifications = mergeVerifications(input.verifications, detectedCitations, legalBasis);
  const needsVerification = hasOpenVerificationFlag(verifications);

  return {
    ok: true,
    command: {
      docId: model.docId,
      anchorId: found.paragraph.anchorId,
      quote: input.quote,
      body: input.body.trim(),
      category: input.category ?? 'risk',
      legalBasis,
      author: input.author?.trim() || 'Asystent',
      needsVerification,
      detectedCitations,
      verifications,
    },
  };
}
