import type { TextSegment } from './types';
import { unescapeXml } from './xml-text';

/**
 * Pure helpers that read who made a revision and build the Polish messages about it. They know
 * nothing about a particular engine, so the browser window and the validators can import them
 * without pulling the OOXML library (docx-model.ts: jszip, saxes) in with them.
 */

export function deriveInitials(authorName: string): string {
  const cleaned = authorName
    .replace(/(?:^|\s)(?:r\.pr\.|adw\.|mec\.|dr\.?|mgr\.?)(?=\s|$)/gi, ' ')
    .trim();
  const parts = cleaned.split(/\s+/).filter(Boolean);
  if (parts.length === 0) return 'PR';
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
}

export const revisionAuthorAttributes = new Set(['author', 'w:author', 'w15:author', 'w16cex:author']);
export const xmlAttributePattern = /([^\s=<'"/>]+)(\s*=\s*)(["'])(.*?)\3/gs;

function readRevisionAuthorValues(xml: string): string[] {
  if (!xml.includes('author')) return [];
  const values: string[] = [];
  for (const [, name, , , value] of xml.matchAll(xmlAttributePattern)) {
    if (revisionAuthorAttributes.has(name)) values.push(unescapeXml(value));
  }
  return values;
}

/** Reads the authorship of an opening tag or its attributes. */
export function readRevisionAuthorship(xml: string): { author?: string; conflicting: boolean } {
  const values = readRevisionAuthorValues(xml);
  const author = values[0];
  return values.some((value) => value !== author)
    ? { conflicting: true }
    : { author, conflicting: false };
}

export function readRevisionAuthor(xml: string): string | undefined {
  return readRevisionAuthorship(xml).author;
}

export type RevisionAuthorIssue = 'missing' | 'conflicting';

export function revisionAuthorIssue(openTag: string | undefined): RevisionAuthorIssue | undefined {
  if (!openTag) return undefined;
  const { author, conflicting } = readRevisionAuthorship(openTag);
  if (conflicting) return 'conflicting';
  if (!author?.trim()) return 'missing';
  return undefined;
}

export function segmentRevisionAuthorIssue(segment: Pick<TextSegment, 'rawRevisionXml'>): RevisionAuthorIssue | undefined {
  return revisionAuthorIssue(segment.rawRevisionXml?.match(/^<(?:[^"'<>]|"[^"]*"|'[^']*')+>/)?.[0]);
}

export function conflictingRevisionAuthorMessage(location: string): string {
  return `Zmiana w miejscu ${location} ma sprzeczne wartości w atrybutach autora i blokuje plik .final.docx.`;
}

export function revisionAuthorBlockMessage(issue: RevisionAuthorIssue | undefined, location: string): string | undefined {
  if (issue === 'conflicting') return conflictingRevisionAuthorMessage(location);
  if (issue === 'missing') return authorlessRevisionMessage(location);
  return undefined;
}

export function segmentRevisionAuthorBlockMessage(segment: TextSegment, location: string): string | undefined {
  return revisionAuthorBlockMessage(segmentRevisionAuthorIssue(segment), location);
}

export function inlineRevisionBlockMessage(segment: TextSegment, location: string, lawyerAuthor?: string): string | undefined {
  const authorshipMessage = segmentRevisionAuthorBlockMessage(segment, location);
  if (authorshipMessage) return authorshipMessage;
  if (lawyerAuthor !== undefined && segment.rawRevisionXml && !segment.ooxmlId &&
      segment.author !== lawyerAuthor && segment.author !== 'Asystent') {
    return `Zmiana innego autora w miejscu ${location} nie ma identyfikatora. Otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.`;
  }
  return undefined;
}

export function displayRevisionAuthor(author: string | undefined): string {
  return author?.trim() ? author : 'Nieznany';
}

export function authorlessRevisionMessage(location: string): string {
  return `Zmiana w miejscu ${location} nie ma zapisanego autora i blokuje plik .final.docx. Otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.`;
}

export function nestedRevisionBlockMessage(location: string): string {
  return `Zmiana w miejscu ${location} jest zagnieżdżona w innej zmianie. Najpierw rozstrzygnij zmianę, w której jest zagnieżdżona, albo zrób to w Wordzie.`;
}

export const propertyRevisionName = /^w:\w+Pr(?:Ex)?Change$/;

/** Revision or comment elements that stay foreign when no author attribute is present. */
export function isAuthorlessProtectedElement(name: string): boolean {
  return propertyRevisionName.test(name) || /^(?:w:ins|w:del|w:moveFrom|w:moveTo|w:tblGridChange|w:cellIns|w:cellDel|w:cellMerge|w:numberingChange|w:customXml(?:Ins|Del|MoveFrom|MoveTo)RangeStart|w:move(?:From|To)RangeStart|w:comment)$/.test(name);
}
