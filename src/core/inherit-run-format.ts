/**
 * Enter in the window (folio's canonical editor) splits a paragraph; the text the lawyer then types into the new paragraph
 * is written in a run WITHOUT run properties, so inside a Times New Roman 12 table cell or an Arial 10 body paragraph it
 * fell back to the style font (Arial 11 in the PDF). Word carries the formatting of the split paragraph to the new one.
 *
 * Here, on the bytes the window sends (before any guard runs on them), the text runs without run properties of a paragraph
 * the lawyer created get the run properties of the neighbour it was split from: the nearest paragraph of the same paragraph
 * style, adjacent in the same container (previous first, then next), through other such paragraphs only.
 * A paragraph counts as created by the lawyer when its w14:paraId is not in the bytes the hub holds, or when ALL its text is
 * inside tracked insertions of the lawyer (folio gives the new half of a split the old paraId and the old half a new one,
 * so the id alone does not tell). Nothing else is touched: runs that already have properties, runs without text, text of
 * another author, and every other paragraph stay byte for byte as the window sent them.
 */
import JSZip from 'jszip';
import { declaredAsUtf8, decodeXmlBytes } from './xml-text';

const PARAGRAPH = /<w:p\b[^>]*>[\s\S]*?<\/w:p>/g;
/** Between two paragraphs of one container there is no boundary of a cell, a table, a content control or a text box. */
const CONTAINER_BOUNDARY = /<\/?w:(?:tc|tr|tbl|sdt|sdtContent|txbxContent|body|sectPr)\b/;

const idOf = (p: string): string | undefined => /\sw14:paraId="([0-9A-Fa-f]+)"/.exec(/^<w:p\b[^>]*>/.exec(p)?.[0] ?? '')?.[1]?.toUpperCase();
const styleOf = (p: string, defaultStyleId: string): string =>
  /^<w:p\b[^>]*>\s*<w:pPr\b[^>]*>[\s\S]*?<w:pStyle w:val="([^"]+)"/.exec(p.replace(/<w:pPrChange\b[\s\S]*?<\/w:pPrChange>/g, ''))?.[1] ?? defaultStyleId;
const body = (p: string): string => p.replace(/<w:pPr\b[\s\S]*?<\/w:pPr>/, '');
const hasText = (run: string): boolean => /<w:t\b/.test(run);
const textOf = (p: string): string => [...p.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('');

/** The run properties of the first text run of a paragraph, without revision marks; undefined when there are none. */
function runPropsOf(p: string): string | undefined {
  const run = [...body(p).matchAll(/<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g)].find((m) => hasText(m[1]));
  const rPr = run ? /^\s*(<w:rPr>[\s\S]*?<\/w:rPr>)/.exec(run[1])?.[1] : undefined;
  if (!rPr) return undefined;
  const clean = rPr.replace(/<w:rPrChange\b[\s\S]*?<\/w:rPrChange>/g, '').replace(/<w:(?:ins|del|moveFrom|moveTo)\b[^>]*\/>/g, '');
  return clean === '<w:rPr></w:rPr>' ? undefined : clean;
}

/** True when `p` has a text run with no run properties at all. */
const needsProps = (p: string): boolean => [...body(p).matchAll(/<w:r(?: [^>]*)?>(?!\s*<w:rPr\b)([\s\S]*?)<\/w:r>/g)].some((m) => hasText(m[1]));

export function inheritNewRunFormattingXml(beforeXml: string, afterXml: string, lawyer: string, defaultStyleId = 'Normal'): string {
  const escapedLawyer = lawyer.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const ownInsertion = new RegExp(`<w:ins\\b[^>]*\\sw:author="${escapedLawyer.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*(?<!/)>[\\s\\S]*?</w:ins>`, 'g');
  const matches = [...afterXml.matchAll(PARAGRAPH)];
  const beforeIds = new Set([...beforeXml.matchAll(/<w:p\b[^>]*\sw14:paraId="([0-9A-Fa-f]+)"/g)].map((m) => m[1].toUpperCase()));
  const idIsNew = (m: RegExpMatchArray): boolean => {
    const id = idOf(m[0]);
    return id !== undefined && !beforeIds.has(id);
  };
  /** All text of the paragraph is typed by the lawyer (inside the lawyer's tracked insertions), and there is some. */
  const textIsOwnInsertion = (p: string): boolean => {
    const own = [...body(p).matchAll(ownInsertion)].map((m) => m[0]);
    const outside = own.reduce((rest, ins) => rest.replace(ins, ''), body(p));
    return own.some((ins) => /<w:t\b/.test(ins)) && !/<w:t\b/.test(outside);
  };
  const beforeText = new Map<string, string>();
  for (const m of beforeXml.matchAll(PARAGRAPH)) {
    const id = idOf(m[0]);
    if (id) beforeText.set(id, textOf(m[0]));
  }
  /**
   * Untracked Enter (own draft): the split gives the OLD paraId to the lower half and a new one to the upper half, so the
   * paragraph typed into has an old id. It counts when its neighbour in the same container has a new id (the other half)
   * and its text is not part of what the paragraph held before (the lower half of a mid-paragraph split is, and stays).
   */
  const isSplitHalf = (index: number): boolean => {
    const m = matches[index];
    const id = idOf(m[0]);
    const text = textOf(m[0]);
    if (!id || text === '' || (beforeText.get(id) ?? '').includes(text)) return false;
    return [index - 1, index + 1].some((i) => i >= 0 && i < matches.length && idIsNew(matches[i]) && sameContainer(m, matches[i]));
  };
  const isNew = (index: number): boolean => idIsNew(matches[index]) || textIsOwnInsertion(matches[index][0]) || isSplitHalf(index);
  const sameContainer = (a: RegExpMatchArray, b: RegExpMatchArray): boolean => {
    const [first, second] = a.index! < b.index! ? [a, b] : [b, a];
    return !CONTAINER_BOUNDARY.test(afterXml.slice(first.index! + first[0].length, second.index!));
  };
  /** The neighbour in one direction: walks through new paragraphs and stops at the first paragraph the hub already holds. */
  const sourceFrom = (index: number, step: 1 | -1, style: string): string | undefined => {
    let at = index;
    for (let i = index + step; i >= 0 && i < matches.length; i += step) {
      if (!sameContainer(matches[at], matches[i])) return undefined;
      at = i;
      const candidate = matches[i];
      if (styleOf(candidate[0], defaultStyleId) === style) {
        const props = runPropsOf(candidate[0]);
        if (props) return props;
      }
      if (!isNew(i)) return undefined;
    }
    return undefined;
  };

  let out = '';
  let cursor = 0;
  matches.forEach((m, index) => {
    if (!isNew(index) || !needsProps(m[0])) return;
    const style = styleOf(m[0], defaultStyleId);
    const rPr = sourceFrom(index, -1, style) ?? sourceFrom(index, 1, style);
    if (!rPr) return;
    const fixed = m[0].replace(/(<w:pPr\b[\s\S]*?<\/w:pPr>)?([\s\S]*)/, (_all, pPr: string | undefined, rest: string) =>
      (pPr ?? '') + rest.replace(/<w:r( [^>]*)?>(?!\s*<w:rPr\b)([\s\S]*?)<\/w:r>/g, (run, attrs: string | undefined, inner: string) =>
        hasText(inner) ? `<w:r${attrs ?? ''}>${rPr}${inner}</w:r>` : run));
    out += afterXml.slice(cursor, m.index!) + fixed;
    cursor = m.index! + m[0].length;
  });
  return cursor === 0 ? afterXml : out + afterXml.slice(cursor);
}

/**
 * The window package with `inheritNewRunFormattingXml` applied to word/document.xml; the same bytes when nothing changes
 * (or when the package cannot be read: the caller's own checks then report that).
 */
export async function inheritNewRunFormatting(before: Uint8Array, windowBytes: Uint8Array, lawyer: string, defaultStyleId = 'Normal'): Promise<Uint8Array> {
  try {
    const [beforeZip, afterZip] = await Promise.all([JSZip.loadAsync(before), JSZip.loadAsync(windowBytes)]);
    const beforeEntry = beforeZip.file('word/document.xml');
    const afterEntry = afterZip.file('word/document.xml');
    if (!beforeEntry || !afterEntry) return windowBytes;
    const beforeXml = decodeXmlBytes(await beforeEntry.async('uint8array'), false);
    const afterXml = decodeXmlBytes(await afterEntry.async('uint8array'), false);
    const next = inheritNewRunFormattingXml(beforeXml, afterXml, lawyer, defaultStyleId);
    if (next === afterXml) return windowBytes;
    afterZip.file('word/document.xml', declaredAsUtf8(next), { date: afterEntry.date, createFolders: false });
    return await afterZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  } catch {
    return windowBytes;
  }
}
