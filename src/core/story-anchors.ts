import JSZip from 'jszip';
import { xmlPartNames } from './xml-parts';
import { decodeXmlBytes, decodeTextContent } from './xml-text';
import { flattenScoped, isWordElement, scopedAttribute, scopeXml, wordNamespaces, type ScopedElement } from './xml-scope';
import { w14ParaIdOf, w14Prefixes } from './para-ids';
import { normalizeStoryParaIdHex } from './stable-para-ids';

/**
 * R4h C: the paragraphs of headers, footers, footnotes and endnotes as anchors. `inspect_document` lists them (additive field
 * `storyAnchors`) with the part they are in, so that the text of those parts can be read and quoted. They are read-only here:
 * `propose_edit`, `propose_insert_paragraph` and `propose_comment` on such an anchor are refused with a sentence that names the
 * part and says what the engine does not do (see storyAnchorRefusal).
 */
export interface StoryAnchor {
  /** `header1_p_001`, `footer2_p_001`, `footnotes_n2_p_001`, `endnotes_n2_p_001`: the part, the note, the paragraph in it. */
  anchorId: string;
  /** The package part the paragraph is in (`word/header1.xml`). */
  partName: string;
  kind: 'header' | 'footer' | 'footnote' | 'endnote';
  /** The words the lawyer reads for the place: `Nagłówek 1`, `Stopka 1`, `Przypis 2`. */
  locationLabel: string;
  visibleText: string;
}

const storyPart = /^word\/((header|footer)[^/]*|footnotes|endnotes)\.xml$/i;
const pad = (n: number) => String(n).padStart(3, '0');

function paragraphText(xml: string, paragraph: ScopedElement): string {
  let text = '';
  const walk = (element: ScopedElement) => {
    for (const child of element.children) {
      if (isWordElement(child, 'p')) continue;
      if (isWordElement(child, 't')) text += decodeTextContent(xml.slice(child.span.openEnd, child.span.closeStart).replace(/<[^>]+>/g, ''));
      else if (isWordElement(child, 'tab')) text += '\t';
      else walk(child);
    }
  };
  walk(paragraph);
  return text;
}

export async function listStoryAnchors(bytes: Uint8Array | ArrayBuffer | Buffer): Promise<StoryAnchor[]> {
  const zip = await JSZip.loadAsync(bytes);
  const anchors: StoryAnchor[] = [];
  for (const partName of (await xmlPartNames(zip)).filter((name) => storyPart.test(name)).sort()) {
    const xml = decodeXmlBytes(await zip.file(partName)!.async('uint8array'), false);
    const stem = partName.replace(/^word\//, '').replace(/\.xml$/i, '').toLowerCase();
    const number = stem.match(/\d+$/)?.[0];
    const roots = scopeXml(xml);
    if (/^(footnotes|endnotes)$/.test(stem)) {
      const kind = stem === 'footnotes' ? 'footnote' : 'endnote';
      for (const note of flattenScoped(roots).filter((element) => isWordElement(element, kind))) {
        if (scopedAttribute(note, wordNamespaces, 'type')) continue; // the separators are not notes
        const id = scopedAttribute(note, wordNamespaces, 'id') ?? '';
        flattenScoped(note.children).filter((element) => isWordElement(element, 'p')).forEach((paragraph, index) => {
          anchors.push({
            anchorId: `${stem}_n${id}_p_${pad(index + 1)}`, partName, kind, locationLabel: `${kind === 'footnote' ? 'Przypis' : 'Przypis końcowy'} ${id}`,
            visibleText: paragraphText(xml, paragraph),
          });
        });
      }
      continue;
    }
    const kind = stem.startsWith('header') ? 'header' : 'footer';
    flattenScoped(roots).filter((element) => isWordElement(element, 'p')).forEach((paragraph, index) => {
      anchors.push({
        anchorId: `${stem}_p_${pad(index + 1)}`, partName, kind, locationLabel: `${kind === 'header' ? 'Nagłówek' : 'Stopka'} ${number ?? partName}`,
        visibleText: paragraphText(xml, paragraph),
      });
    });
  }
  return anchors;
}

/**
 * D17: looks up a `pid_<8 hex>` stable id among paragraphs of headers, footers, footnotes and endnotes.
 * Returns the matching StoryAnchor when the package has a paragraph carrying that `w14:paraId` in a story part,
 * or null otherwise. Reads `w14:paraId` strictly by namespace URI (R2g).
 */
export async function findStoryAnchorByParaId(
  bytes: Uint8Array | ArrayBuffer | Buffer,
  wantedStableId: string,
): Promise<StoryAnchor | null> {
  const zip = await JSZip.loadAsync(bytes);
  for (const partName of (await xmlPartNames(zip)).filter((name) => storyPart.test(name)).sort()) {
    const xml = decodeXmlBytes(await zip.file(partName)!.async('uint8array'), false);
    const prefixes = w14Prefixes(xml);
    if (prefixes.size === 0) continue;
    const stem = partName.replace(/^word\//, '').replace(/\.xml$/i, '').toLowerCase();
    const number = stem.match(/\d+$/)?.[0];
    const roots = scopeXml(xml);
    if (/^(footnotes|endnotes)$/.test(stem)) {
      const kind = stem === 'footnotes' ? 'footnote' : 'endnote';
      for (const note of flattenScoped(roots).filter((element) => isWordElement(element, kind))) {
        if (scopedAttribute(note, wordNamespaces, 'type')) continue;
        const id = scopedAttribute(note, wordNamespaces, 'id') ?? '';
        const paragraphs = flattenScoped(note.children).filter((element) => isWordElement(element, 'p'));
        for (let index = 0; index < paragraphs.length; index += 1) {
          const paragraph = paragraphs[index]!;
          const rawId = w14ParaIdOf(xml.slice(paragraph.span.start, paragraph.span.openEnd), prefixes);
          if (normalizeStoryParaIdHex(rawId) === wantedStableId) {
            return {
              anchorId: `${stem}_n${id}_p_${pad(index + 1)}`,
              partName,
              kind,
              locationLabel: `${kind === 'footnote' ? 'Przypis' : 'Przypis końcowy'} ${id}`,
              visibleText: paragraphText(xml, paragraph),
            };
          }
        }
      }
      continue;
    }
    const kind = stem.startsWith('header') ? 'header' : 'footer';
    const paragraphs = flattenScoped(roots).filter((element) => isWordElement(element, 'p'));
    for (let index = 0; index < paragraphs.length; index += 1) {
      const paragraph = paragraphs[index]!;
      const rawId = w14ParaIdOf(xml.slice(paragraph.span.start, paragraph.span.openEnd), prefixes);
      if (normalizeStoryParaIdHex(rawId) === wantedStableId) {
        return {
          anchorId: `${stem}_p_${pad(index + 1)}`,
          partName,
          kind,
          locationLabel: `${kind === 'header' ? 'Nagłówek' : 'Stopka'} ${number ?? partName}`,
          visibleText: paragraphText(xml, paragraph),
        };
      }
    }
  }
  return null;
}

/**
 * The sentence for a proposal on a story anchor, or null when the anchor is not one. It says what was checked (the part the
 * anchor is in), what the engine does not do, and that the document did not change.
 */
export function storyAnchorRefusal(
  anchors: readonly StoryAnchor[],
  anchorId: string,
  tool: 'propose_edit' | 'propose_insert_paragraph' | 'propose_comment',
  engine: string,
): string | null {
  const anchor = anchors.find((candidate) => candidate.anchorId === anchorId);
  if (!anchor) return null;
  const where = `${anchor.locationLabel} (część ${anchor.partName})`;
  if (tool === 'propose_comment') {
    return anchor.kind === 'header' || anchor.kind === 'footer'
      ? `nie zastosowano: kotwica ${anchorId} leży w części ${where}. Word nie przyjmuje komentarzy w nagłówkach i stopkach; skomentuj treść główną i wskaż w komentarzu, że chodzi o ${anchor.locationLabel}. Dokument się nie zmienił.`
      : `nie zastosowano: kotwica ${anchorId} leży w części ${where}. Silnik ${engine} nie wstawia komentarzy do przypisów (sprawdzono tylko nazwę części kotwicy); skomentuj treść główną i wskaż w komentarzu ${anchor.locationLabel}. Dokument się nie zmienił.`;
  }
  return `nie zastosowano: kotwica ${anchorId} leży w części ${where}. Silnik ${engine} czyta tekst tej części (inspect_document, pole storyAnchors), ale nie zapisuje w niej zmian (sprawdzono tylko nazwę części kotwicy); zaproponuj zmianę w komentarzu do treści głównej albo wprowadź ją ręcznie w pliku. Dokument się nie zmienił.`;
}
