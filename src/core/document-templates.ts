/**
 * TropWord Legal Design v0 — native OOXML `.docx` starter template generator.
 *
 * Generates schema-valid, zero-missing-font `.docx` files for new documents created in
 * `Własny projekt` mode. Never used to overwrite client-supplied templates in `Recenzja umowy`.
 *
 * Design principles adapted from WorldCC Contract Design Pattern Library (Passera / Haapio)
 * and `commercial-legal-pl` (Apache 2.0): disciplined monochrome typography, subtle `#808080`
 * bottom rules on headings, light `#CCCCCC` table borders, and 1:1 metric-matched Word/PDF fonts.
 */
import JSZip from 'jszip';
import { escapeXml } from './xml-text';

export type DocumentTemplateId = 'contract_light' | 'contract_clean' | 'letter' | 'blank';
export type DocumentFontPreset = 'calibri' | 'cambria' | 'times';

export interface DocumentTemplateMeta {
  id: DocumentTemplateId;
  label: string;
  badge: string;
  description: string;
  defaultFileName: string;
}

export interface DocumentFontMeta {
  id: DocumentFontPreset;
  label: string;
  wordFont: string;
  pdfCounterpart: string;
  bodyHalfPts: number;
  heading1HalfPts: number;
  heading2HalfPts: number;
  subtitleHalfPts: number;
  captionHalfPts: number;
  pitchFamily: 'swiss' | 'roman';
  hint: string;
}

export const DOCUMENT_TEMPLATES: readonly DocumentTemplateMeta[] = [
  {
    id: 'contract_light',
    label: 'Umowa B2B — Light Legal Design',
    badge: 'Polecany dla umów',
    description: 'Tabela „Kluczowe warunki”, harmonogram etapów, ramka wyjaśnienia i nagłówki § z linią.',
    defaultFileName: 'Nowa_umowa_B2B.docx',
  },
  {
    id: 'contract_clean',
    label: 'Umowa B2B — Classic-Clean',
    badge: 'Klasyczny układ',
    description: 'Czysta struktura prawnicza bez tabeli podsumowującej: komparycja, § 1–§ 3 z linią i podpisy.',
    defaultFileName: 'Nowa_umowa.docx',
  },
  {
    id: 'letter',
    label: 'Pismo / Wezwanie',
    badge: 'Pismo',
    description: 'Miejscowość i data, blok nadawcy i adresata, tytuł z dolną linią, uporządkowane sekcje i podpis.',
    defaultFileName: 'Nowe_pismo.docx',
  },
  {
    id: 'blank',
    label: 'Pusty dokument',
    badge: 'Od zera',
    description: 'Czysta kartka A4 z kompletem stylów TropWord Legal Design (Tytuł, § Nagłówek, Normalny, Lista).',
    defaultFileName: 'Nowy_dokument.docx',
  },
] as const;

export const DOCUMENT_FONT_PRESETS: readonly DocumentFontMeta[] = [
  {
    id: 'calibri',
    label: 'Calibri',
    wordFont: 'Calibri',
    pdfCounterpart: 'Carlito',
    bodyHalfPts: 22,
    heading1HalfPts: 32,
    heading2HalfPts: 24,
    subtitleHalfPts: 22,
    captionHalfPts: 19,
    pitchFamily: 'swiss',
    hint: '11 pt · Nowoczesny B2B',
  },
  {
    id: 'cambria',
    label: 'Cambria',
    wordFont: 'Cambria',
    pdfCounterpart: 'Caladea',
    bodyHalfPts: 22,
    heading1HalfPts: 32,
    heading2HalfPts: 24,
    subtitleHalfPts: 22,
    captionHalfPts: 19,
    pitchFamily: 'roman',
    hint: '11 pt · Szeryf (Trop)',
  },
  {
    id: 'times',
    label: 'Times New Roman',
    wordFont: 'Times New Roman',
    pdfCounterpart: 'Tinos',
    bodyHalfPts: 24,
    heading1HalfPts: 30,
    heading2HalfPts: 24,
    subtitleHalfPts: 22,
    captionHalfPts: 20,
    pitchFamily: 'roman',
    hint: '12 pt · Klasyczny / Sądowy',
  },
] as const;

export function getFontPresetMeta(preset: DocumentFontPreset = 'calibri'): DocumentFontMeta {
  return DOCUMENT_FONT_PRESETS.find((f) => f.id === preset) ?? DOCUMENT_FONT_PRESETS[0];
}

export function getTemplateMeta(id: DocumentTemplateId = 'contract_light'): DocumentTemplateMeta {
  return DOCUMENT_TEMPLATES.find((t) => t.id === id) ?? DOCUMENT_TEMPLATES[0];
}

export interface GenerateTemplateOptions {
  template: DocumentTemplateId;
  fontPreset?: DocumentFontPreset;
  author?: string;
  title?: string;
}

class ParaIdSeq {
  private n = 1;
  next(): string {
    const id = (0x10000000 + this.n).toString(16).toUpperCase().padStart(8, '0');
    this.n += 1;
    return id;
  }
}

interface RunSpec {
  text: string;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  sizeHalfPts?: number;
}

function renderRun(run: RunSpec): string {
  const rPrParts: string[] = [];
  if (run.bold) rPrParts.push('<w:b/>');
  if (run.italic) rPrParts.push('<w:i/>');
  if (run.color) rPrParts.push(`<w:color w:val="${run.color}"/>`);
  if (run.sizeHalfPts !== undefined) {
    rPrParts.push(`<w:sz w:val="${run.sizeHalfPts}"/><w:szCs w:val="${run.sizeHalfPts}"/>`);
  }
  const rPr = rPrParts.length > 0 ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
  const needsPreserve = /^\s|\s$|\s{2,}/.test(run.text);
  const spaceAttr = needsPreserve ? ' xml:space="preserve"' : '';
  return `<w:r>${rPr}<w:t${spaceAttr}>${escapeXml(run.text)}</w:t></w:r>`;
}

interface ParaSpec {
  style?: 'Normal' | 'Heading1' | 'Heading2' | 'Subtitle' | 'ListParagraph';
  jc?: 'left' | 'right' | 'center' | 'both';
  spaceBefore?: number;
  spaceAfter?: number;
  keepNext?: boolean;
  topBorder?: boolean;
  runs: RunSpec[];
}

function renderPara(seq: ParaIdSeq, spec: ParaSpec): string {
  const id = seq.next();
  const pPrParts: string[] = [];
  if (spec.style && spec.style !== 'Normal') {
    pPrParts.push(`<w:pStyle w:val="${spec.style}"/>`);
  }
  if (spec.keepNext) pPrParts.push('<w:keepNext/>');
  if (spec.topBorder) {
    pPrParts.push('<w:pBdr><w:top w:val="single" w:sz="4" w:space="6" w:color="808080"/></w:pBdr>');
  }
  if (spec.spaceBefore !== undefined || spec.spaceAfter !== undefined) {
    const attrs: string[] = [];
    if (spec.spaceBefore !== undefined) attrs.push(`w:before="${spec.spaceBefore}"`);
    if (spec.spaceAfter !== undefined) attrs.push(`w:after="${spec.spaceAfter}"`);
    pPrParts.push(`<w:spacing ${attrs.join(' ')}/>`);
  }
  if (spec.jc) pPrParts.push(`<w:jc w:val="${spec.jc}"/>`);
  const pPr = pPrParts.length > 0 ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : '';
  const runsXml = spec.runs.map(renderRun).join('');
  return `    <w:p w14:paraId="${id}" w14:textId="${id}">${pPr}${runsXml}</w:p>`;
}

interface TableCellSpec {
  widthTwips: number;
  shading?: string;
  paragraphs: ParaSpec[];
  vAlign?: 'top' | 'center';
}

interface TableSpec {
  colWidths: number[];
  borderStyle: 'light' | 'none' | 'explainer';
  rows: Array<{ header?: boolean; cells: TableCellSpec[] }>;
}

function renderTable(seq: ParaIdSeq, spec: TableSpec): string {
  const totalWidth = spec.colWidths.reduce((sum, w) => sum + w, 0);
  let bordersXml: string;
  if (spec.borderStyle === 'none') {
    bordersXml =
      '<w:tblBorders>' +
      '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '</w:tblBorders>';
  } else if (spec.borderStyle === 'explainer') {
    bordersXml =
      '<w:tblBorders>' +
      '<w:top w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>' +
      '<w:left w:val="single" w:sz="18" w:space="0" w:color="808080"/>' +
      '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>' +
      '<w:right w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>' +
      '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '</w:tblBorders>';
  } else {
    // TropWord Legal Design v0: subtle monochrome #CCCCCC 0.5pt borders
    bordersXml =
      '<w:tblBorders>' +
      '<w:top w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>' +
      '<w:left w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>' +
      '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>' +
      '<w:right w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>' +
      '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>' +
      '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>' +
      '</w:tblBorders>';
  }

  const cellMargin =
    spec.borderStyle === 'none'
      ? '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>'
      : '<w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:left w:w="130" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:right w:w="130" w:type="dxa"/></w:tblCellMar>';

  const gridCols = spec.colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
  const rowsXml = spec.rows
    .map((row) => {
      const trPr = row.header ? '<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>' : '<w:trPr><w:cantSplit/></w:trPr>';
      const cellsXml = row.cells
        .map((cell) => {
          const shd = cell.shading ? `<w:shd w:val="clear" w:color="auto" w:fill="${cell.shading}"/>` : '';
          const vAlign = cell.vAlign ? `<w:vAlign w:val="${cell.vAlign}"/>` : '';
          const pXml = cell.paragraphs.map((p) => renderPara(seq, p)).join('\n');
          return `        <w:tc><w:tcPr><w:tcW w:w="${cell.widthTwips}" w:type="dxa"/>${shd}${vAlign}</w:tcPr>\n${pXml}\n        </w:tc>`;
        })
        .join('\n');
      return `      <w:tr>${trPr}\n${cellsXml}\n      </w:tr>`;
    })
    .join('\n');

  return (
    `    <w:tbl>\n` +
    `      <w:tblPr><w:tblW w:w="${totalWidth}" w:type="dxa"/><w:tblLayout w:type="fixed"/>${bordersXml}${cellMargin}</w:tblPr>\n` +
    `      <w:tblGrid>${gridCols}</w:tblGrid>\n` +
    `${rowsXml}\n` +
    `    </w:tbl>`
  );
}

function buildStylesXml(font: DocumentFontMeta): string {
  const f = escapeXml(font.wordFont);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>
        <w:color w:val="242424"/>
        <w:sz w:val="${font.bodyHalfPts}"/>
        <w:szCs w:val="${font.bodyHalfPts}"/>
        <w:lang w:val="pl-PL"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="120" w:line="300" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:spacing w:after="120" w:line="300" w:lineRule="auto"/>
      <w:jc w:val="both"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>
      <w:color w:val="242424"/>
      <w:sz w:val="${font.bodyHalfPts}"/>
      <w:szCs w:val="${font.bodyHalfPts}"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:pBdr>
        <w:bottom w:val="single" w:sz="8" w:space="6" w:color="808080"/>
      </w:pBdr>
      <w:spacing w:before="0" w:after="160" w:line="276" w:lineRule="auto"/>
      <w:jc w:val="left"/>
      <w:outlineLvl w:val="0"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>
      <w:b/>
      <w:color w:val="1E1E1E"/>
      <w:sz w:val="${font.heading1HalfPts}"/>
      <w:szCs w:val="${font.heading1HalfPts}"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:pBdr>
        <w:bottom w:val="single" w:sz="6" w:space="4" w:color="808080"/>
      </w:pBdr>
      <w:spacing w:before="240" w:after="120" w:line="276" w:lineRule="auto"/>
      <w:jc w:val="left"/>
      <w:outlineLvl w:val="1"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>
      <w:b/>
      <w:color w:val="1E1E1E"/>
      <w:sz w:val="${font.heading2HalfPts}"/>
      <w:szCs w:val="${font.heading2HalfPts}"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle">
    <w:name w:val="Subtitle"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:spacing w:before="0" w:after="200" w:line="276" w:lineRule="auto"/>
      <w:jc w:val="left"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>
      <w:color w:val="5D5D5D"/>
      <w:sz w:val="${font.subtitleHalfPts}"/>
      <w:szCs w:val="${font.subtitleHalfPts}"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph">
    <w:name w:val="List Paragraph"/>
    <w:basedOn w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:spacing w:after="100" w:line="300" w:lineRule="auto"/>
      <w:ind w:left="425" w:hanging="283"/>
      <w:jc w:val="both"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>
      <w:color w:val="242424"/>
      <w:sz w:val="${font.bodyHalfPts}"/>
      <w:szCs w:val="${font.bodyHalfPts}"/>
    </w:rPr>
  </w:style>
</w:styles>`;
}

function buildFontTableXml(font: DocumentFontMeta): string {
  const f = escapeXml(font.wordFont);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:font w:name="${f}">
    <w:charset w:val="EE"/>
    <w:family w:val="${font.pitchFamily}"/>
    <w:pitch w:val="variable"/>
  </w:font>
</w:fonts>`;
}

function buildBodyBlocks(template: DocumentTemplateId, font: DocumentFontMeta, author: string): string[] {
  const seq = new ParaIdSeq();
  // Printable width for A4 (11906) minus 2×2.5cm margins (2×1417) = 9072 twips
  const CONTENT_W = 9072;

  if (template === 'blank') {
    return [renderPara(seq, { style: 'Normal', runs: [{ text: '' }] })];
  }

  if (template === 'letter') {
    return [
      renderPara(seq, {
        style: 'Normal',
        jc: 'right',
        spaceAfter: 200,
        runs: [{ text: '[Miejscowość], dnia [dd.mm.rrrr] r.' }],
      }),
      renderTable(seq, {
        colWidths: [4536, 4536],
        borderStyle: 'none',
        rows: [
          {
            cells: [
              {
                widthTwips: 4536,
                paragraphs: [
                  { style: 'Normal', jc: 'left', spaceAfter: 40, runs: [{ text: 'Nadawca:', bold: true, color: '5D5D5D', sizeHalfPts: font.captionHalfPts }] },
                  { style: 'Normal', jc: 'left', spaceAfter: 40, runs: [{ text: '[Nazwa kancelarii / imię i nazwisko]', bold: true }] },
                  { style: 'Normal', jc: 'left', spaceAfter: 40, runs: [{ text: '[Ulica i numer, kod i miejscowość]' }] },
                  { style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: '[E-mail / telefon]' }] },
                ],
              },
              {
                widthTwips: 4536,
                paragraphs: [
                  { style: 'Normal', jc: 'left', spaceAfter: 40, runs: [{ text: 'Adresat:', bold: true, color: '5D5D5D', sizeHalfPts: font.captionHalfPts }] },
                  { style: 'Normal', jc: 'left', spaceAfter: 40, runs: [{ text: '[Nazwa firmy / imię i nazwisko]', bold: true }] },
                  { style: 'Normal', jc: 'left', spaceAfter: 40, runs: [{ text: '[Ulica i numer, kod i miejscowość]' }] },
                  { style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: '[KRS / NIP — opcjonalnie]' }] },
                ],
              },
            ],
          },
        ],
      }),
      renderPara(seq, { style: 'Normal', spaceBefore: 160, spaceAfter: 80, runs: [{ text: '' }] }),
      renderPara(seq, {
        style: 'Heading1',
        runs: [{ text: 'WEZWANIE DO [OKREŚLENIE ŻĄDANIA]' }],
      }),
      renderPara(seq, {
        style: 'Subtitle',
        runs: [{ text: 'Dotyczy: [krótkie oznaczenie sprawy / umowy / sygnatury]' }],
      }),
      renderPara(seq, {
        style: 'Heading2',
        runs: [{ text: '§ 1. Stan faktyczny' }],
      }),
      renderPara(seq, {
        style: 'Normal',
        runs: [
          { text: 'Niniejszym wzywam Państwa do ' },
          { text: '[konkretna czynność lub świadczenie]', bold: true },
          { text: ' w związku z ' },
          { text: '[wskazanie umowy lub zdarzenia z dnia dd.mm.rrrr r.]' },
          { text: '. Pomimo upływu umówionego terminu świadczenie nie zostało dotychczas wykonane.' },
        ],
      }),
      renderPara(seq, {
        style: 'Heading2',
        runs: [{ text: '§ 2. Żądanie i termin wykonania' }],
      }),
      renderPara(seq, {
        style: 'Normal',
        runs: [
          { text: 'Proszę o wykonanie powyższego obowiązku w terminie ' },
          { text: '7 dni kalendarzowych', bold: true },
          { text: ' od dnia doręczenia niniejszego pisma, poprzez [wskazanie kanału doręczenia / numeru rachunku bankowego]. W przypadku bezskutecznego upływu wyznaczonego terminu zastrzegam prawo do skierowania sprawy na drogę postępowania sądowego.' },
        ],
      }),
      renderPara(seq, {
        style: 'Normal',
        jc: 'right',
        spaceBefore: 320,
        spaceAfter: 60,
        runs: [{ text: 'Z poważaniem,' }],
      }),
      renderPara(seq, {
        style: 'Normal',
        jc: 'right',
        spaceAfter: 0,
        runs: [{ text: author || '[Imię i nazwisko, tytuł zawodowy]', bold: true }],
      }),
    ];
  }

  const signatureBlock = renderTable(seq, {
    colWidths: [4536, 4536],
    borderStyle: 'none',
    rows: [
      {
        cells: [
          {
            widthTwips: 4536,
            paragraphs: [
              { style: 'Normal', jc: 'left', spaceBefore: 360, spaceAfter: 0, topBorder: true, runs: [{ text: 'Zamawiający', bold: true }] },
            ],
          },
          {
            widthTwips: 4536,
            paragraphs: [
              { style: 'Normal', jc: 'left', spaceBefore: 360, spaceAfter: 0, topBorder: true, runs: [{ text: 'Wykonawca', bold: true }] },
            ],
          },
        ],
      },
    ],
  });

  if (template === 'contract_clean') {
    return [
      renderPara(seq, {
        style: 'Heading1',
        runs: [{ text: 'UMOWA O ŚWIADCZENIE USŁUG' }],
      }),
      renderPara(seq, {
        style: 'Subtitle',
        runs: [{ text: 'Projekt umowy B2B · standard classic-clean' }],
      }),
      renderPara(seq, {
        style: 'Normal',
        runs: [
          { text: 'zawarta w dniu ' },
          { text: '[dd.mm.rrrr] r.', bold: true },
          { text: ' w [miejscowość] pomiędzy:' },
        ],
      }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '1. ' },
          { text: '[Nazwa Zamawiającego sp. z o.o.]', bold: true },
          { text: ' z siedzibą w [miejscowość], KRS [numer], NIP [numer], reprezentowaną przez [imię i nazwisko], zwaną dalej „Zamawiającym”, oraz' },
        ],
      }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '2. ' },
          { text: '[Nazwa Wykonawcy sp. z o.o.]', bold: true },
          { text: ' z siedzibą w [miejscowość], KRS [numer], NIP [numer], reprezentowaną przez [imię i nazwisko], zwaną dalej „Wykonawcą”.' },
        ],
      }),
      renderPara(seq, { style: 'Heading2', runs: [{ text: '§ 1. Przedmiot Umowy' }] }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '1. Wykonawca zobowiązuje się do świadczenia na rzecz Zamawiającego usług określonych w Załączniku nr 1 („Usługi”), w terminach ustalonych w § 2.' },
        ],
      }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '2. Wykonawca przekazuje rezultaty Usług w formie dokumentowej (e-mail) lub w uzgodnionym repozytorium projektowym.' },
        ],
      }),
      renderPara(seq, { style: 'Heading2', runs: [{ text: '§ 2. Wynagrodzenie i terminy' }] }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '1. Z tytułu należytego wykonania Usług Zamawiający zapłaci Wykonawcy wynagrodzenie w wysokości ' },
          { text: '[kwota] zł netto', bold: true },
          { text: ' (słownie: [kwota słownie]), powiększone o należny podatek VAT.' },
        ],
      }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '2. Wynagrodzenie jest płatne przelewem na rachunek bankowy Wykonawcy w terminie ' },
          { text: '14 dni kalendarzowych', bold: true },
          { text: ' od dnia doręczenia prawidłowo wystawionej faktury VAT.' },
        ],
      }),
      renderPara(seq, { style: 'Heading2', runs: [{ text: '§ 3. Postanowienia końcowe' }] }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '1. Wszelkie zmiany Umowy wymagają formy pisemnej lub dokumentowej pod rygorem nieważności.' },
        ],
      }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '2. W sprawach nieuregulowanych Umową stosuje się przepisy Kodeksu cywilnego. Spory rozstrzyga sąd właściwy dla siedziby [Strony].' },
        ],
      }),
      signatureBlock,
      renderPara(seq, { style: 'Normal', spaceAfter: 0, runs: [{ text: '' }] }),
    ];
  }

  // Default: `contract_light` (Umowa B2B — Light Legal Design)
  const keyTermsRows: Array<[string, string]> = [
    ['Strony', 'Zamawiający: [Nazwa] · Wykonawca: [Nazwa]'],
    ['Przedmiot', '[Krótki opis usług / wdrożenia w 1 zdaniu]'],
    ['Wynagrodzenie', '[Kwota] zł netto (rozliczenie etapowe wg § 2)'],
    ['Czas trwania', 'Od [dd.mm.rrrr] r. do [dd.mm.rrrr] r. (lub czas nieoznaczony)'],
    ['Terminy płatności', '14 dni kalendarzowych od doręczenia faktury po odbiorze etapu'],
    ['Sąd właściwy', 'Sąd właściwy dla siedziby [miejscowość]'],
  ];

  const keyTermsTable = renderTable(seq, {
    colWidths: [2600, CONTENT_W - 2600],
    borderStyle: 'light',
    rows: [
      {
        header: true,
        cells: [
          {
            widthTwips: 2600,
            shading: 'F5F5F5',
            paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Kluczowe warunki', bold: true }] }],
          },
          {
            widthTwips: CONTENT_W - 2600,
            shading: 'F5F5F5',
            paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Ustalenie (podsumowanie)', bold: true }] }],
          },
        ],
      },
      ...keyTermsRows.map(([label, val]) => ({
        cells: [
          {
            widthTwips: 2600,
            shading: 'FAFAFA',
            paragraphs: [{ style: 'Normal' as const, jc: 'left' as const, spaceAfter: 0, runs: [{ text: label, bold: true }] }],
          },
          {
            widthTwips: CONTENT_W - 2600,
            paragraphs: [{ style: 'Normal' as const, jc: 'left' as const, spaceAfter: 0, runs: [{ text: val }] }],
          },
        ],
      })),
    ],
  });

  const scheduleTable = renderTable(seq, {
    colWidths: [1600, 4472, 3000],
    borderStyle: 'light',
    rows: [
      {
        header: true,
        cells: [
          {
            widthTwips: 1600,
            shading: 'F5F5F5',
            paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Etap', bold: true }] }],
          },
          {
            widthTwips: 4472,
            shading: 'F5F5F5',
            paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Zakres prac i rezultat', bold: true }] }],
          },
          {
            widthTwips: 3000,
            shading: 'F5F5F5',
            paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Termin / wynagrodzenie', bold: true }] }],
          },
        ],
      },
      {
        cells: [
          { widthTwips: 1600, paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Etap 1', bold: true }] }] },
          { widthTwips: 4472, paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Analiza i specyfikacja wymagań' }] }] },
          { widthTwips: 3000, paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: '[dd.mm.rrrr] r. · [kwota] zł netto' }] }] },
        ],
      },
      {
        cells: [
          { widthTwips: 1600, paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Etap 2', bold: true }] }] },
          { widthTwips: 4472, paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: 'Realizacja, testy i wdrożenie produkcyjne' }] }] },
          { widthTwips: 3000, paragraphs: [{ style: 'Normal', jc: 'left', spaceAfter: 0, runs: [{ text: '[dd.mm.rrrr] r. · [kwota] zł netto' }] }] },
        ],
      },
    ],
  });

  const explainerBox = renderTable(seq, {
    colWidths: [CONTENT_W],
    borderStyle: 'explainer',
    rows: [
      {
        cells: [
          {
            widthTwips: CONTENT_W,
            shading: 'FAFAFA',
            paragraphs: [
              {
                style: 'Normal',
                jc: 'left',
                spaceAfter: 40,
                runs: [{ text: 'Wyjaśnienie (charakter informacyjny):', bold: true, italic: true, color: '5D5D5D', sizeHalfPts: font.captionHalfPts }],
              },
              {
                style: 'Normal',
                jc: 'left',
                spaceAfter: 0,
                runs: [{
                  text: 'Każdy etap kończy się krótkim protokołem odbioru potwierdzonym mailowo. Termin płatności biegnie od doręczenia faktury po odbiorze danego etapu.',
                  italic: true,
                  color: '5D5D5D',
                  sizeHalfPts: font.captionHalfPts,
                }],
              },
            ],
          },
        ],
      },
    ],
  });

  return [
    renderPara(seq, {
      style: 'Heading1',
      runs: [{ text: 'UMOWA O ŚWIADCZENIE USŁUG' }],
    }),
    renderPara(seq, {
      style: 'Subtitle',
      runs: [{ text: 'Umowa B2B · układ przejrzysty (light legal design)' }],
    }),
    keyTermsTable,
    renderPara(seq, {
      style: 'Normal',
      jc: 'left',
      spaceBefore: 60,
      spaceAfter: 180,
      runs: [{
        text: 'Powyższa tabela ma charakter wyłącznie informacyjny. Wiążąca dla Stron jest treść paragrafów poniżej.',
        italic: true,
        color: '5D5D5D',
        sizeHalfPts: font.captionHalfPts,
      }],
    }),
    renderPara(seq, {
      style: 'Normal',
      runs: [
        { text: 'Umowa zawarta w dniu ' },
        { text: '[dd.mm.rrrr] r.', bold: true },
        { text: ' w [miejscowość] pomiędzy:' },
      ],
    }),
    renderPara(seq, {
      style: 'ListParagraph',
      runs: [
        { text: '1. ' },
        { text: '[Nazwa Zamawiającego sp. z o.o.]', bold: true },
        { text: ' z siedzibą w [miejscowość], KRS [numer], NIP [numer], reprezentowaną przez [imię i nazwisko], zwaną dalej „Zamawiającym”, oraz' },
      ],
    }),
    renderPara(seq, {
      style: 'ListParagraph',
      runs: [
        { text: '2. ' },
        { text: '[Nazwa Wykonawcy sp. z o.o.]', bold: true },
        { text: ' z siedzibą w [miejscowość], KRS [numer], NIP [numer], reprezentowaną przez [imię i nazwisko], zwaną dalej „Wykonawcą”.' },
      ],
    }),
    renderPara(seq, { style: 'Heading2', runs: [{ text: '§ 1. Przedmiot Umowy' }] }),
    renderPara(seq, {
      style: 'ListParagraph',
      runs: [
        { text: '1. Wykonawca zobowiązuje się do wykonania na rzecz Zamawiającego usług określonych w Załączniku nr 1 („Usługi”) zgodnie z harmonogramem z § 2.' },
      ],
    }),
    renderPara(seq, {
      style: 'ListParagraph',
        runs: [
          { text: '2. Zamawiający zgłasza uwagi do przekazanego etapu w terminie ' },
          { text: '5 dni roboczych', bold: true },
          { text: ' od dnia doręczenia rezultatu na adres e-mail wskazany w § 3.' },
        ],
      }),
      renderPara(seq, { style: 'Heading2', runs: [{ text: '§ 2. Harmonogram i wynagrodzenie' }] }),
      renderPara(seq, {
        style: 'ListParagraph',
        runs: [
          { text: '1. Łączne wynagrodzenie ryczałtowe Wykonawcy wynosi ' },
          { text: '[kwota] zł netto', bold: true },
          { text: ' (słownie: [kwota słownie]), płatne w transzach po odbiorze poszczególnych etapów:' },
        ],
    }),
    scheduleTable,
    renderPara(seq, { style: 'Normal', spaceBefore: 100, spaceAfter: 80, runs: [{ text: '' }] }),
    explainerBox,
    renderPara(seq, { style: 'Heading2', runs: [{ text: '§ 3. Postanowienia końcowe' }] }),
    renderPara(seq, {
      style: 'ListParagraph',
      runs: [
        { text: '1. Zmiany Umowy wymagają formy pisemnej lub dokumentowej (e-mail z potwierdzeniem odbioru) pod rygorem nieważności.' },
      ],
    }),
    renderPara(seq, {
      style: 'ListParagraph',
      runs: [
        { text: '2. W sprawach nieuregulowanych Umową stosuje się przepisy Kodeksu cywilnego. Spory rozstrzyga sąd właściwy dla siedziby [Strony].' },
      ],
    }),
    signatureBlock,
    renderPara(seq, { style: 'Normal', spaceAfter: 0, runs: [{ text: '' }] }),
  ];
}

export async function generateTemplateDocxBuffer(options: GenerateTemplateOptions): Promise<Uint8Array> {
  const font = getFontPresetMeta(options.fontPreset);
  const tplMeta = getTemplateMeta(options.template);
  const author = (options.author || 'TropWord').trim();
  const title = (options.title || tplMeta.label).trim();
  const nowIso = new Date().toISOString();

  const bodyBlocks = buildBodyBlocks(options.template, font, author);

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">
  <w:body>
${bodyBlocks.join('\n')}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
  <Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/>
</Relationships>`;

  const settingsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:defaultTabStop w:val="708"/>
  <w:themeFontLang w:val="pl-PL"/>
</w:settings>`;

  const peopleXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:person w15:author="${escapeXml(author)}"/>
</w15:people>`;

  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${escapeXml(title)}</dc:title>
  <dc:creator>${escapeXml(author)}</dc:creator>
  <cp:lastModifiedBy>${escapeXml(author)}</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>
</cp:coreProperties>`;

  const appXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>TropWord</Application>
</Properties>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/_rels/document.xml.rels', docRelsXml);
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', buildStylesXml(font));
  zip.file('word/settings.xml', settingsXml);
  zip.file('word/fontTable.xml', buildFontTableXml(font));
  zip.file('word/people.xml', peopleXml);
  zip.file('docProps/core.xml', coreXml);
  zip.file('docProps/app.xml', appXml);

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
