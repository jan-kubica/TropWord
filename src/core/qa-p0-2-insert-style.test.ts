/**
 * QA P0-2: propose_insert_paragraph with style "Normal" right after a heading (or any differently styled paragraph)
 * must create a real Normal paragraph (the template's default paragraph style), never silently inherit Heading1 or
 * Heading2. The chain Heading1 -> Normal -> Heading2 -> Normal must apply in review and draft mode, both in the middle
 * of the document and at its end (where folio carries the final paragraph mark), on a real fixture and on a synthetic
 * document whose default paragraph style id is not "Normal". Synthetic data only.
 */
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { LexDocxHubService } from '../hub/hub-service';
import { buildDeterministicDocx } from '../../tests/helpers/r-tc-fixtures';

const LAWYER = 'r.pr. Jan Kowalski';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const CHAIN = [
  ['Heading1', 'Rozdział pierwszy'],
  ['Normal', 'Treść rozdziału pierwszego.'],
  ['Heading2', 'Podrozdział drugi'],
  ['Normal', 'Treść podrozdziału drugiego.'],
] as const;

/** Synthetic document whose default paragraph style is "Standard" (localized template, no "Normal" id). */
async function syntheticDocx(): Promise<Buffer> {
  const para = (id: string, text: string, style?: string) =>
    `<w:p w14:paraId="${id}" w14:textId="77777777">${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const body = [
    para('10000001', 'Umowa o świadczenie usług', 'Heading1'),
    para('10000002', 'Strony zawierają umowę na czas nieokreślony.'),
    para('10000003', 'Wynagrodzenie', 'Heading2'),
    para('10000004', 'Wynagrodzenie płatne jest miesięcznie.'),
  ].join('');
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">`
    + '<w:style w:type="paragraph" w:default="1" w:styleId="Standard"><w:name w:val="Normal"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Standard"/><w:qFormat/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Standard"/><w:qFormat/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>'
    + '</w:styles>';
  return buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
      'word/styles.xml': styles,
    },
  });
}

async function open(t: TestContext, bytes: Buffer, mode: 'review' | 'draft') {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-p02-'));
  fs.writeFileSync(path.join(dir, 'umowa.docx'), bytes);
  const hub = new LexDocxHubService(dir, LAWYER, 'folio', { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });
  const opened = await hub.openDocument('umowa.docx', mode);
  return { hub, docId: opened.docId, workingPath: opened.model.workingPath };
}

/** The current w:pStyle of the paragraph that contains `text` (undefined: no explicit style). */
function styleOfParagraphWith(xml: string, text: string): string | undefined {
  const at = xml.indexOf(text);
  assert.ok(at >= 0, `paragraph "${text}" is in word/document.xml`);
  const start = xml.lastIndexOf('<w:p ', at) >= xml.lastIndexOf('<w:p>', at) ? xml.lastIndexOf('<w:p ', at) : xml.lastIndexOf('<w:p>', at);
  const paragraph = xml.slice(start, at);
  // The current pStyle is the first child of w:pPr; one inside w:pPrChange is the old value.
  const current = paragraph.replace(/<w:pPrChange\b[\s\S]*?<\/w:pPrChange>/g, '');
  return /<w:pStyle\s+w:val="([^"]+)"/.exec(current)?.[1];
}

const cases: Array<{ name: string; bytes: () => Promise<Buffer>; normal: string; anchors: (all: string[]) => string[] }> = [
  {
    name: 'umowa-lo (fixture)',
    bytes: async () => fs.readFileSync(path.join(process.cwd(), 'tests', 'fixtures', 'edytor', 'umowa-lo.docx')),
    normal: 'Normal',
    anchors: (all) => ['p_003', all.at(-1)!],
  },
  {
    name: 'synthetic (default style "Standard")',
    bytes: syntheticDocx,
    normal: 'Standard',
    anchors: (all) => ['p_001', all.at(-1)!],
  },
];

for (const c of cases) {
  for (const mode of ['review', 'draft'] as const) {
    for (const where of ['middle', 'end'] as const) {
      test(`QA P0-2 ${c.name} ${mode} ${where}: Heading1 -> Normal -> Heading2 -> Normal keeps each requested style`, async (t) => {
        const { hub, docId, workingPath } = await open(t, await c.bytes(), mode);
        const inspected = await hub.executeMcpTool('inspect_document', { docId }) as { anchors: Array<{ anchorId: string }> };
        const paragraphs = inspected.anchors.map((a) => a.anchorId).filter((id) => id.startsWith('p_'));
        let after = c.anchors(paragraphs)[where === 'middle' ? 0 : 1];
        for (const [style, text] of CHAIN) {
          const result = await hub.executeMcpTool('propose_insert_paragraph', { docId, afterAnchorId: after, text, style, reason: 'Test QA P0-2.' }) as { status: string; reason?: string; anchorId?: string };
          assert.equal(result.status, 'applied', `${style}: ${result.reason}`);
          assert.ok(result.anchorId, `${style}: the new paragraph has an anchor`);
          after = result.anchorId;
        }
        const xml = await (await JSZip.loadAsync(fs.readFileSync(workingPath))).file('word/document.xml')!.async('string');
        const expected = [['Heading1'], [c.normal, undefined], ['Heading2'], [c.normal, undefined]];
        CHAIN.forEach(([style, text], i) => {
          const actual = styleOfParagraphWith(xml, text);
          assert.ok(expected[i].includes(actual), `${style} "${text}": got w:pStyle ${actual}`);
        });
        assert.equal(/<w:pStyle w:val="Heading[12]"\/>(?:(?!<\/w:p>)[\s\S])*Treść/.test(xml), false, 'no Normal paragraph inherits a heading style');
      });
    }
  }
}

test('QA P0-2: style omitted after a plain paragraph still inherits its formatting (no needless pStyle churn)', async (t) => {
  const { hub, docId, workingPath } = await open(t, await syntheticDocx(), 'draft');
  const result = await hub.executeMcpTool('propose_insert_paragraph', { docId, afterAnchorId: 'p_002', text: 'Akapit bez stylu.', reason: 'Test.' }) as { status: string; reason?: string };
  assert.equal(result.status, 'applied', result.reason);
  const xml = await (await JSZip.loadAsync(fs.readFileSync(workingPath))).file('word/document.xml')!.async('string');
  assert.ok([undefined, 'Standard'].includes(styleOfParagraphWith(xml, 'Akapit bez stylu.')));
});

test('QA P0-2: style omitted right after a heading gives the default paragraph style, not the heading', async (t) => {
  const { hub, docId, workingPath } = await open(t, await syntheticDocx(), 'review');
  const result = await hub.executeMcpTool('propose_insert_paragraph', { docId, afterAnchorId: 'p_001', text: 'Akapit po nagłówku.', reason: 'Test.' }) as { status: string; reason?: string };
  assert.equal(result.status, 'applied', result.reason);
  const xml = await (await JSZip.loadAsync(fs.readFileSync(workingPath))).file('word/document.xml')!.async('string');
  assert.equal(styleOfParagraphWith(xml, 'Akapit po nagłówku.'), 'Standard');
});

test('QA R4 (real contracts): style omitted after a custom body style ("Ustep") keeps that style, so justification stays', async (t) => {
  const para = (id: string, text: string, style?: string) =>
    `<w:p w14:paraId="${id}" w14:textId="77777777">${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const body = [
    para('10000001', 'Umowa', 'Heading1'),
    para('10000002', 'Najemca płaci czynsz do dziesiątego dnia miesiąca.', 'Ustep'),
    para('10000003', 'Kaucja wynosi trzy czynsze.', 'Ustep'),
  ].join('');
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">`
    + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
    + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Ustep"><w:name w:val="Ustep"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr></w:style>'
    + '</w:styles>';
  const bytes = await buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
      'word/styles.xml': styles,
    },
  });
  for (const mode of ['review', 'draft'] as const) {
    const { hub, docId, workingPath } = await open(t, bytes, mode);
    const result = await hub.executeMcpTool('propose_insert_paragraph', { docId, afterAnchorId: 'p_002', text: 'Nowy ustęp o odsetkach.', reason: 'Test.' }) as { status: string; reason?: string };
    assert.equal(result.status, 'applied', result.reason);
    // An agent that says "Normal" (plain contract text) also keeps the document's body style.
    const explicit = await hub.executeMcpTool('propose_insert_paragraph', { docId, afterAnchorId: 'p_002', text: 'Drugi nowy ustęp.', style: 'Normal', reason: 'Test.' }) as { status: string; reason?: string };
    assert.equal(explicit.status, 'applied', explicit.reason);
    const xml = await (await JSZip.loadAsync(fs.readFileSync(workingPath))).file('word/document.xml')!.async('string');
    assert.equal(styleOfParagraphWith(xml, 'Nowy ustęp o odsetkach.'), 'Ustep', mode);
    assert.equal(styleOfParagraphWith(xml, 'Drugi nowy ustęp.'), 'Ustep', mode);
  }
});

test('QA R4 (real contracts): an inserted clause takes the neighbour run font, not the style font', async (t) => {
  const para = (id: string, text: string) =>
    `<w:p w14:paraId="${id}" w14:textId="77777777"><w:pPr><w:pStyle w:val="Plain"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">`
    + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Plain"><w:name w:val="Plain Text"/><w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr></w:style>'
    + '</w:styles>';
  const bytes = await buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body>${para('10000001', 'The Lessee pays the rent monthly.')}${para('10000002', 'The deposit equals three rents.')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
      'word/styles.xml': styles,
    },
  });
  for (const mode of ['review', 'draft'] as const) {
    const { hub, docId, workingPath } = await open(t, bytes, mode);
    const result = await hub.executeMcpTool('propose_insert_paragraph', { docId, afterAnchorId: 'p_001', text: 'Interest accrues daily.', reason: 'Test.' }) as { status: string; reason?: string };
    assert.equal(result.status, 'applied', result.reason);
    const xml = await (await JSZip.loadAsync(fs.readFileSync(workingPath))).file('word/document.xml')!.async('string');
    const at = xml.indexOf('Interest accrues daily.');
    const run = xml.slice(xml.lastIndexOf('<w:r', at), at);
    assert.match(run, /<w:rFonts w:ascii="Arial"/, `${mode}: the new run has the neighbour's font`);
    assert.match(run, /<w:sz w:val="20"\/>/, `${mode}: and its size`);
  }
});

test('QA R4 round 3: a clause inserted right after a heading takes the run font of a body paragraph, not the heading bold', async (t) => {
  const p = (id: string, text: string, style: string | undefined, rPr: string) =>
    `<w:p w14:paraId="${id}" w14:textId="77777777">${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}">`
    + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
    + '</w:styles>';
  const times = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/>';
  const bytes = await buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body>${p('10000001', 'Artykuł 1', 'Heading1', `<w:b/>${times}`)}${p('10000002', 'Treść artykułu pierwszego.', undefined, times)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
      'word/styles.xml': styles,
    },
  });
  const { hub, docId, workingPath } = await open(t, bytes, 'review');
  const result = await hub.executeMcpTool('propose_insert_paragraph', { docId, afterAnchorId: 'p_001', text: 'Nowa klauzula po nagłówku.', reason: 'Test.' }) as { status: string; reason?: string };
  assert.equal(result.status, 'applied', result.reason);
  const xml = await (await JSZip.loadAsync(fs.readFileSync(workingPath))).file('word/document.xml')!.async('string');
  const at = xml.indexOf('Nowa klauzula po nagłówku.');
  const run = xml.slice(xml.lastIndexOf('<w:r>', at), at);
  assert.match(run, /Times New Roman/);
  assert.doesNotMatch(run, /<w:b\/>/);
});
