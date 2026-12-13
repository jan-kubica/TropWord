/**
 * Enter keeps the run formatting (synthetic fixture): a new paragraph made with Enter inside a table cell or in a body
 * paragraph whose runs carry direct fonts must get the same direct run properties (before: none, so the text fell back to the
 * style font — Arial 11 inside a Times New Roman 12 table).
 */
import { test, expect, type Page } from '@playwright/test';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { TOKEN, api, startHub, type RunningHub } from './hub';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const rpr = (font: string, half: number) => `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="${half}"/><w:szCs w:val="${half}"/></w:rPr>`;
const run = (font: string, half: number, text: string) => `<w:r>${rpr(font, half)}<w:t xml:space="preserve">${text}</w:t></w:r>`;

async function makeDocx(file: string): Promise<void> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  const cell = (t: string) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p>${run('Times New Roman', 24, t)}</w:p></w:tc>`;
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>`
    + `<w:p>${run('Arial', 20, 'Akapit testowy w Arialu dziesiec punktow.')}</w:p>`
    + `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell('Komorka lewa pierwsza')}${cell('Komorka prawa druga')}</w:tr></w:tbl>`
    + `<w:p>${run('Arial', 20, 'Akapit koncowy.')}</w:p>`
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>');
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }));
}

async function caretAtEnd(page: Page, text: string): Promise<void> {
  const ok = await page.evaluate((needle) => {
    const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) => (el.textContent ?? '').includes(needle));
    if (!p) return false;
    (p.closest('.ProseMirror') as HTMLElement).focus();
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    while (walker.nextNode()) last = walker.currentNode as Text;
    if (!last) return false;
    const range = document.createRange();
    range.setStart(last, last.length);
    range.collapse(true);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    return true;
  }, text);
  expect(ok).toBe(true);
  await page.waitForTimeout(80);
}

async function bodyXml(hub: RunningHub, docId: string): Promise<string> {
  const response = await fetch(`${hub.origin}/api/documents/${docId}/working-copy`, { headers: { 'X-LexDocx-Token': TOKEN } });
  expect(response.status).toBe(200);
  return (await JSZip.loadAsync(await response.arrayBuffer())).file('word/document.xml')!.async('string');
}

/** The run (with its properties) that holds the marker text, as raw XML. */
function runOf(xml: string, marker: string): string {
  const runs = xml.match(/<w:r[ >][\s\S]*?<\/w:r>/g) ?? [];
  const found = runs.find((r) => r.includes(marker));
  expect(found, `a run with ${marker} in ${xml.slice(-1500)}`).toBeTruthy();
  return found!;
}

for (const [label, anchor, marker, font, half, draft] of [
  ['table cell', 'Komorka lewa pierwsza', 'NOWYWKOMORCE', 'Times New Roman', '24', false],
  ['body paragraph', 'Akapit testowy w Arialu', 'NOWYWAKAPICIE', 'Arial', '20', false],
  ['table cell (own draft, no tracking)', 'Komorka lewa pierwsza', 'NOWYWKOMORCEDRAFT', 'Times New Roman', '24', true],
  ['body paragraph (own draft, no tracking)', 'Akapit testowy w Arialu', 'NOWYWAKAPICIEDRAFT', 'Arial', '20', true],
] as const) {
  test(`Enter + typing in a ${label} keeps the direct font and size of the run`, async ({ page }) => {
    const workspace = fs.mkdtempSync(path.join(process.env.TMPDIR ?? '/tmp', 'lexdocx-enter-'));
    await makeDocx(path.join(workspace, 'enter-fmt.docx'));
    const hub = await startHub([], { workspace });
    try {
      const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'enter-fmt.docx' })).docId;
      await page.goto(hub.launchUrl);
      await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
      await expect(page.locator('.ProseMirror').getByText(anchor).first()).toBeAttached({ timeout: 30_000 });
      await page.waitForTimeout(1000);
      if (draft) {
        await page.getByTestId('work-mode-pill').click();
        await page.getByRole('menuitemradio', { name: /Własny projekt/ }).click();
        await expect(page.getByTestId('work-mode-pill')).toContainText('Własny projekt');
      }
      await caretAtEnd(page, anchor);
      await page.keyboard.press('Enter');
      await page.keyboard.type(marker);
      await expect.poll(async () => (await bodyXml(hub, docId)).includes(marker), { timeout: 30_000 }).toBe(true);
      const r = runOf(await bodyXml(hub, docId), marker);
      expect(r).toContain(`w:ascii="${font}"`);
      expect(r).toContain(`<w:sz w:val="${half}"/>`);
    } finally {
      await hub.stop();
    }
  });
}
