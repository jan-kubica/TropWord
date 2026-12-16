/**
 * R-WC3 (Chromium): Passive disk watcher pushes doc:external_change over WebSocket without any click
 * in the window; the banner offers all three recovery actions:
 * 1) „Przeładuj z dysku”
 * 2) „Porównaj z wersją na dysku (redline)”
 * 3) „Zignoruj i zapisz jako kopię”
 */
import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { startHub, type RunningHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');

async function withAppendedParagraph(baseBytes: Buffer, paragraphText: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(baseBytes);
  const xml = await zip.file('word/document.xml')!.async('string');
  const insertAt = xml.lastIndexOf('<w:sectPr');
  zip.file(
    'word/document.xml',
    `${xml.slice(0, insertAt)}<w:p><w:r><w:t>${paragraphText}</w:t></w:r></w:p>${xml.slice(insertAt)}`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('R-WC3 passive watch banner appears without clicks and supports compare-disk, save-copy and reload', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-rwc3-e2e-'));
  const origBytes = fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'));
  const docPath = path.join(workspace, 'umowa-lo.docx');
  fs.writeFileSync(docPath, origBytes);

  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });

    // Overwrite umowa-lo.docx on disk externally WITHOUT clicking anything in the window.
    const addedClauseV1 = 'Klauzula wykryta pasywnie przez R-WC3.';
    const v1Bytes = await withAppendedParagraph(origBytes, addedClauseV1);
    fs.writeFileSync(docPath, v1Bytes);

    // Passive banner appears automatically via WebSocket doc:external_change.
    const banner = page.getByTestId('external-change-banner');
    await expect(banner).toBeVisible({ timeout: 10_000 });
    await expect(banner).toContainText('umowa-lo.docx');

    const reloadBtn = banner.getByRole('button', { name: 'Przeładuj z dysku' });
    const compareBtn = banner.getByRole('button', { name: 'Porównaj z wersją na dysku (redline)' });
    const saveCopyBtn = banner.getByRole('button', { name: 'Zignoruj i zapisz jako kopię' });
    await expect(reloadBtn).toBeVisible();
    await expect(compareBtn).toBeVisible();
    await expect(saveCopyBtn).toBeVisible();

    // 1. Compare with disk version (redline): opens modal and produces downloadable umowa-lo.redline.docx.
    await compareBtn.click();
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible({ timeout: 10_000 });
    await expect(dialog.getByText('umowa-lo.redline.docx')).toBeVisible({ timeout: 30_000 });
    await expect(dialog.getByRole('link', { name: /Pobierz/ })).toBeVisible({ timeout: 10_000 });
    expect(fs.existsSync(path.join(workspace, 'umowa-lo.redline.docx'))).toBe(true);
    await dialog.getByRole('button', { name: 'Zamknij okno porównania' }).click();
    await expect(dialog).toBeHidden();

    // 2. Type unsaved text in Folio AFTER the external disk change, then click „Zignoruj i zapisz jako kopię”:
    //    the saved copy must contain the lawyer's unsaved typing without touching umowa-lo.docx.
    const unsavedTyping = 'DOPISANE_W_OKNIE_PO_ZMIANIE_DYSKU';
    const placed = await page.evaluate((needle) => {
      const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) =>
        (el.textContent ?? '').includes(needle),
      );
      if (!p) return false;
      (p.closest('.ProseMirror') as HTMLElement).focus();
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      let last: Text | null = null;
      while (walker.nextNode()) last = walker.currentNode as Text;
      if (!last) return false;
      const range = document.createRange();
      range.setStart(last, last.length);
      range.collapse(true);
      const selection = window.getSelection();
      if (!selection) return false;
      selection.removeAllRanges();
      selection.addRange(range);
      return true;
    }, 'Umowę sporządzono');
    expect(placed).toBe(true);
    await page.keyboard.type(` ${unsavedTyping}`);

    const editorSave422s: number[] = [];
    const onResponse = (res: { url: () => string; status: () => number }) => {
      if (res.url().includes('/editor-save') && res.status() === 422) {
        editorSave422s.push(res.status());
      }
    };
    page.on('response', onResponse);

    await saveCopyBtn.click();
    await expect(page.getByText(/Zapisano kopię sesji: umowa-lo\.kopia-/)).toBeVisible({ timeout: 10_000 });
    await expect(banner).toBeHidden({ timeout: 10_000 });

    // DeepSeek QA P1-1: debounced autosave must NOT fire a stale 422 and resurrect the external-change banner.
    await page.waitForTimeout(1_500);
    page.off('response', onResponse);
    expect(editorSave422s).toEqual([]);
    await expect(banner).toBeHidden();
    await expect(page.getByText(/Zapisano kopię sesji: umowa-lo\.kopia-/)).toBeVisible();

    const copies = fs.readdirSync(workspace).filter((f) => /^umowa-lo\.kopia-\d{8}-\d{6}(?:-\d+)?\.docx$/.test(f));
    expect(copies.length).toBe(1);
    expect(Buffer.compare(fs.readFileSync(docPath), v1Bytes)).toBe(0);
    const copyZip = await JSZip.loadAsync(fs.readFileSync(path.join(workspace, copies[0])));
    const copyXml = await copyZip.file('word/document.xml')!.async('string');
    expect(copyXml).toContain(unsavedTyping);

    // 3. Another external edit triggers the passive banner again -> reload loads new disk text into the window.
    const addedClauseV2 = 'Druga zmiana zewnętrzna wczytana po przeładowaniu R-WC3.';
    fs.writeFileSync(docPath, await withAppendedParagraph(v1Bytes, addedClauseV2));
    await expect(banner).toBeVisible({ timeout: 10_000 });
    // QA P1-3: the lawyer's typing from step 2 is still not in the hub (its save was blocked by the external change),
    // so the reload warns about it first; the lawyer accepts (the copy was saved above).
    const questions: string[] = [];
    page.on('dialog', (dialog) => { questions.push(dialog.message()); void dialog.accept(); });
    await banner.getByRole('button', { name: 'Przeładuj z dysku' }).click();
    await expect(banner).toBeHidden({ timeout: 15_000 });
    expect(questions[0]).toContain('niezapisane poprawki prawnika');
    await expect(page.getByTestId('folio-view')).toContainText(addedClauseV2, { timeout: 30_000 });
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});
