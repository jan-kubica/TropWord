/**
 * R6 B3 (Chromium): Opening a document without heading styles in word/styles.xml (umowa-lo.docx)
 * still exposes Heading 1 / Heading 2 / Heading 3 in the Folio style picker, applies Heading 1
 * to the current paragraph, saves cleanly to umowa-lo.asystent.docx with both <w:pStyle w:val="Heading1"/>
 * and its <w:style w:styleId="Heading1"> definition, and exports cleanly for the client.
 */
import { test, expect } from '@playwright/test';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { startHub, type RunningHub } from './hub';

const root = path.resolve(import.meta.dirname, '..', '..');

test('R6 B3 window offers Heading 1/2/3 on a file without heading styles and saves Heading1 to working copy', async ({ page }) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-r6b3-e2e-'));
  const origBytes = fs.readFileSync(path.join(root, 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'));
  fs.writeFileSync(path.join(workspace, 'umowa-lo.docx'), origBytes);

  const hub: RunningHub = await startHub([], { workspace });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await expect(page.getByText('Umowę sporządzono').first()).toBeVisible({ timeout: 30_000 });

    // Place caret in the paragraph containing „Umowę sporządzono”.
    const placed = await page.evaluate((needle) => {
      const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) =>
        (el.textContent ?? '').includes(needle),
      );
      if (!p) return false;
      (p.closest('.ProseMirror') as HTMLElement).focus();
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      const firstText = walker.nextNode() as Text | null;
      if (!firstText) return false;
      const range = document.createRange();
      range.setStart(firstText, 0);
      range.collapse(true);
      const sel = window.getSelection();
      if (!sel) return false;
      sel.removeAllRanges();
      sel.addRange(range);
      return true;
    }, 'Umowę sporządzono');
    expect(placed).toBe(true);

    // QA-Grok P1-1: while Formatuj is collapsed, the style picker is hidden (no ghost hitbox under TopBar).
    const styleTrigger = page.locator('button.folio-style-picker').first();
    await expect(styleTrigger).toBeHidden();

    // Open formatting toolbar, then open Folio's style dropdown and assert all three heading levels are offered.
    await page.getByTestId('toggle-formatting-btn').click();
    await expect(styleTrigger).toBeVisible({ timeout: 10_000 });
    const triggerBox = await styleTrigger.boundingBox();
    expect(triggerBox && triggerBox.y >= 48).toBe(true);
    await styleTrigger.click();

    const h1 = page.getByRole('option', { name: /^Nagłówek 1$/ });
    const h2 = page.getByRole('option', { name: /^Nagłówek 2$/ });
    const h3 = page.getByRole('option', { name: /^Nagłówek 3$/ });
    await expect(h1).toBeVisible({ timeout: 5_000 });
    await expect(h2).toBeVisible({ timeout: 5_000 });
    await expect(h3).toBeVisible({ timeout: 5_000 });
    // Dropdown opens cleanly below the trigger (never overlapping TopBar or clipping Nagłówek 1 off the top).
    const h1Box = await h1.boundingBox();
    expect(h1Box && triggerBox && h1Box.y >= triggerBox.y + triggerBox.height).toBe(true);
    // Polish labels only: no English style names in the list, and the font-size picker is untouched.
    await expect(page.getByRole('option', { name: /^heading \d$/i })).toHaveCount(0);
    await expect(page.getByRole('option', { name: /^(normal|list paragraph)$/i })).toHaveCount(0);

    // Apply Heading 1 and wait for the window's editor-save POST to succeed.
    const savePromise = page.waitForResponse(
      (res) => res.url().includes('/editor-save') && res.request().method() === 'POST',
      { timeout: 15_000 },
    );
    await h1.click();
    const saveRes = await savePromise;
    expect(saveRes.status(), await saveRes.text()).toBe(200);
    await expect(page.getByText('Poprawki zapisane w Hubie')).toBeVisible({ timeout: 15_000 });

    const workingPath = path.join(workspace, 'umowa-lo.asystent.docx');
    expect(fs.existsSync(workingPath)).toBe(true);
    const zip = await JSZip.loadAsync(fs.readFileSync(workingPath));
    const docXml = await zip.file('word/document.xml')!.async('string');
    const stylesXml = await zip.file('word/styles.xml')!.async('string');

    expect(docXml).toMatch(/<w:pStyle\s+w:val="Heading1"\s*\/>/);
    expect(stylesXml).toMatch(/w:styleId="Heading1"/);
    expect(stylesXml).toMatch(/<w:name\s+w:val="heading 1"\s*\/>/i);

    // The closed picker shows the Polish label, never the raw id, and has room without clipping to 84px.
    await expect(styleTrigger).toContainText('Nagłówek 1');
    await expect(styleTrigger).not.toContainText(/Heading/i);
    const pickerBoxAfter = await styleTrigger.boundingBox();
    expect(pickerBoxAfter && pickerBoxAfter.width > 84).toBe(true);

    // Dark-mode regression: portaled select popup must use dark theme surface (not white on light text).
    await page.getByTestId('theme-toggle-btn').click();
    await styleTrigger.click();
    const popupBgDark = await page.locator('.folio-default-select-popup').evaluate(
      (el) => getComputedStyle(el).backgroundColor,
    );
    expect(popupBgDark).not.toBe('rgb(255, 255, 255)');
    await page.keyboard.press('Escape');
    await page.getByTestId('theme-toggle-btn').click();

    // Other pickers on the bar (font, size, zoom) keep their own values, not style labels.
    const others = await page.locator('[role="toolbar"] button[role="combobox"]').allTextContents();
    expect(others).toContain('100%');
    expect(others).toContain('Liberation Serif');
    expect(others.filter((t) => /Nagłówek|Normalny/.test(t))).toHaveLength(1);

    // Choosing „Nagłówek 2” still stores the unchanged style id Heading2.
    await styleTrigger.click();
    const save2 = page.waitForResponse(
      (res) => res.url().includes('/editor-save') && res.request().method() === 'POST',
      { timeout: 15_000 },
    );
    await page.getByRole('option', { name: /^Nagłówek 2$/ }).click();
    expect((await save2).status()).toBe(200);
    await expect(styleTrigger).toContainText('Nagłówek 2');
    const zip2 = await JSZip.loadAsync(fs.readFileSync(workingPath));
    const docXml2 = await zip2.file('word/document.xml')!.async('string');
    expect(docXml2).toMatch(/<w:pStyle\s+w:val="Heading2"\s*\/>/);
    expect(docXml2).not.toMatch(/w:val="Nagłówek/);
  } finally {
    await hub.stop();
    fs.rmSync(workspace, { recursive: true, force: true });
  }
});
