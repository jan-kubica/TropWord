/**
 * QA R4 (chaotic human), synthetic fixtures only:
 * - F3: a plain-text paste with tabs is pasted (tabs as spaces, with a notice) instead of failing with an English error;
 * - F1: one refused window save (a delete across another author's tracked change) no longer blocks saving for good:
 *   undo back to the hub content clears it, and later typing reaches the hub.
 */
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub, type RunningHub } from './hub';

const inspect = (hub: RunningHub, docId: string) => mcp<{ anchors: Array<{ anchorId: string; visibleText: string }> }>(hub, 'inspect_document', { docId });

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
  await page.waitForTimeout(50);
}

async function open(page: Page, hub: RunningHub, file: string, marker: string): Promise<string> {
  await page.goto(hub.launchUrl);
  await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
  const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: file })).docId;
  await expect(page.locator('.ProseMirror').getByText(marker).first()).toBeAttached({ timeout: 30_000 });
  return docId;
}

test('QA R4 F3: a plain-text paste with tabs is pasted with spaces and a notice', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const docId = await open(page, hub, 'umowa-lo.docx', 'Umowę sporządzono');
    await caretAtEnd(page, 'Umowę sporządzono');
    await page.evaluate(() => {
      const data = new DataTransfer();
      data.setData('text/plain', ' TABA\tkol2\tkol3');
      const target = window.getSelection()!.anchorNode!.parentElement!;
      target.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
    });
    await expect(page.getByText(/zamieniono je na spacje/)).toBeVisible({ timeout: 10_000 });
    await expect.poll(async () => (await inspect(hub, docId)).anchors.some((a) => a.visibleText.includes('TABA kol2 kol3')), { timeout: 20_000 }).toBe(true);
    await expect(page.getByText('The operations produce unsupported canonical story content')).toHaveCount(0);
  } finally {
    await hub.stop();
  }
});

test('QA R4 F1: a refused save clears after undo, and later typing is saved', async ({ page }) => {
  const hub = await startHub(['recenzja-lo'], { author: 'Anna Nowak' });
  try {
    const docId = await open(page, hub, 'recenzja-lo.docx', 'Termin płatności');
    // Delete the whole "Termin płatności" line, which holds another author's tracked change: the hub refuses it.
    await caretAtEnd(page, 'Termin płatności');
    await page.keyboard.press('Shift+Home');
    await page.keyboard.press('Delete');
    await expect(page.getByText(/Nie zapisano poprawek z okna|zapis zmienia/i).first()).toBeVisible({ timeout: 20_000 });

    // Undo back to the hub content: the refusal goes away.
    for (let i = 0; i < 5; i += 1) await page.keyboard.press('ControlOrMeta+z');
    await expect(page.getByText(/Nie zapisano poprawek z okna/)).toHaveCount(0, { timeout: 20_000 });

    // New typing elsewhere reaches the hub.
    await caretAtEnd(page, 'Umowę sporządzono');
    await page.keyboard.type(' DOPISEKR4');
    await expect.poll(async () => (await inspect(hub, docId)).anchors.some((a) => a.visibleText.includes('DOPISEKR4')), { timeout: 30_000 }).toBe(true);
  } finally {
    await hub.stop();
  }
});

test('QA R4 F2: the export and shortcut dialogs keep the keyboard focus; typing never lands in the contract', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const docId = await open(page, hub, 'umowa-lo.docx', 'Umowę sporządzono');
    const before = (await inspect(hub, docId)).anchors.map((a) => a.visibleText).join('\n');

    await page.getByRole('button', { name: /Eksportuj dla klienta/ }).click();
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();
    const insideAfterTabs = async () => {
      for (let i = 0; i < 40; i += 1) {
        await page.keyboard.press(i % 7 === 6 ? 'Shift+Tab' : 'Tab');
        const inside = await page.evaluate(() => !!document.activeElement?.closest('[role="dialog"]'));
        if (!inside) return false;
      }
      return true;
    };
    expect(await page.evaluate(() => !!document.activeElement?.closest('[role="dialog"]'))).toBe(true);
    expect(await insideAfterTabs()).toBe(true);
    await page.keyboard.press('Escape');
    await expect(dialog).toBeHidden();

    await page.locator('body').focus();
    await page.keyboard.press('?');
    const help = page.getByTestId('shortcuts-help-modal');
    await expect(help).toBeVisible();
    expect(await insideAfterTabs()).toBe(true);
    await page.keyboard.type('ZZ jk');
    await page.keyboard.press('Escape');
    await expect(help).toBeHidden();

    await page.waitForTimeout(2_000);
    const after = (await inspect(hub, docId)).anchors.map((a) => a.visibleText).join('\n');
    expect(after).toBe(before);
  } finally {
    await hub.stop();
  }
});

test('QA R4 F4: a sent version (.klient.docx) is offered as Wersja A only, right after the export', async ({ page }) => {
  const hub = await startHub(['umowa-lo', 'recenzja-lo']);
  try {
    const docId = await open(page, hub, 'umowa-lo.docx', 'Umowę sporządzono');
    await api(hub, 'POST', `/api/documents/${encodeURIComponent(docId)}/export`, { mode: 'redline', lawyerAuthor: 'r.pr. Jan Kowalski' });
    await page.getByRole('button', { name: /Porównaj/ }).first().click();
    const left = page.locator('#compare-left-select');
    await expect(left).toBeVisible();
    await expect(left.locator('optgroup[label^="Wersje wysłane"] option', { hasText: 'umowa-lo.klient.docx' })).toHaveCount(1);
    await expect(page.locator('#compare-right-select option', { hasText: 'umowa-lo.klient.docx' })).toHaveCount(0);
  } finally {
    await hub.stop();
  }
});

async function caretInside(page: Page, needle: string, offset: number): Promise<void> {
  const ok = await page.evaluate(({ needle, offset }) => {
    const p = [...document.querySelectorAll('.ProseMirror p[data-para-id]')].find((el) => (el.textContent ?? '').includes(needle));
    if (!p) return false;
    (p.closest('.ProseMirror') as HTMLElement).focus();
    let target = (p.textContent ?? '').indexOf(needle) + offset;
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const node = walker.currentNode as Text;
      if (target <= node.data.length) {
        const range = document.createRange();
        range.setStart(node, target);
        range.collapse(true);
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
        return true;
      }
      target -= node.data.length;
    }
    return false;
  }, { needle, offset });
  expect(ok).toBe(true);
  await page.waitForTimeout(50);
}

test('QA R4 real: the lawyer can refine an accepted Assistant insertion (insert and replace inside it); the approval stays', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    const docId = await open(page, hub, 'umowa-lo.docx', 'Umowę sporządzono');
    const inspected = await inspect(hub, docId);
    const target = inspected.anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    const proposed = await mcp<{ status: string; changeId: string }>(hub, 'propose_edit', { docId, anchorId: target.anchorId, oldText: 'dwóch', newText: 'PIĘCIU', reason: 'Test.' });
    expect(proposed.status).toBe('applied');
    await expect(page.locator('.ProseMirror').getByText('PIĘCIU')).toBeAttached({ timeout: 20_000 });
    const approved = await api<{ result: { status: string } }>(hub, 'POST', `/api/documents/${encodeURIComponent(docId)}/changes/${encodeURIComponent(proposed.changeId)}/approve`);
    expect(approved.result.status).toBe('applied');
    await page.waitForTimeout(1_500);
    // Insert inside the accepted insertion.
    await caretInside(page, 'PIĘCIU', 3);
    await page.keyboard.type('X');
    const assistantOpen = async () => (await mcp<{ trackedChanges: Array<{ author: string; approved?: boolean }> }>(hub, 'inspect_document', { docId })).trackedChanges.filter((c) => c.author === 'Asystent' && !c.approved).length;
    await expect.poll(async () => (await inspect(hub, docId)).anchors.some((a) => a.visibleText.includes('PIĘXCIU')), { timeout: 20_000 }).toBe(true);
    expect(await assistantOpen(), 'the accepted proposal stays accepted after typing inside it').toBe(0);
    // Replace a character inside it (delete + type).
    await caretInside(page, 'PIĘXCIU', 7);
    await page.keyboard.press('Backspace');
    await page.keyboard.type('Ą');
    await expect.poll(async () => (await inspect(hub, docId)).anchors.some((a) => a.visibleText.includes('PIĘXCIĄ')), { timeout: 20_000 }).toBe(true);
    await expect(page.getByText(/Nie zapisano poprawek z okna/)).toHaveCount(0);
    expect(await assistantOpen()).toBe(0);
  } finally {
    await hub.stop();
  }
});


test('QA R4 round 3: when the agent opens another document over MCP, the window follows it', async ({ page }) => {
  const hub = await startHub(['umowa-lo', 'recenzja-lo']);
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await expect(page.locator('header')).toContainText('recenzja-lo.docx', { timeout: 30_000 });
    const opened = await mcp<{ docId: string; fileName: string }>(hub, 'open_document', { filePath: 'umowa-lo.docx' });
    expect(opened.fileName).toBe('umowa-lo.docx');
    await expect(page.locator('header')).toContainText('umowa-lo.docx', { timeout: 20_000 });
  } finally {
    await hub.stop();
  }
});
