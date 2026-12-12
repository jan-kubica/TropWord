/**
 * Large-document measurement of the folio window on FX-7 (p3000-lo: 3000 paragraphs, 300 foreign tracked changes).
 * Runs only with LEXDOCX_PERF=1 (it takes minutes); prints one line with the numbers:
 * - wsDocStateBytes: size of each `doc:state` WebSocket frame the window received (slim subscription);
 * - httpActiveBytes: size of the window's `/api/documents/active` answer;
 * - proposeMs / visibleMs: MCP propose_edit round trip, and until the new text is painted in the window;
 * - keyP50/keyP95: keydown → next painted frame per typed key;
 * - typedToSavedMs: last typed key → the window shows "saved" (includes the 800 ms autosave idle);
 * - editorSaveMs: the window's `tropword:editorSave` User Timing measure (hub round trip of the save);
 * - clientSerializeMs / foreignPartsMs: the window's `tropword:editor.save` (folio serializes) and `tropword:foreignParts`.
 */
import { test, expect, type Page } from '@playwright/test';
import { api, mcp, startHub } from './hub';

const enabled = process.env.LEXDOCX_PERF === '1';
const median = (values: number[]) => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)] ?? -1;
const p95 = (values: number[]) => [...values].sort((a, b) => a - b)[Math.min(values.length - 1, Math.floor(values.length * 0.95))] ?? -1;

async function caretAtEnd(page: Page, paraId: string): Promise<boolean> {
  return page.evaluate((id) => {
    const p = document.querySelector(`.ProseMirror p[data-para-id="${id}"]`);
    if (!p) return false;
    (p.closest('.ProseMirror') as HTMLElement).focus();
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    while (walker.nextNode()) last = walker.currentNode as Text;
    if (!last) return false;
    const range = document.createRange();
    range.setStart(last, last.length);
    range.collapse(true);
    const selection = window.getSelection()!;
    selection.removeAllRanges();
    selection.addRange(range);
    return true;
  }, paraId);
}

test('perf p3000: doc:state size, MCP edit, typing and window save', async ({ page }) => {
  test.skip(!enabled, 'LEXDOCX_PERF=1 runs this measurement');
  test.setTimeout(900_000);
  const hub = await startHub(['p3000-lo']);
  const wsDocState: number[] = [];
  const httpActive: number[] = [];
  page.on('websocket', (ws) => ws.on('framereceived', ({ payload }) => {
    const text = typeof payload === 'string' ? payload : payload.toString('utf8');
    if (text.startsWith('{"type":"doc:state"') || text.includes('"type":"doc:state"')) wsDocState.push(Buffer.byteLength(text));
  }));
  page.on('response', async (response) => {
    if (!response.url().includes('/api/documents/active')) return;
    try { httpActive.push((await response.body()).byteLength); } catch { /* navigation */ }
  });
  try {
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 120_000 });
    const docId = (await api<{ docId: string }>(hub, 'POST', '/api/documents/open', { filePath: 'p3000-lo.docx' })).docId;
    await expect(page.locator('.ProseMirror p[data-para-id]').first()).toBeAttached({ timeout: 120_000 });
    const { anchors } = await mcp<{ anchors: Array<{ anchorId: string; visibleText: string; hasTrackedChanges: boolean }> }>(hub, 'inspect_document', { docId });
    const targets = anchors.filter((a) => !a.hasTrackedChanges && /\p{L}{6,}/u.test(a.visibleText));

    // MCP edits: one warm-up, then 4 measured.
    const proposeMs: number[] = [];
    const visibleMs: number[] = [];
    for (let i = 0; i < 5; i += 1) {
      const anchor = targets[10 + i]!;
      const word = /\p{L}{6,}/u.exec(anchor.visibleText)![0];
      const marker = `Zmianaperf${'abcde'[i]}`;
      const started = Date.now();
      const result = await mcp<{ status: string; reason?: string }>(hub, 'propose_edit', { docId, anchorId: anchor.anchorId, oldText: word, occurrence: 1, newText: marker, reason: 'Pomiar p3000' });
      expect(result.status, result.reason).toBe('applied');
      const proposed = Date.now() - started;
      await expect(page.locator('.layout-page').getByText(marker).first()).toBeVisible({ timeout: 60_000 });
      if (i > 0) {
        proposeMs.push(proposed);
        visibleMs.push(Date.now() - started);
      }
    }
    await expect(page.getByTestId('folio-view')).toHaveAttribute('data-save-status', 'saved', { timeout: 60_000 });

    // Typing: 3 bursts of 15 keys at the end of a plain paragraph, then wait for "saved".
    const paraIds = await page.evaluate(() => [...document.querySelectorAll('.ProseMirror p[data-para-id]')]
      .filter((p) => (p.textContent ?? '').length > 40 && !p.querySelector('ins,del,[data-revision-id]'))
      .map((p) => p.getAttribute('data-para-id')!).slice(200, 203));
    await page.evaluate(() => {
      const w = window as unknown as { __perfKey: number };
      document.addEventListener('keydown', () => { w.__perfKey = performance.now(); }, true);
    });
    const keyMs: number[] = [];
    const typedToSaved: number[] = [];
    const editorSave: number[] = [];
    const clientSerialize: number[] = [];
    const foreignParts: number[] = [];
    for (const paraId of paraIds) {
      expect(await caretAtEnd(page, paraId)).toBe(true);
      for (const ch of ' perfabcdefghij') {
        await page.keyboard.type(ch);
        keyMs.push(await page.evaluate(() => new Promise<number>((resolve) => requestAnimationFrame(() => setTimeout(() =>
          resolve(performance.now() - (window as unknown as { __perfKey: number }).__perfKey), 0)))));
      }
      const typed = Date.now();
      await expect(page.getByTestId('folio-view')).toHaveAttribute('data-save-status', 'saved', { timeout: 60_000 });
      typedToSaved.push(Date.now() - typed);
      editorSave.push(await page.evaluate(() => Math.round(performance.getEntriesByName('tropword:editorSave').at(-1)?.duration ?? -1)));
      clientSerialize.push(await page.evaluate(() => Math.round(performance.getEntriesByName('tropword:editor.save').at(-1)?.duration ?? -1)));
      foreignParts.push(await page.evaluate(() => Math.round(performance.getEntriesByName('tropword:foreignParts').at(-1)?.duration ?? -1)));
    }
    const line = {
      wsDocStateBytes: wsDocState,
      httpActiveBytes: httpActive,
      proposeMs, visibleMs,
      proposeMedian: median(proposeMs), visibleMedian: median(visibleMs),
      keyP50: Math.round(median(keyMs)), keyP95: Math.round(p95(keyMs)),
      typedToSavedMs: typedToSaved, editorSaveMs: editorSave, clientSerializeMs: clientSerialize, foreignPartsMs: foreignParts,
    };
    console.log(`[perf-p3000] ${JSON.stringify(line)}`);
  } finally {
    await hub.stop();
  }
});
