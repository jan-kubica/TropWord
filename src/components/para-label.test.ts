import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { humanAnchorLabel, humanLocationLabel } from './para-label';
import { flashParagraph, PARA_JUMP_CLASS, PARA_JUMP_MS } from './para-jump-highlight';

test('humanLocationLabel hides internal paragraph ids but keeps the legal number', () => {
  assert.equal(humanLocationLabel('§ 3 (p_007)', 'p_007'), '§ 3 (akapit 7)');
  assert.equal(humanLocationLabel('ust. 1. (p_007)', 'p_007'), 'ust. 1. (akapit 7)');
  assert.equal(humanLocationLabel('p_014', 'p_014'), 'akapit 14');
  assert.equal(humanLocationLabel('', 'p_009'), 'akapit 9');
  assert.equal(humanLocationLabel('Tabela 1, w.2 kol.1', 'p_020'), 'Tabela 1, w.2 kol.1');
  assert.equal(humanAnchorLabel('footnotes_n3_p_001'), 'akapit 1');
  assert.doesNotMatch(humanLocationLabel('§ 3 (p_007) p_007', 'p_007'), /p_\d/);
});

type Cls = Set<string>;
function fakeEl(id: string) {
  const cls: Cls = new Set();
  return {
    id, cls, offsetWidth: 1,
    classList: { add: (c: string) => cls.add(c), remove: (c: string) => cls.delete(c) },
    closest: () => ({}),
  };
}

test('flashParagraph adds the class to the target paragraph and removes it after the timeout, with no editor involved', () => {
  const el = fakeEl('p_007');
  const root = { querySelectorAll: (sel: string) => (sel.includes('"p_007"') ? [el] : []) } as never;
  let timeout: (() => void) | undefined;
  let delay = 0;
  const win = {
    requestAnimationFrame: (cb: () => void) => { cb(); return 1; },
    setTimeout: (cb: () => void, ms: number) => { timeout = cb; delay = ms; return 1; },
    clearTimeout: () => undefined,
  } as never;
  flashParagraph(root, 'p_007', { win });
  assert.ok(el.cls.has(PARA_JUMP_CLASS));
  assert.equal(delay, PARA_JUMP_MS);
  timeout?.();
  assert.ok(!el.cls.has(PARA_JUMP_CLASS));
});

test('flashParagraph retries while the page mounts, then gives up quietly', () => {
  let calls = 0;
  const root = { querySelectorAll: () => { calls++; return []; } } as never;
  const win = { requestAnimationFrame: (cb: () => void) => { cb(); return 1; }, setTimeout: () => 1, clearTimeout: () => undefined } as never;
  flashParagraph(root, 'p_001', { win, attempts: 3 });
  assert.equal(calls, 3);
});

test('cards use humanised labels and keep data-para-id; highlight is wired into the jump helper', () => {
  const read = (f: string) => readFileSync(new URL(f, import.meta.url), 'utf8');
  for (const f of ['./inspector/ChangeCard.tsx', './inspector/AuditTab.tsx', './inspector/CommentsSummary.tsx', './ExportClientModal.tsx']) {
    assert.match(read(f), /human(Location|Anchor)Label/, f);
    assert.match(read(f), /data-para-id/, f);
  }
  assert.doesNotMatch(read('./ExportClientModal.tsx'), /\{ch\.anchorId && <span/);
  assert.match(read('./FolioDocumentView.tsx'), /flashParagraph\(/);
  assert.doesNotMatch(read('./para-jump-highlight.ts'), /dispatch|tr\./);
});
