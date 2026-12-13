import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { humanAnchorLabel, humanLocationLabel, makeAnchorLabeler } from './para-label';
import { flashParagraph, PARA_JUMP_CLASS, PARA_JUMP_MS } from './para-jump-highlight';

test('humanLocationLabel hides internal paragraph ids but keeps the legal number', () => {
  assert.equal(humanLocationLabel('§ 3 (p_007)', 'p_007'), '§ 3 (akapit 7)');
  assert.equal(humanLocationLabel('ust. 1. (p_007)', 'p_007'), 'ust. 1. (akapit 7)');
  assert.equal(humanLocationLabel('p_014', 'p_014'), 'akapit 14');
  assert.equal(humanLocationLabel('', 'p_009'), 'akapit 9');
  assert.equal(humanLocationLabel('Tabela 1, w.2 kol.1', 'p_020'), 'Tabela 1, w.2 kol.1');
  assert.equal(humanAnchorLabel('footnotes_n3_p_001'), 'Przypis 3');
  assert.equal(humanAnchorLabel('endnotes_n2_p_001'), 'Przypis końcowy 2');
  assert.equal(humanAnchorLabel('header1_p_001'), 'Nagłówek 1');
  assert.equal(humanAnchorLabel('footer2_p_003'), 'Stopka 2');
  assert.equal(humanAnchorLabel('p_004.r_0.c_1'), 'tabela, wiersz 1, kolumna 2');
  assert.equal(humanAnchorLabel('tbl_1.r_1.c_1.p_0'), 'tabela 2, wiersz 2, kolumna 2');
  assert.equal(humanLocationLabel('tbl_0.r_0.c_0.p_0'), 'tabela 1, wiersz 1, kolumna 1');
  assert.doesNotMatch(humanLocationLabel('§ 3 (p_007) p_007', 'p_007'), /p_\d/);
});

test('the number is the real place in the body, not the digits of the id (inserted paragraphs, table cells skipped)', () => {
  // The assistant inserted p_041 as the 3rd paragraph; a table sits between p_002 and p_003.
  const label = makeAnchorLabeler(['p_001', 'p_002', 'p_041', 'p_004', 'p_004.r_0.c_0', 'p_004.r_0.c_1', 'p_005']);
  assert.equal(label('p_041'), 'akapit 3');
  assert.equal(label('p_005'), 'akapit 5');
  assert.equal(humanLocationLabel('§ 2 (p_041)', 'p_041', label), '§ 2 (akapit 3)');
  assert.equal(humanAnchorLabel('footnotes_n3_p_001', label), 'Przypis 3');
  // QA R4: real cell ids (tbl_N.r_R.c_C.p_K) are not counted as body paragraphs.
  const withTable = makeAnchorLabeler(['p_001', 'p_002', 'tbl_0', 'tbl_0.r_0.c_0.p_0', 'tbl_0.r_0.c_1.p_0', 'tbl_0.r_1.c_0.p_0', 'p_003']);
  assert.equal(withTable('p_003'), 'akapit 3');
  // An id the order does not know (stale card) gets no invented number.
  assert.equal(label('p_099'), 'akapit');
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

test('cards use humanised labels and keep the id in data-anchor-id; highlight is wired into the jump helper', () => {
  const read = (f: string) => readFileSync(new URL(f, import.meta.url), 'utf8');
  for (const f of ['./inspector/ChangeCard.tsx', './inspector/AuditTab.tsx', './inspector/CommentsSummary.tsx', './ExportClientModal.tsx']) {
    assert.match(read(f), /human(Location|Anchor)Label/, f);
    assert.match(read(f), /data-anchor-id/, f);
    assert.match(read(f), /useAnchorLabeler\(\)/, f);
  }
  assert.doesNotMatch(read('./ExportClientModal.tsx'), /\{ch\.anchorId && <span/);
  assert.match(read('./FolioDocumentView.tsx'), /flashParagraph\(/);
  assert.doesNotMatch(read('./para-jump-highlight.ts'), /dispatch|tr\./);
});
