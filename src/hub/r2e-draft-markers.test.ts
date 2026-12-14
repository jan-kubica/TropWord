/**
 * R2e (item 1): in draft mode (edits not tracked) an edit before a foreign comment, or inside the text it covers,
 * moves its markers only as far as the edit itself; the foreign comment guard must not refuse it.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { call, ENGINES, inspect, openCase } from '../../tests/acceptance/helpers';
import type { EngineSession } from '../core/engine-session';

// recenzja-lo p_002: "Strony ustalają, że Wykonawca zapłaci karę<tab>[w wysokości 10% wynagrodzenia]." — the
// brackets are the foreign comment c_0 (Recenzent Testowy).
const cases: Array<[string, string, string]> = [
  ['lengthening before the comment', 'Strony', 'Obie strony'],
  ['shortening before the comment', 'Strony ustalają', 'Ustala się'],
  ['deleting before the comment', 'Strony ustalają, że ', ''],
  ['a longer text inside the comment', '10%', '150 procent'],
  ['replacing the whole commented text', 'w wysokości 10% wynagrodzenia', 'X'],
];

for (const engine of ENGINES) {
  for (const [label, oldText, newText] of cases) {
    test(`R2e ${engine} (item 1): draft mode, ${label} is applied`, async (t) => {
      const c = await openCase(engine, 'recenzja-lo');
      t.after(c.cleanup);
      await c.hub.setWorkMode(c.docId, 'draft');
      const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText, occurrence: 1, newText, reason: 'Test.' });
      if (oldText === 'w wysokości 10% wynagrodzenia') {
        // folio removing all text of a foreign comment's range drops word/commentsExtended.xml (the reply links of
        // the foreign thread): the scope guard refuses; the foreign comment guard no longer does.
        assert.equal(answer.reason, 'nie zastosowano: operacja usunęłaby część pakietu word/commentsExtended.xml, której nie dotyczy (sprawdzono listę części pakietu przed i po zapisie).');
        return;
      }
      assert.equal(answer.status, 'applied', answer.reason);
      const text = (await inspect(c)).anchors.find((a) => a.anchorId === 'p_002')!.visibleText;
      assert.ok(text.includes(newText), text);
      // folio writes the assistant's edit directly in draft mode.
      const own = (await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent');
      assert.deepEqual(own, [], 'draft mode: the edit is not tracked');
      assert.equal((await inspect(c)).comments.length > 0, true, 'the foreign comment is still there');
    });
  }
}

test('R2e folio (item 1): draft mode, an edit before the comment does not excuse a marker moved past the tab', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  await c.hub.setWorkMode(c.docId, 'draft');
  const session = (c.hub as unknown as { sessions: Map<string, EngineSession> }).sessions.get(c.docId)!;
  const serialize = session.serialize.bind(session);
  let moved = false;
  session.serialize = async () => {
    const bytes = await serialize();
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    const next = xml.replace(/(<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:tab\/><\/w:r>)(<w:commentRangeStart\b[^>]*w:id="0"[^>]*\/>)/, '$2$1');
    moved ||= next !== xml;
    zip.file('word/document.xml', next);
    return zip.generateAsync({ type: 'uint8array' });
  };
  const answer = await call(c, 'propose_edit', { anchorId: 'p_002', oldText: 'Strony', occurrence: 1, newText: 'Obie strony', reason: 'Test.' });
  session.serialize = serialize;
  assert.ok(moved, 'the mutant moved the start marker');
  assert.equal(answer.reason, 'nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Recenzent Testowy) w miejscu p_002.');
});
