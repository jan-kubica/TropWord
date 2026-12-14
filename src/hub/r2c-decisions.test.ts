/**
 * R2c (findings 4 and 5): a decision on a proposal resolves the whole proposal, and a bulk decision records only
 * the changes that are really resolved in the saved file.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { FolioDocxReviewer } from '@stll/folio-core/server';
import { call, ENGINES, inspect, openCase, reopenCase } from '../../tests/acceptance/helpers';

const replaceP002 = { anchorId: 'p_002', oldText: 'w wysokości 10% wynagrodzenia.', occurrence: 1, newText: 'EDIT', reason: 'Test.' };
const ORIGINAL = 'Strony ustalają, że Wykonawca zapłaci karęw wysokości 10% wynagrodzenia.';

for (const engine of ENGINES) {
  // recenzja-lo has a foreign comment over p_002; umowa-lo has the same paragraph without comments.
  for (const [fixture, action] of [['recenzja-lo', 'reject'], ['recenzja-lo', 'accept'], ['umowa-lo', 'accept']] as const) {
    test(`R2c ${engine} (finding 4): ${action} of a replacement proposal in ${fixture} resolves all of it`, async (t) => {
      const c = await openCase(engine, fixture);
      t.after(c.cleanup);
      const edit = await call(c, 'propose_edit', replaceP002);
      assert.equal(edit.status, 'applied', edit.reason);
      const { result } = await c.hub.resolveChange(c.docId, edit.changeId!, action);
      assert.equal(result.status, 'applied', result.reason);
      const after = await inspect(c);
      assert.equal(after.anchors.find((a) => a.anchorId === 'p_002')!.visibleText, action === 'reject' ? ORIGINAL : 'Strony ustalają, że Wykonawca zapłaci karęEDIT');
      assert.deepEqual(after.trackedChanges.filter((change) => change.anchorId === 'p_002'), [], 'no part of the proposal is left open');
      const reopened = await reopenCase(c);
      assert.deepEqual((await inspect(reopened)).anchors.map((a) => a.visibleText), after.anchors.map((a) => a.visibleText), 'the file says the same');
    });
  }
}

test('R2c folio (finding 5): a bulk decision whose later step is refused records only what the file resolved', async (t) => {
  const c = await openCase('folio', 'recenzja-lo');
  t.after(c.cleanup);
  assert.equal((await call(c, 'propose_edit', { anchorId: 'p_001', oldText: 'UMOWA', occurrence: 1, newText: 'EDIT', reason: 'Test.' })).status, 'applied');
  assert.equal((await call(c, 'propose_edit', replaceP002)).status, 'applied');
  // R5b: folio first tries the whole bulk decision as one step; a broken save of that step (it changes p_010, outside its
  // scope) refuses it, and the changes are then decided one by one. The save of the second of those steps is broken too,
  // so a later step is refused after an earlier one was saved. A refused step reopens folio, so the save is replaced
  // on every reviewer (the prototype), and only saves that wrote a package are counted.
  const proto = FolioDocxReviewer.prototype as unknown as { save(o: unknown): Promise<{ type: string; buffer?: ArrayBuffer }> };
  const save = proto.save;
  t.after(() => { proto.save = save; });
  let saves = 0;
  let mutated = false;
  proto.save = async function (this: unknown, options: unknown) {
    const result = await save.call(this, options);
    if (!(result.buffer instanceof ArrayBuffer)) return result;
    saves += 1;
    if (saves !== 1 && saves < 3) return result;
    mutated = true;
    const zip = await JSZip.loadAsync(result.buffer);
    const xml = await zip.file('word/document.xml')!.async('string');
    zip.file('word/document.xml', xml.replace('Umowę sporządzono', 'Umowę zmieniono'));
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    return { ...result, buffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer };
  };
  const bulk = await c.hub.acceptAllChanges(c.docId, 'Asystent');
  assert.ok(mutated, 'the broken save happened');
  proto.save = save;
  const open = new Set((await inspect(c)).trackedChanges.map((change) => change.changeId));
  for (const id of bulk.decision?.changeIds ?? []) assert.equal(open.has(id), false, `${id} is recorded as accepted, so it is not open`);
  const reopened = await reopenCase(c);
  const fileOpen = new Set((await inspect(reopened)).trackedChanges.map((change) => change.changeId));
  for (const id of bulk.decision?.changeIds ?? []) assert.equal(fileOpen.has(id), false, `${id} is not open in the file`);
  assert.equal(bulk.acceptedCount, bulk.decision?.changeIds.length ?? 0);
  assert.ok(bulk.acceptedCount < bulk.listedCount, 'the refused later step is not counted');
});
