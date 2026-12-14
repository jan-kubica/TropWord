/**
 * T-17 (DOC-09, PROP-08, audit A16): the flag and the reason of a proposal stay with the same change after a hub
 * restart, also when later insertions renumber the paragraphs; a proposal with a stale `expectedDocRevision` is
 * refused and writes nothing. Fixture umowa-lo (FX-1 equivalent).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { ENGINES, call, inspect, openCase, reopenCase } from './helpers';

const FLAGGED = 'Odszkodowanie przysługuje na zasadach art. 471 k.c.';
const PLAIN = 'Strony mogą zmienić umowę wyłącznie na piśmie.';

for (const engine of ENGINES) {
  test(`[${engine}] T-17 a flag stays with its change after a restart and a renumbering`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const flagged = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_005', text: FLAGGED, reason: 'Podstawa odpowiedzialności.' });
    assert.equal(flagged.status, 'applied', flagged.reason);
    // An insertion before it renumbers every later paragraph.
    const plain = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_002', text: PLAIN, reason: 'Forma zmian.' });
    assert.equal(plain.status, 'applied', plain.reason);

    const restarted = await reopenCase(c);
    const changes = (await inspect(restarted)).trackedChanges as unknown as Array<{ newText: string; reason: string; needsVerification: boolean }>;
    const ofFlagged = changes.filter((change) => change.newText.includes('art. 471'));
    const ofPlain = changes.filter((change) => change.newText.includes('na piśmie'));
    assert.ok(ofFlagged.length >= 1 && ofPlain.length >= 1, 'both proposals are listed after the restart');
    assert.deepEqual(ofFlagged.map((change) => [change.needsVerification, change.reason]), ofFlagged.map(() => [true, 'Podstawa odpowiedzialności.']));
    assert.deepEqual(ofPlain.map((change) => [change.needsVerification, change.reason]), ofPlain.map(() => [false, 'Forma zmian.']));
  });

  test(`[${engine}] T-17 a proposal with a stale expectedDocRevision is refused and writes nothing`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const stale = (await inspect(c)).docRevision;
    const first = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_003', text: PLAIN, reason: 'Forma zmian.', expectedDocRevision: stale });
    assert.equal(first.status, 'applied', first.reason);
    const now = (await inspect(c)).docRevision;
    assert.notEqual(now, stale);
    const before = fs.readFileSync(c.workingPath);
    for (const [tool, args] of [
      ['propose_insert_paragraph', { afterAnchorId: 'p_003', text: FLAGGED, reason: 'Stara kotwica.' }],
      ['propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Stara kotwica.' }],
      ['propose_comment', { anchorId: 'p_003', quote: 'Wykonawca', body: 'Stara kotwica.' }],
    ] as const) {
      const answer = await call(c, tool, { ...args, expectedDocRevision: stale });
      assert.equal(answer.status, 'rejected', tool);
      assert.equal(
        answer.reason,
        `nie zastosowano: propozycja dotyczy wersji ${stale} dokumentu, a dokument ma wersję ${now} (sprawdzono wyłącznie numer wersji docRevision); odczytaj dokument ponownie (inspect_document).`,
      );
    }
    assert.equal(fs.readFileSync(c.workingPath).equals(before), true, 'the working copy did not change');
    assert.equal((await inspect(c)).docRevision, now);
  });
}
