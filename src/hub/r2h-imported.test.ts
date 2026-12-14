/**
 * R2h: decisions on imported documents whose revisions the app did not make: tracked paragraph marks (finding 1),
 * nested revisions (findings 2 and 3), and the count after a bulk decision (finding 4).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { call, ENGINES, inspect, openCase, type Case } from '../../tests/acceptance/helpers';
import { bodyDocument } from '../../tests/acceptance/proposal-model';

const D = 'w:date="2026-01-01T00:00:00Z"';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const deletedParagraph = `<w:p><w:pPr><w:rPr><w:del w:id="5" w:author="Alice" ${D}/></w:rPr></w:pPr><w:del w:id="4" w:author="Alice" ${D}><w:r><w:delText>Usunięty akapit.</w:delText></w:r></w:del></w:p><w:p>${run('Dalszy tekst.')}</w:p>`;
const insertedParagraph = `<w:p>${run('Pierwszy.')}</w:p><w:p><w:pPr><w:rPr><w:ins w:id="5" w:author="Alice" ${D}/></w:rPr></w:pPr><w:ins w:id="4" w:author="Alice" ${D}>${run('Wstawiony akapit.')}</w:ins></w:p><w:p>${run('Dalszy tekst.')}</w:p>`;
const nestedSameAuthor = `<w:p>${run('Pay ')}<w:ins w:id="1" w:author="Alice" ${D}>${run('the ')}<w:ins w:id="2" w:author="Alice" ${D}>${run('full ')}</w:ins>${run('amount ')}</w:ins>${run('today.')}</w:p>`;

const crossAuthor = `<w:p>${run("Pay ")}<w:ins w:id="1" w:author="Alice" ${D}>${run("the ")}<w:del w:id="2" w:author="Bob" ${D}><w:r><w:delText xml:space="preserve">full </w:delText></w:r></w:del>${run("amount ")}</w:ins>${run("today.")}</w:p>`;
const texts = async (c: Case) => (await inspect(c)).anchors.map((a) => a.visibleText).filter((text) => text !== '');
const pending = async (c: Case) => (await inspect(c)).trackedChanges.length;

for (const engine of ENGINES) {
  for (const [name, body, accepted, rejected] of [
    ['deleted', deletedParagraph, ['Dalszy tekst.'], ['Usunięty akapit.', 'Dalszy tekst.']],
    ['inserted', insertedParagraph, ['Pierwszy.', 'Wstawiony akapit.', 'Dalszy tekst.'], ['Pierwszy.', 'Dalszy tekst.']],
  ] as const) {
    for (const action of ['accept', 'reject'] as const) {
      test(`R2h ${engine} (finding 1): ${action} every change of an imported ${name} paragraph one by one, the mark first`, async (t) => {
        const c = await openCase(engine, 'a1-lo', undefined, await bodyDocument(body));
        t.after(c.cleanup);
        const changes = (await inspect(c)).trackedChanges;
        const ordered = [...changes].sort((a, b) => Number(!a.changeId.startsWith('part:')) - Number(!b.changeId.startsWith('part:')));
        for (const change of ordered) {
          if (!(await inspect(c)).trackedChanges.some((open) => open.changeId === change.changeId)) continue;
          const { result } = await c.hub.resolveChange(c.docId, change.changeId, action);
          assert.equal(result.status, 'applied', `${change.changeId}: ${result.reason}`);
        }
        assert.deepEqual(await texts(c), action === 'accept' ? accepted : rejected);
        assert.equal(await pending(c), 0);
      });
    }
    test(`R2h ${engine} (finding 1): accept all of Alice's changes of an imported ${name} paragraph`, async (t) => {
      const c = await openCase(engine, 'a1-lo', undefined, await bodyDocument(body));
      t.after(c.cleanup);
      const result = await c.hub.acceptAllChanges(c.docId, 'Alice') as { decisionMessage?: string };
      assert.equal(result.decisionMessage, 'Liczba przyjętych zmian: 2 z 2.');
      assert.deepEqual(await texts(c), accepted);
      assert.equal(await pending(c), 0);
    });
  }

  test(`R2h ${engine} (finding 3): rejecting all of Alice's changes, one insertion nested in another`, async (t) => {
    const c = await openCase(engine, 'a1-lo', undefined, await bodyDocument(nestedSameAuthor));
    t.after(c.cleanup);
    const result = await c.hub.rejectAllChanges(c.docId, 'Alice') as { decisionMessage?: string };
    assert.deepEqual(await texts(c), ['Pay today.'], result.decisionMessage);
    assert.equal(await pending(c), 0);
  });

  test(`R2h ${engine} (finding 4): accepting all on one app-made inserted paragraph counts what was listed and resolved`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const insert = await call(c, 'propose_insert_paragraph', { afterAnchorId: 'p_003', text: 'Nowy akapit.', reason: 'Test.' });
    assert.equal(insert.status, 'applied', insert.reason);
    const listed = (await inspect(c)).trackedChanges.length;
    const result = await c.hub.acceptAllChanges(c.docId, 'Asystent') as { decisionMessage?: string };
    assert.equal(result.decisionMessage, `Liczba przyjętych zmian: ${listed} z ${listed}.`);
    assert.equal(await pending(c), 0);
  });

  test(`R2h ${engine} (finding 2): one Accept All settles Alice's insertion and Bob's deletion nested in it`, async (t) => {
    const c = await openCase(engine, 'a1-lo', undefined, await bodyDocument(crossAuthor));
    t.after(c.cleanup);
    const result = await c.hub.acceptAllChanges(c.docId) as { decisionMessage?: string };
    assert.deepEqual(await texts(c), ['Pay the amount today.'], result.decisionMessage);
    assert.equal(await pending(c), 0, result.decisionMessage);
  });

  for (const [action, expected] of [['accept', 'Pay the amount today.'], ['reject', 'Pay the full amount today.']] as const) {
    test(`R2h ${engine} (finding 2): ${action} Bob's deletion nested in Alice's insertion first`, async (t) => {
      const c = await openCase(engine, 'a1-lo', undefined, await bodyDocument(crossAuthor));
      t.after(c.cleanup);
      const bob = (await inspect(c)).trackedChanges.find((change) => change.author === 'Bob')!;
      const { result } = await c.hub.resolveChange(c.docId, bob.changeId, action);
      assert.equal(result.status, 'applied', result.reason);
      assert.deepEqual(await texts(c), [expected]);
      assert.deepEqual((await inspect(c)).trackedChanges.map((change) => change.author), ['Alice']);
    });
  }
}
