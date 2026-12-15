/**
 * T-19 (DEC-04, A10): eksport czysty przyjmuje zmiany Asystenta, takze te z otwarta flaga "do sprawdzenia". Hub nie
 * robi tego po cichu: bez jawnego potwierdzenia (`confirmFlaggedAcceptance: true`) odmawia zdaniem z liczba, z
 * potwierdzeniem eksportuje i zapisuje w dzienniku decyzji wpis "przyjeto przy eksporcie: N".
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { ENGINES, LAWYER, call, inspect, occurrenceOf, openCase, type Case } from './helpers';
import { confirmationOf } from './r4-helpers';

async function flaggedEdit(c: Case): Promise<string> {
  const { anchors } = await inspect(c);
  const target = anchors.find((anchor) => /Strony/.test(anchor.visibleText))!;
  const edit = await call(c, 'propose_edit', {
    anchorId: target.anchorId, ...occurrenceOf(target.visibleText, target.visibleText.indexOf('Strony'), 6),
    newText: 'Umawiające się strony, zgodnie z art. 999 k.c.,', reason: 'Zmiana testowa.',
  });
  assert.equal(edit.status, 'applied', edit.reason);
  const change = (await inspect(c)).trackedChanges.find((candidate) => candidate.author === 'Asystent')!;
  assert.ok(change, 'the assistant change is listed');
  return change.changeId;
}

/** A second change of the assistant with an open flag, in another paragraph (p_004). */
async function secondFlaggedEdit(c: Case): Promise<string> {
  const { anchors } = await inspect(c);
  const target = anchors.find((anchor) => anchor.anchorId === 'p_004')!;
  const edit = await call(c, 'propose_edit', {
    anchorId: target.anchorId, ...occurrenceOf(target.visibleText, 0, 9),
    newText: 'wykonania dzieła, zgodnie z art. 998 k.c.,', reason: 'Druga zmiana testowa.',
  });
  assert.equal(edit.status, 'applied', edit.reason);
  const changes = (await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent');
  return changes.find((change) => /998/.test(change.newText ?? '') || change.anchorId === 'p_004')!.changeId;
}

interface Decision { action: string; count: number; changeIds: string[]; targetAuthor: string; decidedBy: string }

for (const engine of ENGINES) {
  test(`[${engine}] T-19 a clean export without the confirmation is refused by the hub, with it the journal gets an entry`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const changeId = await flaggedEdit(c);
    const flagged = (await inspect(c)).trackedChanges.filter((change) => (change as unknown as { needsVerification: boolean }).needsVerification);
    assert.equal(flagged.length, 1, 'the citation of the edit is flagged for checking');

    const finalPath = `${c.dir}/umowa-lo.final.docx`;
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'clean', LAWYER), /oznaczone jako „do sprawdzenia”.*liczba zmian: 1/);
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'clean', LAWYER, { confirmFlaggedAcceptance: false }), /liczba zmian: 1/);
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'clean', LAWYER, { confirmFlaggedAcceptance: 'tak' as never }), /wartością logiczną/);
    assert.equal(fs.existsSync(finalPath), false, 'a refusal writes no file');
    assert.equal(c.hub.getDecisionLog(c.docId).length, 0, 'and no journal entry');

    const decisionsBefore = c.hub.getDecisionLog(c.docId).length;
    // Break-it 1.1: the redline hands the unverified citation to the other side, so the hub asks for the same confirmation.
    await assert.rejects(() => c.hub.exportForClient(c.docId, 'redline', LAWYER), /Eksport ze zmianami \(\.klient\.docx\).*„do sprawdzenia”.*liczba zmian: 1/);
    assert.equal(fs.existsSync(`${c.dir}/umowa-lo.klient.docx`), false, 'a refusal writes no file');
    await c.hub.exportForClient(c.docId, 'redline', LAWYER, confirmationOf(await inspect(c)));
    assert.equal(c.hub.getDecisionLog(c.docId).length, decisionsBefore, 'the redline keeps the changes open: nothing is accepted, no entry');

    const result = await c.hub.exportForClient(c.docId, 'clean', LAWYER, confirmationOf(await inspect(c)));
    assert.equal(fs.existsSync(finalPath), true);
    assert.equal(result.flaggedChangesAccepted, 1);
    const decisions = c.hub.getDecisionLog(c.docId) as unknown as Decision[];
    assert.equal(decisions.length, 1);
    assert.deepEqual({ action: decisions[0].action, count: decisions[0].count, changeIds: decisions[0].changeIds, targetAuthor: decisions[0].targetAuthor },
      { action: 'accept', count: 1, changeIds: [changeId], targetAuthor: 'Asystent' });
    assert.equal(decisions[0].decidedBy, LAWYER);
    const logs = c.hub.getSessionLogs(c.docId);
    assert.match(logs.find((entry) => entry.summary.startsWith('Przyjęto przy eksporcie'))?.summary ?? '', /^Przyjęto przy eksporcie: 1 /);
    const persisted = JSON.parse(fs.readFileSync(`${c.dir}/umowa-lo.asystent.session.json`, 'utf8'));
    assert.deepEqual(persisted.decisions.map((entry: Decision) => entry.action), ['accept']);
  });

  test(`[${engine}] T-19 without a flag the clean export needs no confirmation and writes only the summary entry of R4g D8; the lists do not hide the gate behind a blocker`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const { anchors } = await inspect(c);
    const target = anchors.find((anchor) => /Strony/.test(anchor.visibleText))!;
    const edit = await call(c, 'propose_edit', {
      anchorId: target.anchorId, ...occurrenceOf(target.visibleText, target.visibleText.indexOf('Strony'), 6), newText: 'Umawiające się strony', reason: 'Zmiana testowa.',
    });
    assert.equal(edit.status, 'applied', edit.reason);
    const result = await c.hub.exportForClient(c.docId, 'clean', LAWYER);
    assert.equal(result.flaggedChangesAccepted, 0);
    // R4g D8: no flagged change, so no entry for flags; the ordinary change is journaled once per author, as a summary.
    assert.deepEqual(c.hub.getDecisionLog(c.docId).map((entry) => [entry.action, entry.count]), [['accept_all_by_author', 1]]);

    const flagged = await openCase(engine, 'umowa-lo');
    t.after(flagged.cleanup);
    await flaggedEdit(flagged);
    const lists = await inspect(flagged) as unknown as { cleanExportBlockers: string[] };
    assert.deepEqual(lists.cleanExportBlockers, [], 'the confirmation is a gate of the screen and of the hub, not a blocker the lawyer cannot lift');
  });
}

for (const engine of ENGINES) {
  test(`[${engine}] R4b the confirmation covers exactly the flagged changes and the revision the lawyer saw`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const first = await flaggedEdit(c);
    const confirmation = confirmationOf(await inspect(c));
    assert.deepEqual(confirmation.confirmedChangeIds, [first]);

    // The assistant adds a second flagged change after the lawyer confirmed: the old confirmation does not cover it.
    const second = await secondFlaggedEdit(c);
    const finalPath = `${c.dir}/umowa-lo.final.docx`;
    await assert.rejects(
      () => c.hub.exportForClient(c.docId, 'clean', LAWYER, confirmation),
      /Dokument zmienił się po potwierdzeniu: potwierdzone zmiany do sprawdzenia: 1, zmiany do sprawdzenia teraz: 2, w tym niepotwierdzone: 1; wersja potwierdzona: \d+, bieżąca: \d+\./,
    );
    assert.equal(fs.existsSync(finalPath), false, 'a refusal writes no file');
    assert.equal(c.hub.getDecisionLog(c.docId).length, 0, 'and no journal entry');

    // Confirmed afresh, the export accepts both and the journal lists exactly the two the lawyer confirmed.
    const fresh = confirmationOf(await inspect(c));
    assert.deepEqual(fresh.confirmedChangeIds, [first, second].sort());
    const result = await c.hub.exportForClient(c.docId, 'clean', LAWYER, fresh);
    assert.equal(result.flaggedChangesAccepted, 2);
    const decisions = c.hub.getDecisionLog(c.docId) as unknown as Decision[];
    assert.deepEqual(decisions.map((decision) => [...decision.changeIds].sort()), [[first, second].sort()]);
  });

  test(`[${engine}] R4b a different flagged change in place of the confirmed one is refused even when the count is the same`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const first = await flaggedEdit(c);
    const confirmation = confirmationOf(await inspect(c));
    const rejected = await c.hub.resolveChange(c.docId, first, 'reject');
    assert.equal(rejected.result.status, 'applied');
    const decisionsAfterReject = c.hub.getDecisionLog(c.docId).length;
    await secondFlaggedEdit(c);
    const now = confirmationOf(await inspect(c));
    assert.equal(now.confirmedChangeIds.length, confirmation.confirmedChangeIds.length, 'one flagged change before and after');
    await assert.rejects(
      () => c.hub.exportForClient(c.docId, 'clean', LAWYER, confirmation),
      /Dokument zmienił się po potwierdzeniu: potwierdzone zmiany do sprawdzenia: 1, zmiany do sprawdzenia teraz: 1, w tym niepotwierdzone: 1; wersja potwierdzona: \d+, bieżąca: \d+\./,
    );
    assert.equal(c.hub.getDecisionLog(c.docId).length, decisionsAfterReject, 'a refusal adds no journal entry');
  });

  test(`[${engine}] R4b the same flagged change in another revision of the document is refused too, and a confirmation without the ids is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await flaggedEdit(c);
    const confirmation = confirmationOf(await inspect(c));
    const { anchors } = await inspect(c);
    const other = anchors.find((anchor) => anchor.anchorId === 'p_005')!;
    const edit = await call(c, 'propose_edit', { anchorId: other.anchorId, ...occurrenceOf(other.visibleText, 0, 11), newText: 'przekazanie', reason: 'Zmiana bez cytatu.' });
    assert.equal(edit.status, 'applied', edit.reason);
    const later = await inspect(c);
    assert.ok(later.docRevision > confirmation.confirmedDocRevision, 'the document has another revision');
    assert.deepEqual(confirmationOf(later).confirmedChangeIds, confirmation.confirmedChangeIds, 'the flagged set is the same');
    await assert.rejects(
      () => c.hub.exportForClient(c.docId, 'clean', LAWYER, confirmation),
      /Dokument zmienił się po potwierdzeniu: potwierdzone zmiany do sprawdzenia: 1, zmiany do sprawdzenia teraz: 1, w tym niepotwierdzone: 0; wersja potwierdzona: \d+, bieżąca: \d+\./,
    );
    await assert.rejects(
      () => c.hub.exportForClient(c.docId, 'clean', LAWYER, { confirmFlaggedAcceptance: true }),
      /Potwierdzenie nie wskazuje zmian do sprawdzenia ani wersji dokumentu\./,
    );
    const result = await c.hub.exportForClient(c.docId, 'clean', LAWYER, confirmationOf(later));
    assert.equal(result.flaggedChangesAccepted, 1);
  });
}
