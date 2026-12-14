/**
 * T-10 (PROP-09, audyt A6): znak niedozwolony w XML 1.0 w tresci operacji nie moze zatruc sesji.
 * Po odrzuconej operacji nastepna poprawna operacja przechodzi, a stan w pamieci rowna sie stanowi pliku.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import os from 'node:os';
import { LexDocxHubService } from '../../src/hub/hub-service';
import { ENGINES, call, inspect, occurrenceOf, openCase, reopenCase, type Case, type InspectedAnchor } from './helpers';

const BAD_TEXTS = [
  ['U+0001', 'x\u0001y'],
] as const;

function editableAnchors(anchors: InspectedAnchor[]): InspectedAnchor[] {
  return anchors.filter((anchor) => anchor.kind === 'paragraph' && !anchor.hasTrackedChanges && /[A-Za-zĄąĆćĘęŁłŃńÓóŚśŹźŻż]{6}/.test(anchor.visibleText));
}

function word(anchor: InspectedAnchor): { oldText: string; occurrence: number } {
  const match = /[A-Za-zĄąĆćĘęŁłŃńÓóŚśŹźŻż]{6,}/.exec(anchor.visibleText)!;
  return occurrenceOf(anchor.visibleText, match.index, match[0].length);
}

async function goodEdit(c: Case, anchor: InspectedAnchor) {
  return call(c, 'propose_edit', { anchorId: anchor.anchorId, ...word(anchor), newText: 'poprawna zmiana', reason: 'Zmiana testowa.' });
}

async function assertMemoryEqualsFile(c: Case): Promise<void> {
  const inMemory = await inspect(c);
  const fromFile = await inspect(await reopenCase(c));
  // Anchor ids of inserted paragraphs are renumbered when a file is opened again, so the texts are compared in order.
  assert.deepEqual(
    inMemory.anchors.map((anchor) => anchor.visibleText),
    fromFile.anchors.map((anchor) => anchor.visibleText),
    'inspect_document shows what the working copy file holds',
  );
  assert.equal(inMemory.trackedChanges.length, fromFile.trackedChanges.length);
  assert.equal(inMemory.comments.length, fromFile.comments.length);
}

for (const engine of ENGINES) {
  for (const [label, bad] of BAD_TEXTS) {
    test(`[${engine}] T-10 propose_edit with ${label} fails; the next valid edit applies and memory equals the file`, async (t) => {
      const c = await openCase(engine, 'umowa-lo');
      t.after(c.cleanup);
      const before = await inspect(c);
      const [first, second] = editableAnchors(before.anchors);

      const refused = await call(c, 'propose_edit', { anchorId: first.anchorId, ...word(first), newText: bad, reason: 'Zmiana testowa.' });
      assert.notEqual(refused.status, 'applied');
      const afterRefusal = await inspect(c);
      assert.equal(afterRefusal.anchors.find((a) => a.anchorId === first.anchorId)!.visibleText, first.visibleText);
      assert.equal(afterRefusal.docRevision, before.docRevision);

      const next = await goodEdit(c, second);
      assert.equal(next.status, 'applied', next.reason);
      const after = await inspect(c);
      assert.equal(after.docRevision, before.docRevision + 1);
      assert.ok(after.anchors.find((a) => a.anchorId === second.anchorId)!.visibleText.includes('poprawna zmiana'));
      assert.ok(!after.anchors.some((a) => a.visibleText.includes(bad)), 'the refused text is not in memory');
      await assertMemoryEqualsFile(c);
    });
  }

  test(`[${engine}] T-10 a new paragraph, a comment and a manual edit with U+0001 fail without poisoning the session`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const before = await inspect(c);
    const [first, second, third] = editableAnchors(before.anchors);
    const bad = 'x\u0001y';

    const insert = await call(c, 'propose_insert_paragraph', { afterAnchorId: first.anchorId, text: bad, reason: 'Nowa klauzula.' });
    assert.notEqual(insert.status, 'applied');
    const comment = await call(c, 'propose_comment', { anchorId: first.anchorId, quote: first.visibleText.slice(0, 6), body: bad });
    assert.notEqual(comment.status, 'applied');
    let manual: { result: { status: string } } | Error;
    try {
      manual = await c.hub.applyManualEdit(c.docId, first.anchorId, `${first.visibleText} ${bad}`);
    } catch (error) {
      manual = error as Error;
    }
    assert.ok(manual instanceof Error || manual.result.status !== 'applied');

    assert.equal((await goodEdit(c, second)).status, 'applied');
    const comment2 = await call(c, 'propose_comment', { anchorId: third.anchorId, quote: third.visibleText.slice(0, 6), body: 'Poprawny komentarz.' });
    assert.equal(comment2.status, 'applied', comment2.reason);
    const insert2 = await call(c, 'propose_insert_paragraph', { afterAnchorId: first.anchorId, text: 'Poprawna klauzula.', reason: 'Nowa klauzula.' });
    assert.equal(insert2.status, 'applied', insert2.reason);
    assert.ok(!(await inspect(c)).anchors.some((a) => a.visibleText.includes(bad)));
    await assertMemoryEqualsFile(c);
  });
}

const ILLEGAL = [
  ['U+0001', 'x\u0001y', 'U+0001'],
  ['U+000B', 'x\u000by', 'U+000B'],
  ['U+FFFE', 'x￾y', 'U+FFFE'],
  ['a lone high surrogate', 'x\ud800y', 'U+D800'],
  ['a lone low surrogate', 'x\udc00y', 'U+DC00'],
] as const;

for (const engine of ENGINES) {
  for (const [label, bad, code] of ILLEGAL) {
    test(`[${engine}] T-10 the validator refuses ${label} in newText, a new paragraph, a comment, a reply and a manual edit, with one sentence`, async (t) => {
      const c = await openCase(engine, 'umowa-lo');
      t.after(c.cleanup);
      const before = await inspect(c);
      const [first, second] = editableAnchors(before.anchors);
      const sentence = new RegExp(`^nie zastosowano: .*niedozwolony w XML.*${code.replace('+', '\\+')}`);

      const edit = await call(c, 'propose_edit', { anchorId: first.anchorId, ...word(first), newText: bad, reason: 'Zmiana testowa.' });
      assert.equal(edit.threw, undefined, 'the validator answers, the hub does not throw');
      assert.equal(edit.status, 'rejected');
      assert.match(edit.reason ?? '', sentence);

      const insert = await call(c, 'propose_insert_paragraph', { afterAnchorId: first.anchorId, text: bad, reason: 'Nowa klauzula.' });
      assert.equal(insert.threw, undefined);
      assert.equal(insert.status, 'rejected');
      assert.match(insert.reason ?? '', sentence);

      const comment = await call(c, 'propose_comment', { anchorId: first.anchorId, quote: first.visibleText.slice(0, 6), body: bad });
      assert.equal(comment.threw, undefined);
      assert.equal(comment.status, 'rejected');
      assert.match(comment.reason ?? '', sentence);

      const ok = await call(c, 'propose_comment', { anchorId: second.anchorId, quote: second.visibleText.slice(0, 6), body: 'Poprawny komentarz.' });
      assert.equal(ok.status, 'applied', ok.reason);
      const commentId = (await inspect(c)).comments[0].id;
      const reply = await call(c, 'propose_comment', { anchorId: second.anchorId, quote: second.visibleText.slice(0, 6), body: bad, replyToCommentId: commentId });
      assert.equal(reply.threw, undefined);
      assert.equal(reply.status, 'rejected');
      assert.match(reply.reason ?? '', sentence);

      const manual = await c.hub.applyManualEdit(c.docId, first.anchorId, `${first.visibleText} ${bad}`);
      assert.equal(manual.result.status, 'rejected');
      assert.match(manual.result.reason ?? '', /niedozwolony w XML/);

      const after = await inspect(c);
      assert.equal(after.docRevision, before.docRevision + 1, 'only the valid comment was a revision');
      assert.ok(!after.anchors.some((anchor) => anchor.visibleText.includes(bad)));
      const rejectedLog = c.hub.getSessionLogs(c.docId).filter((entry) => entry.status === 'rejected');
      assert.ok(rejectedLog.length >= 4, 'the refusals are in the session log');
      await assertMemoryEqualsFile(c);
    });
  }

  test(`[${engine}] T-10 valid but unusual text is still accepted (tab, Polish letters, emoji, non-breaking space)`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const [first] = editableAnchors((await inspect(c)).anchors);
    const answer = await call(c, 'propose_edit', { anchorId: first.anchorId, ...word(first), newText: 'zażółć\tgęślą 😀 jaźń €', reason: 'Zmiana testowa.' });
    assert.equal(answer.status, 'applied', answer.reason);
    await assertMemoryEqualsFile(c);
  });
}

for (const engine of ENGINES) {
  // A6 beyond the validator: a failure at save time (here a read-back check that throws once) must roll the
  // session back to its last good bytes, so the next valid edit applies and memory equals the file.
  test(`[${engine}] T-10 a save that fails after the edit reached memory leaves no trace; the next edit applies`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const before = await inspect(c);
    const [first, second] = editableAnchors(before.anchors);
    const session = (c.hub as unknown as { sessions: Map<string, { verify: (b: Uint8Array) => Promise<unknown> }> }).sessions.get(c.docId)!;
    const realVerify = session.verify.bind(session);
    let failures = 0;
    session.verify = async (bytes) => {
      if (failures++ === 0) throw new Error('symulowany błąd odczytu kontrolnego');
      return realVerify(bytes);
    };

    const failed = await call(c, 'propose_edit', { anchorId: first.anchorId, ...word(first), newText: 'zmiana utracona', reason: 'Zmiana testowa.' });
    assert.notEqual(failed.status, 'applied');
    assert.equal(failures, 1, 'the save reached the read-back check');
    const afterFailure = await inspect(c);
    assert.equal(afterFailure.anchors.find((a) => a.anchorId === first.anchorId)!.visibleText, first.visibleText, 'the failed edit is gone from memory');
    assert.equal(afterFailure.docRevision, before.docRevision);

    const next = await goodEdit(c, second);
    assert.equal(next.status, 'applied', next.reason);
    assert.ok(!(await inspect(c)).anchors.some((a) => a.visibleText.includes('zmiana utracona')));
    await assertMemoryEqualsFile(c);
  });

  test(`[${engine}] PROP-09 an author name with an XML-illegal character is refused with one sentence, at start and at export`, async (t) => {
    assert.throws(() => new LexDocxHubService(os.tmpdir(), 'r.pr. Jan\u000bKowalski'), /^Error: Nazwisko autora zawiera znak niedozwolony w XML \(U\+000B\)/);
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    await assert.rejects(c.hub.exportForClient(c.docId, 'redline', 'Anna\u0001Nowak'), /^Error: Nazwisko autora zawiera znak niedozwolony w XML \(U\+0001\)/);
  });
}
