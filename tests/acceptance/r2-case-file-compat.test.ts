/**
 * R2: the case file written by the folio engine keeps the Trop contract. X.asystent.session.json has the same
 * top-level fields, its metadata keys are only durable ids (chg_<w:id>, c_<w:id>, no `p_NNN:author`), and reopening
 * the same case folder (a new hub session) shows the flag and the reason at the same change.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { call, inspect, openCase, reopenCase } from './helpers';

test('R2 a case file written by folio is read again after a reopen with the flag at the same change', async (t) => {
  const c = await openCase('folio', 'umowa-lo');
  t.after(c.cleanup);
  const edit = await call(c, 'propose_edit', { anchorId: 'p_003', oldText: 'Wykonawca', occurrence: 1, newText: 'Zleceniobiorca', reason: 'Zgodnie z art. 627 k.c.' });
  assert.equal(edit.status, 'applied', edit.reason);
  const comment = await call(c, 'propose_comment', { anchorId: 'p_002', quote: 'Strony', body: 'Sprawdzić kary.', category: 'risk' });
  assert.equal(comment.status, 'applied', comment.reason);

  const sessionPath = c.workingPath.replace(/\.asystent\.docx$/, '.asystent.session.json');
  const sidecar = JSON.parse(fs.readFileSync(sessionPath, 'utf8')) as Record<string, unknown>;
  // R-WC2 adds `workingSha256`, `changeFingerprints` and D17 adds `paragraphIds` to the Trop case file without altering existing keys.
  assert.deepEqual(
    Object.keys(sidecar).sort(),
    ['changeFingerprints', 'changeReasons', 'commentMeta', 'decisions', 'docId', 'docRevision', 'fileName', 'log', 'mode', 'originalSha256', 'paragraphIds', 'savedAt', 'workingSha256'].sort(),
  );
  const changeKeys = Object.keys(sidecar.changeReasons as object);
  const commentKeys = Object.keys(sidecar.commentMeta as object);
  assert.ok(changeKeys.length > 0 && changeKeys.every((key) => /^chg_\d+$/.test(key)), `durable change keys: ${changeKeys.join(', ')}`);
  assert.ok(commentKeys.length === 1 && /^c_\d+$/.test(commentKeys[0]), `durable comment keys: ${commentKeys.join(', ')}`);

  const old = await reopenCase(c);
  const { trackedChanges, comments } = await inspect(old);
  const own = trackedChanges.filter((change) => change.author === 'Asystent') as unknown as Array<{ newText: string; reason: string; needsVerification: boolean }>;
  assert.deepEqual(own.map((change) => [change.newText, change.reason, change.needsVerification]), [['Zleceniobiorca', 'Zgodnie z art. 627 k.c.', true]]);
  const assistantComment = (comments as unknown as Array<{ author: string; category: string }>).find((thread) => thread.author === 'Asystent');
  assert.equal(assistantComment?.category, 'risk');
});
