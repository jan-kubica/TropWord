/**
 * R5-2: a session file written by an older version carries the statuses `checked-found` / `not-found` (with hyphens).
 * The contract with Trop and the case file say `checked_found` / `not_found` (field `verification`, statuses with underscores).
 * The old engine rewrote them when it saved; folio read them right (the window showed `checked_found`) but kept the raw
 * metadata it was given and wrote it back unchanged, so the file on disk stayed in the old spelling for ever.
 *
 * Runs on both engines: the result after a save must be the same.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { LexDocxHubService } from './hub-service';
import { validPackage } from '../../tests/helpers/valid-package';
import { ENGINES } from '../../tests/acceptance/helpers';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

for (const engine of ENGINES) {
  test(`[${engine}] R5-2 legacy verification statuses are rewritten in the session file (changes, comments, log)`, async (t) => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-docx-r5-legacy-'));
    t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
    fs.writeFileSync(path.join(dir, 'Test.docx'), await validPackage({
      'word/document.xml': `${HEAD}<w:document ${W}><w:body>` +
        '<w:p><w:commentRangeStart w:id="3"/><w:r><w:t xml:space="preserve">Przed </w:t></w:r><w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>' +
        '<w:ins w:id="7" w:author="Asystent"><w:r><w:t>art. 471 k.c.</w:t></w:r></w:ins></w:p></w:body></w:document>',
      'word/comments.xml': `${HEAD}<w:comments ${W}><w:comment w:id="3" w:author="Asystent" w:initials="A"><w:p><w:r><w:t>Cytat z art. 471 k.c.</w:t></w:r></w:p></w:comment></w:comments>`,
    }));
    const hub = new LexDocxHubService(dir, undefined);
    const { docId, model } = await hub.openDocument('Test.docx');
    await hub.saveWorkingCopy(docId);
    const sidecar = JSON.parse(fs.readFileSync(model.sessionPath, 'utf8'));
    const words = '  Weryfikator potwierdził cytat.\n';
    const legacy = (status: string) => ({ citation: { kind: 'act', text: 'art. 471 k.c.' }, checks: [{ check: 'quotation', status }], words });
    sidecar.changeReasons.chg_7 = {
      reason: 'Próba migracji', legalBasis: [], needsVerification: true, detectedCitations: [],
      verifications: [legacy('checked-found')],
    };
    sidecar.commentMeta = {
      ...sidecar.commentMeta,
      c_3: { quote: 'Przed', category: 'question', legalBasis: [], needsVerification: true, detectedCitations: [], verifications: [legacy('not-found')] },
    };
    sidecar.log = [{
      id: 'legacy', timestamp: '2026-01-01T10:00:00Z', tool: 'propose_edit', status: 'applied', summary: 'Próba',
      verifications: [legacy('not-found')],
    }];
    fs.writeFileSync(model.sessionPath, JSON.stringify(sidecar));

    const resumed = new LexDocxHubService(dir, undefined);
    const opened = await resumed.openDocument('Test.docx');
    const [change] = opened.snapshot.trackedChanges;
    assert.equal(change.verifications[0].checks[0].status, 'checked_found');
    assert.equal(change.verifications[0].words, words);
    assert.equal(change.needsVerification, false);
    await resumed.saveWorkingCopy(docId);

    const written = fs.readFileSync(model.sessionPath, 'utf8');
    assert.doesNotMatch(written, /"(?:checked-found|not-found)"/);
    const parsed = JSON.parse(written);
    assert.equal(parsed.changeReasons.chg_7.verifications[0].checks[0].status, 'checked_found');
    assert.equal(parsed.commentMeta.c_3.verifications[0].checks[0].status, 'not_found');
    assert.equal(parsed.log[0].verifications[0].checks[0].status, 'not_found');
    assert.equal(parsed.changeReasons.chg_7.verifications[0].words, words, 'the words of the verifier are kept verbatim');
  });
}
