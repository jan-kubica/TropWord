/**
 * R3k D2 (owner decision): the lawyer may type and format inside a pending insertion of the assistant; the typing is
 * tracked under the lawyer's name. Contract: afterwards the insertion's changeIds and its verification flag
 * ("do sprawdzenia") are still listed (inspect_document and the session JSON); when the insertion splits into parts,
 * the flag covers every part of the assistant.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { decodeXmlBytes } from '../../src/core/xml-text';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';

/** Reproduce commit: fails before the fix (reported as todo so the suite stays green). */
const REPRO: { todo?: string } = {};

const SENTENCE = 'Zgodnie z art. 471 k.c. strona odpowiada za szkodę.';

for (const engine of ENGINES) {
  test(`[${engine}] R3k D2 typing inside a pending assistant insertion is saved; its changeIds and verification flag stay on every assistant part`, REPRO, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    const inserted = await call(c, 'propose_insert_paragraph', { afterAnchorId: anchor.anchorId, text: SENTENCE, reason: 'Odpowiedzialność' });
    assert.equal(inserted.status, 'applied', inserted.reason);
    const before = (await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent') as Array<{ changeId: string; needsVerification?: boolean; newText: string }>;
    assert.ok(before.length > 0);
    assert.ok(before.some((change) => change.needsVerification), 'the citation sets the flag');
    const wc = await c.hub.getWorkingCopy(c.docId);
    const zip = await JSZip.loadAsync(wc.bytes);
    const xml = decodeXmlBytes(await zip.file('word/document.xml')!.async('uint8array'), false);
    // The lawyer types "bezpośrednio " before "odpowiada", inside the assistant's insertion (window-like markup).
    const typed = xml.replace(
      /(<w:ins\b[^>]*w:author="Asystent"[^>/]*>)((?:(?!<\/w:ins>)[\s\S])*?)<w:t([^>]*)>([^<]*?)strona odpowiada([^<]*)<\/w:t>((?:(?!<\/w:ins>)[\s\S])*?)<\/w:ins>/,
      (_m, open: string, head: string, tAttrs: string, pre: string, post: string, tail: string) =>
        `${open}${head}<w:t xml:space="preserve">${pre}strona </w:t></w:r></w:ins>`
        + `<w:ins w:id="9901" w:author="${LAWYER}" w:date="2026-12-04T10:00:00Z"><w:r><w:t xml:space="preserve">bezpośrednio </w:t></w:r></w:ins>`
        + `${open.replace(/w:id="\d+"/, 'w:id="9902"')}<w:r><w:t${tAttrs}>odpowiada${post}</w:t>${tail}</w:ins>`,
    );
    assert.notEqual(typed, xml, 'the lawyer typed inside the insertion');
    zip.file('word/document.xml', typed);
    const answer = await c.hub.editorSave(c.docId, wc.docRevision, await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
    assert.equal(answer.status, 'applied', 'reason' in answer ? answer.reason : '');
    const after = await inspect(c);
    const assistant = after.trackedChanges.filter((change) => change.author === 'Asystent') as Array<{ changeId: string; needsVerification?: boolean; newText: string }>;
    const lawyer = after.trackedChanges.filter((change) => change.author === LAWYER);
    assert.ok(lawyer.some((change) => change.newText.includes('bezpośrednio')), 'the typing is the lawyer\'s tracked insertion');
    for (const change of before) assert.ok(assistant.some((now) => now.changeId === change.changeId), `${change.changeId} is still listed`);
    assert.ok(assistant.length >= before.length);
    for (const part of assistant.filter((change) => /odpowiada|Zgodnie/.test(change.newText))) {
      assert.equal(part.needsVerification, true, `the flag covers the part "${part.newText}" (${part.changeId})`);
    }
    const sidecar = fs.readFileSync(c.hub.getDocument(c.docId)!.sessionPath, 'utf8');
    const flagged = assistant.filter((change) => /odpowiada|Zgodnie/.test(change.newText));
    for (const part of flagged) assert.ok(sidecar.includes(part.changeId), `the session JSON lists ${part.changeId}`);
  });
}
