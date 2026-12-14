/**
 * R3l (Sol's review of R3k, blockers 1 and 2): a change of another author that the lawyer's typing split is matched
 * by position. Only the change that disappeared may claim the parts, each part once, the parts sit where the change
 * was, in order, with only the lawyer's own tracked text between them; otherwise the save is refused.
 * Also kept as guards (Sol confirmed them on R3k): typing at either edge of the insertion is saved; removing a
 * fragment of it outright is refused.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { decodeXmlBytes } from '../../src/core/xml-text';
import { ENGINES, LAWYER, call, inspect, openCase, type Case } from './helpers';
import { bodyDocument } from './proposal-model';

/** Reproduce commit: fails before the fix (todo, so the suite stays green). */
const REPRO1: { todo?: string } = {};
const REPRO2: { todo?: string } = {};

async function editXml(c: Case, change: (xml: string) => string) {
  const wc = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(wc.bytes);
  const xml = decodeXmlBytes(await zip.file('word/document.xml')!.async('uint8array'), false);
  const next = change(xml);
  assert.notEqual(next, xml, 'the edit changed the document');
  zip.file('word/document.xml', next);
  return c.hub.editorSave(c.docId, wc.docRevision, await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

const LAWYER_INS = (id: number, text: string) =>
  `<w:ins w:id="${id}" w:author="${LAWYER}" w:date="2026-12-04T10:00:00Z"><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:ins>`;

/** Splits the n-th (0-based) insertion of `author` whose run text is `text` at `at`, with the lawyer's text between. */
function splitInsertion(xml: string, author: string, text: string, at: number, n: number, typed: string): string {
  const pattern = new RegExp(`(<w:ins\\b[^>]*w:author="${author}"[^>/]*>)((?:(?!</w:ins>)[\\s\\S])*?)<w:t([^>]*)>${text}</w:t>((?:(?!</w:ins>)[\\s\\S])*?)</w:ins>`, 'g');
  let seen = -1;
  return xml.replace(pattern, (whole, open: string, head: string, tAttrs: string, tail: string) => {
    seen += 1;
    if (seen !== n) return whole;
    return `${open}${head}<w:t xml:space="preserve">${text.slice(0, at)}</w:t></w:r></w:ins>${LAWYER_INS(9901, typed)}`
      + `${open.replace(/w:id="\d+"/, 'w:id="9902"')}<w:r><w:t${tAttrs}>${text.slice(at)}</w:t>${tail}</w:ins>`;
  });
}

for (const engine of ENGINES) {
  test(`[${engine}] R3l blocker 1: the parts of a split proposal keep its own reason, not that of an untouched proposal with the same text`, REPRO1, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchors = (await inspect(c)).anchors;
    const first = anchors.find((a) => a.visibleText.includes('Termin płatności'))!;
    const second = anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    // The split proposal comes first in the document, the untouched one later (it is matched last, so it wins).
    assert.equal((await call(c, 'propose_insert_paragraph', { afterAnchorId: first.anchorId, text: 'AlphaBeta', reason: 'Powod dzielony' })).status, 'applied');
    assert.equal((await call(c, 'propose_insert_paragraph', { afterAnchorId: second.anchorId, text: 'AlphaBeta', reason: 'Powod nietkniety' })).status, 'applied');
    const answer = await editXml(c, (xml) => splitInsertion(xml, 'Asystent', 'AlphaBeta', 5, 0, 'X'));
    assert.equal(answer.status, 'applied', 'reason' in answer ? answer.reason : '');
    const parts = (await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent' && /^(Alpha|Beta)$/.test(change.newText)) as Array<{ changeId: string; newText: string; reason?: string }>;
    assert.ok(parts.length >= 2, JSON.stringify(parts));
    for (const part of parts) assert.equal(part.reason, 'Powod dzielony', `${part.changeId} "${part.newText}"`);
    const untouched = (await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent' && change.newText === 'AlphaBeta') as Array<{ reason?: string }>;
    assert.equal(untouched.length, 1);
    assert.equal(untouched[0].reason, 'Powod nietkniety');
  });

  test(`[${engine}] R3l blocker 2: a split insertion whose part moves past another insertion is refused`, REPRO2, async (t) => {
    const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const D = 'w:date="2026-01-01T00:00:00Z"';
    const body = `<w:p>${run('Start ')}<w:ins w:id="1" w:author="Asystent" ${D}>${run('AlphaBeta')}</w:ins><w:ins w:id="2" w:author="Asystent" ${D}>${run('Gamma')}</w:ins>${run(' koniec.')}</w:p>`;
    const c = await openCase(engine, 'a1-lo', undefined, await bodyDocument(body));
    t.after(c.cleanup);
    const answer = await editXml(c, (xml) => xml.replace(
      /(<w:ins\b[^>]*w:author="Asystent"[^>/]*>)<w:r>(?:<w:rPr\/>)?<w:t[^>]*>AlphaBeta<\/w:t><\/w:r><\/w:ins>(<w:ins\b[^>]*w:author="Asystent"[^>/]*>)(<w:r>(?:<w:rPr\/>)?<w:t[^>]*>Gamma<\/w:t><\/w:r>)<\/w:ins>/,
      (_m, open1: string, open2: string, gamma: string) =>
        `${open1}${run('Alpha')}</w:ins>${LAWYER_INS(9901, 'X')}${open2}${gamma}</w:ins>${open1.replace(/w:id="\d+"/, 'w:id="9902"')}${run('Beta')}</w:ins>`,
    ));
    assert.equal(answer.status, 'rejected', 'Alpha [X] Gamma Beta changes the order of the assistant\'s text');
  });

  test(`[${engine}] R3l guard: typing at either edge of an assistant insertion is saved; removing a fragment of it is refused`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
    assert.equal((await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'r' })).status, 'applied');
    const removed = await editXml(c, (xml) => xml.replace(/>trzech</, '>trz<'));
    assert.equal(removed.status, 'rejected', 'removing "ech" from the assistant insertion is refused');
    const edge = await editXml(c, (xml) => xml.replace(/(<w:ins\b[^>]*w:author="Asystent"[^>/]*>)((?:(?!<\/w:ins>)[\s\S])*?>trzech<(?:(?!<\/w:ins>)[\s\S])*?<\/w:ins>)/, (_m, open: string, rest: string) => `${LAWYER_INS(9903, 'nowych ')}${open}${rest}${LAWYER_INS(9904, ' egz.')}`));
    assert.equal(edge.status, 'applied', 'reason' in edge ? edge.reason : '');
  });
}
