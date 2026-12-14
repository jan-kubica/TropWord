import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { decodeXmlBytes } from '../../src/core/xml-text';
import { documentSegments, revisionSummaries, viewA } from '../../src/core/revision-views';
import { ENGINES, LAWYER, call, inspect, openCase, partText, workingParts, type Case } from './helpers';
import { bodyDocument, paragraphsDocument } from './proposal-model';

const ASSISTANT = 'Asystent';
const DATE = '2026-01-01T00:00:00Z';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const insertion = (id: number, author: string, text: string) =>
  `<w:ins w:id="${id}" w:author="${author}" w:date="${DATE}">${run(text)}</w:ins>`;

async function saveXml(c: Case, edit: (xml: string) => string) {
  const wc = await c.hub.getWorkingCopy(c.docId);
  const zip = await JSZip.loadAsync(wc.bytes);
  const xml = decodeXmlBytes(await zip.file('word/document.xml')!.async('uint8array'), false);
  const edited = edit(xml);
  assert.notEqual(edited, xml, 'the edit changed document.xml');
  zip.file('word/document.xml', edited);
  return c.hub.editorSave(c.docId, wc.docRevision, await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

const alphaBeta = /(<w:ins\b[^>]*w:author="Asystent"[^>/]*>)((?:(?!<\/w:ins>)[\s\S])*?<w:t[^>]*>)AlphaBeta(<\/w:t>(?:(?!<\/w:ins>)[\s\S])*?<\/w:ins>)/;

for (const engine of ENGINES) {
  test(`[${engine}] R3m: splitting an imported insertion leaves its parts without the twin's reason`, async (t) => {
    const body = `<w:p>${run('Start ')}${insertion(1, ASSISTANT, 'AlphaBeta')}${run(' koniec')}</w:p><w:p>${run('Drugi akapit')}</w:p>`;
    const c = await openCase(engine, 'r3m', undefined, await bodyDocument(body));
    t.after(c.cleanup);
    const anchor = (await inspect(c)).anchors.find((a) => a.visibleText === 'Drugi akapit')!;
    const reason = 'Powod blizniaka';
    const proposal = await call(c, 'propose_insert_paragraph', { afterAnchorId: anchor.anchorId, text: 'AlphaBeta', reason });
    assert.equal(proposal.status, 'applied', proposal.reason);
    const saved = await saveXml(c, (xml) => xml.replace(alphaBeta, (_whole, open: string, head: string, tail: string) =>
      `${open}${head}Alpha${tail}${insertion(9901, LAWYER, 'X')}${open.replace(/w:id="\d+"/, 'w:id="9902"')}${head}Beta${tail}`));
    assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');

    const changes = (await inspect(c)).trackedChanges.filter((change) => change.author === ASSISTANT) as Array<{
      newText: string; reason?: string;
    }>;
    const parts = changes.filter((change) => /^(Alpha|Beta)$/.test(change.newText));
    assert.deepEqual(parts.map(({ newText }) => newText).sort(), ['Alpha', 'Beta']);
    for (const part of parts) assert.equal(part.reason, '', part.newText);
    assert.deepEqual(changes.filter((change) => change.newText === 'AlphaBeta').map(({ reason }) => reason), [reason]);
  });
}

for (const engine of ENGINES) {
  for (const edit of ['inside', 'end', 'Enter'] as const) {
    for (const action of ['accept', 'reject'] as const) {
      test(`[${engine}] R3m: ${action} an inserted paragraph after ${edit}`, async (t) => {
        const c = await openCase(engine, 'r3m', undefined, await paragraphsDocument(['Przed.', 'Po.']));
        t.after(c.cleanup);
        const [{ anchorId }] = (await inspect(c)).anchors;
        const proposal = await call(c, 'propose_insert_paragraph', { afterAnchorId: anchorId, text: 'AlphaBeta', reason: 'Próba' });
        assert.equal(proposal.status, 'applied', proposal.reason);
        const saved = await saveXml(c, (xml) => editInsertedParagraph(xml, edit));
        assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');

        const pending = (await inspect(c)).trackedChanges.filter(({ author }) => author === ASSISTANT);
        assert.ok(pending.length > 0);
        const picked = pending.find(({ changeId }) => proposal.changeId === changeId) ?? pending[0];
        const ids = engine === 'folio' ? [picked.changeId] : pending.map(({ changeId }) => changeId);
        for (const id of ids) {
          const { result } = await c.hub.resolveChange(c.docId, id, action);
          assert.equal(result.status, 'applied', result.reason);
        }
        const after = await inspect(c);
        assert.equal(after.trackedChanges.filter(({ author }) => author === ASSISTANT).length, 0);
        const { law, doc } = await decidedParagraph(c);
        // On rejection, Folio removes the assistant's mark so the lawyer's text joins the following
        // paragraph. Folio leaves the lawyer's Enter pending.
        const accepted = { inside: 'AlphaXBeta\n', end: 'AlphaBeta egz.\n', Enter: 'Alpha\nBeta\n' };
        const rejected = { inside: 'X', end: ' egz.', Enter: '\n' };
        const contents = action === 'accept' ? accepted[edit] : rejected[edit];
        const expected = `Przed.\n${contents}Po.\n`;
        assert.equal(doc, expected);
        assert.deepEqual(law, [{ id: 9901, text: rejected[edit] }]);
        const journal = c.hub.getDecisionLog(c.docId).flatMap(({ changeIds }) => changeIds);
        const expectedIds = [proposal.changeId, 'chg_1', ...(edit !== 'end' ? ['chg_9902'] : [])];
        assert.deepEqual(journal.sort(), expectedIds.sort());
      });
    }
  }
}

function editInsertedParagraph(xml: string, edit: 'inside' | 'end' | 'Enter'): string {
  const match = alphaBeta.exec(xml);
  assert.ok(match, 'the assistant inserted the paragraph text as a revision');
  const [whole, open, head, tail] = match;
  const left = `${open}${head}Alpha${tail}`;
  const right = `${open.replace(/w:id="\d+"/, 'w:id="9902"')}${head}Beta${tail}`;
  if (edit === 'inside') return xml.replace(whole, `${left}${insertion(9901, LAWYER, 'X')}${right}`);
  if (edit === 'end') return xml.replace(whole, whole + insertion(9901, LAWYER, ' egz.'));

  const paragraphStart = Math.max(xml.lastIndexOf('<w:p ', match.index), xml.lastIndexOf('<w:p>', match.index));
  const openEnd = xml.indexOf('>', paragraphStart) + 1;
  const paragraphOpen = xml.slice(paragraphStart, openEnd);
  const oldProperties = xml.slice(openEnd, match.index);
  const assistantMark = /<w:ins\b[^>]*\/>/.exec(oldProperties)?.[0];
  const lawyerMark = `<w:ins w:id="9901" w:author="${LAWYER}" w:date="${DATE}"/>`;
  const newOpen = paragraphOpen.replace(/w14:paraId="[0-9A-Fa-f]+"/, 'w14:paraId="7E0000A1"');
  const leftProperties = assistantMark
    ? oldProperties.replace(assistantMark, lawyerMark)
    : oldProperties.replace(/<w:pPr\s*\/>|<\/w:pPr>|$/, (ending) =>
      `${ending.startsWith('</') ? '' : '<w:pPr>'}<w:rPr>${lawyerMark}</w:rPr></w:pPr>`);
  return xml.slice(0, openEnd) + leftProperties + left + '</w:p>' +
    newOpen + oldProperties + right + xml.slice(match.index + whole.length);
}

async function decidedParagraph(c: Case) {
  const parts = await workingParts(c);
  const segments = documentSegments(partText(parts, 'word/document.xml'));
  return {
    doc: viewA(segments),
    law: revisionSummaries(segments).filter(({ author }) => author === LAWYER).map(({ id, text }) => ({ id, text })),
  };
}

for (const engine of ENGINES) {
  test(`[${engine}] R3m: swapping adjacent assistant insertions is refused`, async (t) => {
    const { c, first, second } = await adjacentInsertions(engine);
    t.after(c.cleanup);
    const saved = await saveXml(c, (xml) => xml.replace(first + second, second + first));
    assert.equal(saved.status, 'rejected');
    assert.match('reason' in saved ? saved.reason : '', /Zapis zmienia kolejność oczekujących wstawień innych autorów/);
    assert.deepEqual((await inspect(c)).anchors.map(({ visibleText }) => visibleText), ['Start AlphaBetaGamma koniec']);
  });

  for (const where of ['before', 'between', 'after'] as const) {
    test(`[${engine}] R3m: typing ${where} adjacent assistant insertions is saved`, async (t) => {
      const { c, first, second } = await adjacentInsertions(engine);
      t.after(c.cleanup);
      const typed = insertion(9901, LAWYER, 'X');
      const edits = { before: typed + first + second, between: first + typed + second, after: first + second + typed };
      const saved = await saveXml(c, (xml) => xml.replace(first + second, edits[where]));
      assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
      const { anchors, trackedChanges } = await inspect(c);
      const expected = { before: 'XAlphaBetaGamma', between: 'AlphaBetaXGamma', after: 'AlphaBetaGammaX' };
      assert.deepEqual(anchors.map(({ visibleText }) => visibleText), [`Start ${expected[where]} koniec`]);
      assert.deepEqual(trackedChanges.filter(({ author }) => author === LAWYER).map(({ newText }) => newText), ['X']);
    });
  }
}

async function adjacentInsertions(engine: Case['engine']) {
  const first = insertion(1, ASSISTANT, 'AlphaBeta');
  const second = insertion(2, ASSISTANT, 'Gamma');
  const body = `<w:p>${run('Start ')}${first}${second}${run(' koniec')}</w:p>`;
  const c = await openCase(engine, 'r3m', undefined, await bodyDocument(body));
  return { c, first, second };
}
