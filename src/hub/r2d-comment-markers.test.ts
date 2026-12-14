/**
 * R2d (B2, S2): a foreign comment's markers keep their place: the paragraph (w14:paraId) and the character offset
 * in it (tabs and breaks count). A save that moves them onto a copy of the quoted text, or past a tab, is refused;
 * the same markers written with other (valid) quoting are the same markers.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { call, ENGINES, fixtureBytes, inspect, LAWYER, openCase } from '../../tests/acceptance/helpers';
import type { EngineSession } from '../core/engine-session';
import type { EngineKind } from '../../tests/helpers/engines';

const QUOTED = '<w:t>w wysokości 10% wynagrodzenia</w:t>';

async function withMutantSave(engine: EngineKind, mutate: (xml: string) => string, t: { after: (fn: () => void) => void }) {
  const c = await openCase(engine, 'recenzja-lo');
  t.after(c.cleanup);
  await c.hub.saveWorkingCopy(c.docId);
  const before = fs.readFileSync(c.workingPath);
  const session = (c.hub as unknown as { sessions: Map<string, EngineSession> }).sessions.get(c.docId)!;
  const serialize = session.serialize.bind(session);
  let mutated = false;
  session.serialize = async () => {
    const bytes = await serialize();
    if (mutated) return bytes;
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    const next = mutate(xml);
    mutated = next !== xml;
    zip.file('word/document.xml', next);
    return zip.generateAsync({ type: 'uint8array' });
  };
  const answer = await call(c, 'propose_comment', { anchorId: 'p_002', quote: 'Strony', body: 'Nowa uwaga.' });
  session.serialize = serialize;
  return { answer, mutated, unchanged: fs.readFileSync(c.workingPath).equals(before) };
}

const foreignSentence = /^nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora \((Recenzent Testowy|Jan Kowalski)\) w miejscu p_002\.$/;

for (const engine of ENGINES) {
  test(`R2d ${engine} (B2): markers moved onto a copy of the quoted run right after the range are refused`, async (t) => {
    const { answer, mutated, unchanged } = await withMutantSave(engine, (xml) => {
      const run = new RegExp(`<w:r>(?:(?!</w:r>)[\\s\\S])*?${QUOTED}</w:r>`);
      const start = /<w:commentRangeStart\b[^>]*w:id="0"[^>]*\/>/;
      const end = /<w:commentRangeEnd\b[^>]*w:id="0"[^>]*\/>/;
      const quoted = run.exec(xml)?.[0];
      const startTag = start.exec(xml)?.[0];
      const endTag = end.exec(xml)?.[0];
      if (!quoted || !startTag || !endTag) return xml;
      // The original run stays without markers; at the old end: start, a copy of the quoted run, end.
      return xml.replace(startTag, '').replace(endTag, `${startTag}${quoted}${endTag}`);
    }, t);
    assert.ok(mutated, 'the mutant moved the markers');
    assert.equal(answer.status, 'rejected', 'refused');
    assert.match(answer.reason ?? '', foreignSentence);
    assert.ok(unchanged, 'the working copy did not change');
  });

  test(`R2d ${engine} (B2): a range start moved before the tab in front of it is refused`, async (t) => {
    const { answer, mutated, unchanged } = await withMutantSave(engine, (xml) =>
      xml.replace(/(<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:tab\/><\/w:r>)(<w:commentRangeStart\b[^>]*w:id="0"[^>]*\/>)/, '$2$1'), t);
    assert.ok(mutated, 'the mutant moved the start marker');
    assert.equal(answer.status, 'rejected', 'refused');
    assert.match(answer.reason ?? '', foreignSentence);
    assert.ok(unchanged, 'the working copy did not change');
  });

  test(`R2d ${engine} (S2): a foreign range end quoted with apostrophes does not block a comment elsewhere`, async (t) => {
    const zip = await JSZip.loadAsync(fixtureBytes('recenzja-lo'));
    const xml = await zip.file('word/document.xml')!.async('string');
    const next = xml.replace(/<w:commentRangeEnd w:id="0"\/>/, "<w:commentRangeEnd w:id='0'/>");
    assert.notEqual(next, xml, 'the synthetic change applied');
    zip.file('word/document.xml', next);
    const c = await openCase(engine, 'apostrofy', LAWYER, await zip.generateAsync({ type: 'nodebuffer' }));
    t.after(c.cleanup);
    const answer = await call(c, 'propose_comment', { anchorId: 'p_002', quote: 'Strony', body: 'Nowa uwaga.' });
    assert.equal(answer.status, 'applied', answer.reason);
    assert.ok((await inspect(c)).comments.length >= 2);
  });
}
