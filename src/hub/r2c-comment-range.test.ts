/**
 * R2c (finding 3): the text a foreign comment covers is part of the comment's identity. A save that moves the
 * comment's start marker past its quoted run (the range collapses) is refused, on both engines.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { call, ENGINES, inspect, openCase } from '../../tests/acceptance/helpers';
import type { EngineSession } from '../core/engine-session';

for (const engine of ENGINES) {
  test(`R2c ${engine} (finding 3): moving a foreign comment's range start past its quoted run is refused`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    await c.hub.saveWorkingCopy(c.docId);
    const before = fs.readFileSync(c.workingPath);
    const threads = (await inspect(c)).comments.length;
    const session = (c.hub as unknown as { sessions: Map<string, EngineSession> }).sessions.get(c.docId)!;
    const serialize = session.serialize.bind(session);
    let moved = false;
    session.serialize = async () => {
      const bytes = await serialize();
      if (moved) return bytes;
      const zip = await JSZip.loadAsync(bytes);
      const xml = await zip.file('word/document.xml')!.async('string');
      const next = xml.replace(/(<w:commentRangeStart\b[^>]*w:id="0"[^>]*\/>)(<w:r\b[^>]*>[\s\S]*?<\/w:r>)/, '$2$1');
      moved = next !== xml;
      zip.file('word/document.xml', next);
      return zip.generateAsync({ type: 'uint8array' });
    };
    const answer = await call(c, 'propose_comment', { anchorId: 'p_002', quote: 'Strony', body: 'Nowa uwaga.' });
    assert.ok(moved, 'the mutant moved the marker');
    assert.equal(answer.status, 'rejected');
    assert.equal(answer.reason, 'nie zastosowano: ta operacja zmieniłaby zmianę lub komentarz innego autora (Recenzent Testowy) w miejscu p_002.');
    assert.equal(fs.readFileSync(c.workingPath).equals(before), true, 'the working copy did not change');
    session.serialize = serialize;
    assert.equal((await inspect(c)).comments.length, threads, 'memory holds no new comment');
  });
}
