import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { documentXml } from './folio-engine-session';
import { LexDocxHubService } from '../hub/hub-service';
import { createServer } from '../../server';
import type { ParagraphBlock } from './types';

async function docxWith(text: string): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

test('PERF1 documentXml decodes once per Uint8Array instance and never serves stale XML for other bytes', async () => {
  const a = await docxWith('Alfa');
  const b = await docxWith('Beta');
  const first = documentXml(a);
  assert.equal(documentXml(a), first, 'same instance => same cached promise');
  assert.match(await first, /Alfa/);
  assert.match(await documentXml(b), /Beta/);
  assert.match(await documentXml(a), /Alfa/);
  const copy = new Uint8Array(a);
  assert.notEqual(documentXml(copy), first, 'a copy is a different instance and is decoded on its own');
  assert.equal(await documentXml(await (async () => { const z = new JSZip(); z.file('x.txt', '1'); return z.generateAsync({ type: 'uint8array' }); })()), '');
});

test('PERF1 audit memo is reused only for identical (model, revision, flags, checks, orphan option)', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-perf1-'));
  try {
    const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski');
    await hub.ensureSampleContracts();
    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const { docId, model } = opened;
    const base = hub.auditForTest(docId, model);
    assert.equal(hub.auditForTest(docId, model), base, 'unchanged => memo hit');
    const orphans = hub.auditForTest(docId, model, undefined, { includeOrphanSpaces: true });
    assert.notEqual(orphans, base, 'includeOrphanSpaces is part of the key');
    assert.equal(hub.auditForTest(docId, model, undefined, { includeOrphanSpaces: true }), orphans);
    assert.notEqual(hub.auditForTest(docId, model, ['definitions']), orphans, 'checks are part of the key');
    const all = hub.auditForTest(docId, model);
    model.docRevision += 1;
    assert.notEqual(hub.auditForTest(docId, model), all, 'docRevision change => recomputed');
    // a verification flag flipped without a revision bump must not be served stale
    const fresh = hub.auditForTest(docId, model);
    const ins = model.blocks
      .filter((block): block is ParagraphBlock => block.kind === 'paragraph')
      .flatMap((p) => p.segments)
      .find((seg) => seg.type === 'ins' && !seg.verifications?.length);
    assert.ok(ins && ins.type === 'ins', 'sample contract has a tracked insertion');
    const before = fresh.summary.openVerificationFlags;
    ins.needsVerification = !ins.needsVerification;
    const after = hub.auditForTest(docId, model);
    assert.notEqual(after, fresh);
    assert.notEqual(after.summary.openVerificationFlags, before);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('PERF1 static UI: /assets/* is immutable, index.html is no-cache', async (t) => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-perf1-ui-'));
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-perf1-ws-'));
  t.after(() => { fs.rmSync(root, { recursive: true, force: true }); fs.rmSync(workspace, { recursive: true, force: true }); });
  fs.mkdirSync(path.join(root, 'assets'));
  fs.writeFileSync(path.join(root, 'index.html'), '<!doctype html><title>UI</title>');
  fs.writeFileSync(path.join(root, 'assets', 'app-abc123.js'), 'console.log(1)');
  const hub = await createServer({ workspace, port: 0, token: 'e'.repeat(64), uiDir: root, serveUi: true });
  t.after(hub.close);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const asset = await fetch(`${origin}/assets/app-abc123.js`);
  assert.equal(asset.status, 200);
  assert.equal(asset.headers.get('cache-control'), 'public, max-age=31536000, immutable');
  const index = await fetch(`${origin}/index.html`);
  assert.equal(index.status, 200);
  assert.equal(index.headers.get('cache-control'), 'no-cache');
  const rootPage = await fetch(`${origin}/`);
  assert.equal(rootPage.headers.get('cache-control'), 'no-cache');
});
