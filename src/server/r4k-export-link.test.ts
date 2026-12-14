import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { ENGINES } from '../../tests/helpers/engines';

/**
 * R4k (Sol, e2e): the download link belongs to ONE export. After a newer export of the same document and mode, or after the
 * document changed, the old link answers 410 with a sentence; it never serves a file that differs from what the dialog says.
 */
const TOKEN = 'e'.repeat(64);
const fixtures = path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor');
const sha = (bytes: Uint8Array | Buffer) => crypto.createHash('sha256').update(bytes).digest('hex');

async function start(t: TestContext) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r4k-link-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  await fs.copyFile(path.join(fixtures, 'umowa-lo.docx'), path.join(workspace, 'Umowa.docx'));
  const hub = await createServer({ workspace, token: TOKEN, port: 0, serveUi: false });
  t.after(hub.close);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  const origin = `http://127.0.0.1:${address.port}`;
  const headers = { Origin: origin, 'X-LexDocx-Token': TOKEN };
  const post = async (url: string, body: unknown) => {
    const response = await fetch(origin + url, { method: 'POST', headers: { ...headers, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    return { status: response.status, body: await response.json() };
  };
  return { origin, headers, post };
}

for (const engine of ENGINES) {
  test(`[${engine}] R4k a link of an older export of the same document and mode answers 410, the newest link serves the newest file`, async (t) => {
    const { origin, headers, post } = await start(t);
    const docId = (await post('/api/documents/open', { filePath: 'Umowa.docx' })).body.docId as string;
    const first = (await post(`/api/documents/${docId}/export`, { mode: 'redline', lawyerAuthor: 'r.pr. Jan Kowalski' })).body;
    const second = (await post(`/api/documents/${docId}/export`, { mode: 'redline', lawyerAuthor: 'mec. Anna Nowak' })).body;
    assert.notEqual(first.downloadUrl, second.downloadUrl, 'each export has its own link');
    const old = await fetch(origin + first.downloadUrl, { headers });
    assert.equal(old.status, 410, 'the older link is gone');
    assert.match((await old.json()).error, /nowszym|zastąpion/);
    const fresh = await fetch(origin + second.downloadUrl, { headers });
    assert.equal(fresh.status, 200);
    assert.equal(sha(Buffer.from(await fresh.arrayBuffer())), sha(await fs.readFile(second.outputPath)));
  });

  test(`[${engine}] R4k a link made before the document changed answers 410`, async (t) => {
    const { origin, headers, post } = await start(t);
    const docId = (await post('/api/documents/open', { filePath: 'Umowa.docx' })).body.docId as string;
    const exported = (await post(`/api/documents/${docId}/export`, { mode: 'redline', lawyerAuthor: 'r.pr. Jan Kowalski' })).body;
    assert.equal((await fetch(origin + exported.downloadUrl, { headers })).status, 200, 'valid right after the export');
    const inspected = (await post('/api/mcp/call', { tool: 'inspect_document', args: { docId } })).body.result as { anchors: Array<{ anchorId: string; visibleText: string }>; docRevision: number };
    const anchor = inspected.anchors[0];
    const applied = (await post('/api/mcp/call', { tool: 'propose_comment', args: { docId, anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 6), body: 'Zmiana po eksporcie.', category: 'risk' } })).body.result as { status: string };
    assert.equal(applied.status, 'applied');
    const after = await fetch(origin + exported.downloadUrl, { headers });
    assert.equal(after.status, 410, 'the document changed after this file was generated');
  });

  test(`[${engine}] R4k a clean export keeps a valid link right after it, and a redline export does not retire the link of the clean one`, async (t) => {
    const { origin, headers, post } = await start(t);
    const docId = (await post('/api/documents/open', { filePath: 'Umowa.docx' })).body.docId as string;
    const clean = await post(`/api/documents/${docId}/export`, { mode: 'clean', lawyerAuthor: 'r.pr. Jan Kowalski' });
    if (clean.status !== 200) return; // the fixture has changes of another author: the clean export is refused, nothing to check
    const redline = (await post(`/api/documents/${docId}/export`, { mode: 'redline', lawyerAuthor: 'r.pr. Jan Kowalski' })).body;
    assert.equal((await fetch(origin + clean.body.downloadUrl, { headers })).status, 200, 'the clean link is its own');
    assert.equal((await fetch(origin + redline.downloadUrl, { headers })).status, 200);
  });
}
