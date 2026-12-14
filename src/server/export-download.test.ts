import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { ENGINES } from '../../tests/helpers/engines';

/**
 * T-23 (EKS-10, A3): the export is downloaded by document and mode, never by a bare file name. Two cases with the same
 * file name in different folders keep their own files; Polish names arrive with filename*=UTF-8''...
 */
const TOKEN = 'd'.repeat(64);
const fixtures = path.join(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor');
const sha = (bytes: Uint8Array | Buffer) => crypto.createHash('sha256').update(bytes).digest('hex');

async function start(t: TestContext) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r4-download-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  await fs.mkdir(path.join(workspace, 'sprawa-A'));
  await fs.copyFile(path.join(fixtures, 'umowa-lo.docx'), path.join(workspace, 'Umowa_współpracy.docx'));
  await fs.copyFile(path.join(fixtures, 'a1-lo.docx'), path.join(workspace, 'Umowa.docx'));
  await fs.copyFile(path.join(fixtures, 'recenzja-lo.docx'), path.join(workspace, 'sprawa-A', 'Umowa.docx'));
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
  return { workspace, origin, headers, post };
}

for (const engine of ENGINES) {
  test(`[${engine}] T-23 the download is the export of this case: two files named Umowa.docx and a Polish name`, async (t) => {
    const { workspace, origin, headers, post } = await start(t);
    const exported = new Map<string, { downloadUrl: string; outputPath: string; outputFileName: string }>();
    for (const file of ['Umowa_współpracy.docx', 'sprawa-A/Umowa.docx', 'Umowa.docx']) {
      const opened = await post('/api/documents/open', { filePath: file });
      assert.equal(opened.status, 200, JSON.stringify(opened.body));
      const result = await post(`/api/documents/${opened.body.docId}/export`, { mode: 'redline', lawyerAuthor: 'r.pr. Jan Kowalski' });
      assert.equal(result.status, 200, JSON.stringify(result.body));
      exported.set(file, result.body);
    }
    const hashes = new Set<string>();
    for (const [file, result] of exported) {
      assert.ok(result.downloadUrl.startsWith('/api/documents/'), `${file}: ${result.downloadUrl}`);
      const response = await fetch(origin + result.downloadUrl, { headers });
      assert.equal(response.status, 200, file);
      const served = Buffer.from(await response.arrayBuffer());
      assert.equal(sha(served), sha(await fs.readFile(result.outputPath)), `${file}: the served bytes are the export of this case`);
      assert.ok(result.outputPath.startsWith(workspace) || result.outputPath.includes(path.basename(workspace)));
      const disposition = response.headers.get('Content-Disposition')!;
      assert.ok(disposition.includes(`filename*=UTF-8''${encodeURIComponent(result.outputFileName)}`), disposition);
      assert.doesNotMatch(disposition, /[\r\n]/);
      hashes.add(sha(served));
    }
    assert.equal(exported.get('sprawa-A/Umowa.docx')!.outputFileName, 'Umowa.klient.docx');
    assert.equal(exported.get('Umowa.docx')!.outputFileName, 'Umowa.klient.docx');
    assert.notEqual(exported.get('sprawa-A/Umowa.docx')!.outputPath, exported.get('Umowa.docx')!.outputPath);
    assert.equal(hashes.size, 3, 'three cases, three different files');
    assert.equal(exported.get('Umowa_współpracy.docx')!.outputFileName, 'Umowa_współpracy.klient.docx');
  });

  test(`[${engine}] T-23 a mode that was not exported, a wrong mode and an unknown document give a sentence and no file`, async (t) => {
    const { origin, headers, post } = await start(t);
    const opened = await post('/api/documents/open', { filePath: 'sprawa-A/Umowa.docx' });
    const docId = opened.body.docId as string;
    await post(`/api/documents/${docId}/export`, { mode: 'redline', lawyerAuthor: 'r.pr. Jan Kowalski' });
    const other = await post('/api/documents/open', { filePath: 'Umowa.docx' });
    const otherId = other.body.docId as string;
    for (const [url, expected] of [
      [`/api/documents/${docId}/export/clean/download`, /nie ma jeszcze pliku/],
      [`/api/documents/${otherId}/export/redline/download`, /nie ma jeszcze pliku/],
      [`/api/documents/${docId}/export/inne/download`, /^Pole mode eksportu musi mieć wartość clean, redline lub pdf\.$/],
      ['/api/documents/doc_nieznany/export/redline/download', /Nie znaleziono dokumentu/],
    ] as const) {
      const response = await fetch(origin + url, { headers });
      assert.equal(response.status, 404, url);
      assert.match((await response.json()).error, expected, url);
    }
  });
}
