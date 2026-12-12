import { WebSocket } from 'ws';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { writeHubDescriptor } from '../hub/discovery';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import type { EngineKind } from '../core/engine-session';

async function startHub(t: TestContext, engine?: EngineKind) {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-server-'));
  const token = 'a'.repeat(64);
  const { server, close, issueLaunchToken } = await createServer({ workspace, token, port: 0, serveUi: false, demo: true, engine, author: 'r.pr. Jan Kowalski' });
  t.after(async () => {
    await close();
    await fs.rm(workspace, { recursive: true, force: true });
  });
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  assert.equal(address.address, '127.0.0.1');
  const origin = `http://127.0.0.1:${address.port}`;
  // The only way to a session cookie: exchange a one-time launch token (RH2).
  const exchanged = await fetch(origin + '/api/auth/exchange', {
    method: 'POST',
    headers: { Origin: origin, 'Content-Type': 'application/json' },
    body: JSON.stringify({ token: issueLaunchToken() }),
  });
  assert.equal(exchanged.status, 200);
  const setCookie = exchanged.headers.get('Set-Cookie');
  assert.ok(setCookie);
  return { origin, token, workspace, cookie: setCookie.split(';')[0], issueLaunchToken };
}

test('F1 refuses header-derived origins and bootstrap without an exact loopback Origin', async (t) => {
  const { origin, token, cookie } = await startHub(t);
  const bootstrap = origin + '/api/auth/bootstrap';
  const cases = [
    { headers: {}, status: 403, error: 'Wymagany jest nagłówek Origin lokalnego Huba.' },
    { headers: { 'Sec-Fetch-Site': 'same-origin' }, status: 403, error: 'Wymagany jest nagłówek Origin lokalnego Huba.' },
    { headers: { Origin: 'http://spoof.invalid', 'X-Forwarded-Host': 'spoof.invalid' }, status: 403, error: 'Nagłówek Origin nie wskazuje lokalnego Huba.' },
  ];
  for (const { headers, status, error } of cases) {
    const response = await fetch(bootstrap, { headers: headers as Record<string, string> });
    assert.equal(response.status, status, JSON.stringify(headers));
    assert.deepEqual(await response.json(), { error });
  }
  const spoofed = await new Promise<{ status: number | undefined; body: string }>((resolve, reject) => {
    http.get(bootstrap, { headers: { Host: 'spoof.invalid', Origin: origin } }, async (response) => {
      const chunks = [];
      for await (const chunk of response) chunks.push(chunk);
      resolve({ status: response.statusCode, body: Buffer.concat(chunks).toString() });
    }).on('error', reject);
  });
  assert.equal(spoofed.status, 403);
  assert.deepEqual(JSON.parse(spoofed.body), { error: 'Nagłówek Host nie wskazuje lokalnego Huba.' });
  for (const method of ['GET', 'POST']) {
    // RH2: a matching Origin alone no longer yields the token (was 200 with the token before).
    const refused = await fetch(bootstrap, { method, headers: { Origin: origin } });
    assert.equal(refused.status, 401);
    assert.ok(!(await refused.text()).includes(token));
    const response = await fetch(bootstrap, { method, headers: { Origin: origin, Cookie: cookie } });
    assert.equal(response.status, 200);
    assert.equal(response.headers.get('Cache-Control'), 'no-store');
    assert.equal((await response.json()).token, token);
  }
});

test('F1 every document mutation requires a token and rejects a wrong Origin', async (t) => {
  const { origin, token } = await startHub(t);
  const cookie = `lex_docx_session_${new URL(origin).port}=${token}`;
  const paths = [
    '/api/workspace/upload', '/api/documents/open', '/api/documents/test/mode',
    '/api/documents/test/manual-proposal/propose_insert_paragraph',
    '/api/documents/test/manual-proposal/propose_comment',
    '/api/documents/test/manual-edit', '/api/documents/test/changes/test/accept',
    '/api/documents/test/changes/test/reject', '/api/documents/test/changes/accept-all',
    '/api/documents/test/changes/reject-all',
    '/api/documents/test/comments/test/resolve', '/api/documents/test/reset',
    '/api/documents/test/export', '/api/mcp/call',
  ];
  for (const pathname of paths) {
    for (const [headers, status] of [
      [{ Origin: origin }, 401],
      [{ Origin: origin, Cookie: cookie }, 401],
      [{ Origin: 'http://spoof.invalid', 'X-LexDocx-Token': token }, 403],
    ] as const) {
      const response = await fetch(origin + pathname, { method: 'POST', headers });
      assert.equal(response.status, status, pathname);
      if (status === 401) {
        assert.deepEqual(await response.json(), {
          error: 'Wymagany prawidłowy nagłówek X-LexDocx-Token dla operacji zapisu.',
        });
      }
    }
  }
  for (const requestOrigin of [undefined, origin]) {
    const response = await fetch(origin + '/api/mcp/call', {
      method: 'POST',
      headers: { 'X-LexDocx-Token': token, 'Content-Type': 'application/json', ...(requestOrigin && { Origin: requestOrigin }) },
      body: JSON.stringify({ tool: 'list_workspace_files' }),
    });
    assert.equal(response.status, 200);
  }
});

test('F10 stdio MCP accepts canonical and legacy quotation checks', async (t) => {
  const { origin, token, workspace } = await startHub(t);
  const stateDir = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-state-'));
  t.after(() => fs.rm(stateDir, { recursive: true, force: true }));
  writeHubDescriptor({
    port: Number(new URL(origin).port), token, pid: process.pid, workspace, author: 'r.pr. Jan Kowalski',
    startedAt: new Date().toISOString(),
  }, stateDir);
  const stdio = new StdioClientTransport({
    command: process.execPath,
    args: ['--import', import.meta.resolve('tsx'), fileURLToPath(new URL('../mcp/stdio-server.ts', import.meta.url))],
    cwd: workspace,
    env: { ...process.env as Record<string, string>, LEX_HUB_STATE_DIR: stateDir },
    stderr: 'pipe',
  });
  const client = new Client({ name: 'lexdocx-test', version: '1' });
  await client.connect(stdio);
  try {
    const open = await client.callTool({ name: 'open_document', arguments: { filePath: 'Umowa_wspolpracy_IT_2026.docx' } });
    const [opened] = open.content as Array<{ type: string; text: string }>;
    const { docId } = JSON.parse(opened.text);
    for (const [status, canonical, needsVerification] of [
      ['checked_found', 'checked_found', false],
      ['not-found', 'not_found', true],
    ] as const) {
      const response = await client.callTool({
        name: 'propose_insert_paragraph',
        arguments: {
          docId, afterAnchorId: 'p_001', text: 'Klauzula próbna', reason: 'Próba',
          verifications: [{ citation: { kind: 'act', text: 'art. 471 k.c.' }, checks: [{ check: 'quotation', status }], words: '  Słowa weryfikatora. ' }],
        },
      });
      assert.notEqual(response.isError, true);
      const [payload] = response.content as Array<{ type: string; text: string }>;
      const result = JSON.parse(payload.text);
      assert.equal(result.verifications[0].checks[0].status, canonical);
      assert.equal(result.needsVerification, needsVerification);
      assert.deepEqual(result.verificationDisplay, ['  Słowa weryfikatora. ']);
    }
  } finally {
    await client.close();
  }
});

test('F13 bulk reject affects only the named author and records the rejected change IDs in a single decision', async (t) => {
  const { origin, token, workspace } = await startHub(t);
  const headers = { Origin: origin, 'X-LexDocx-Token': token, 'Content-Type': 'application/json' };
  const activeResponse = await fetch(origin + '/api/documents/active', { headers });
  const { active } = await activeResponse.json();
  const author = 'mec. Anna Nowak (Strona przeciwna)';
  const initial = active.snapshot.trackedChanges as Array<{ author: string; changeId: string }>;
  const targetIds = initial.filter((change) => change.author === author).map((change) => change.changeId);
  assert.ok(targetIds.length > 0);
  const url = `${origin}/api/documents/${active.docId}/changes/reject-all`;
  const missing = await fetch(url, { method: 'POST', headers, body: JSON.stringify({ onlyAuthor: '' }) });
  assert.equal(missing.status, 400);
  assert.deepEqual(await missing.json(), { error: 'Wybierz autora zmian do zbiorczego odrzucenia.' });
  const response = await fetch(url, { method: 'POST', headers, body: JSON.stringify({ onlyAuthor: author }) });
  assert.equal(response.status, 200);
  const { rejectedCount, listedCount, unresolved, decisionMessage, snapshot, decision } = await response.json();
  assert.equal(rejectedCount, targetIds.length);
  assert.equal(listedCount, targetIds.length);
  assert.deepEqual(unresolved, []);
  assert.equal(decisionMessage, `Liczba odrzuconych zmian: ${targetIds.length} z ${targetIds.length}.`);
  assert.deepEqual(snapshot.trackedChanges.map((change: { changeId: string }) => change.changeId),
    initial.filter((change) => change.author !== author).map((change) => change.changeId));
  assert.equal(decision.action, 'reject_all_by_author');
  assert.equal(decision.targetAuthor, author);
  assert.equal(decision.decidedBy, 'r.pr. Jan Kowalski');
  assert.deepEqual(decision.changeIds, targetIds);
  assert.equal(decision.count, targetIds.length);
  const session = JSON.parse(await fs.readFile(path.join(workspace, 'Umowa_wspolpracy_IT_2026.asystent.session.json'), 'utf8'));
  assert.deepEqual(session.decisions, [decision]);
  assert.equal(session.log.find((entry: { tool: string }) => entry.tool === 'reject_all_changes').summary,
    decisionMessage);
  const retry = await fetch(url, { method: 'POST', headers, body: JSON.stringify({ onlyAuthor: author }) });
  const retried = await retry.json();
  assert.equal(retried.rejectedCount, 0);
  assert.equal(retried.listedCount, 0);
  assert.equal(retried.decisionMessage, 'Liczba odrzuconych zmian: 0 z 0.');
  assert.deepEqual(JSON.parse(await fs.readFile(path.join(workspace, 'Umowa_wspolpracy_IT_2026.asystent.session.json'), 'utf8')).decisions, [decision]);
});

test('F14 websocket requires the exact Origin and a port-scoped HttpOnly Strict cookie', async (t) => {
  const { origin, token, cookie: sessionCookie } = await startHub(t);
  const bootstrap = await fetch(origin + '/api/auth/bootstrap', { headers: { Origin: origin, Cookie: sessionCookie } });
  const cookie = bootstrap.headers.get('Set-Cookie');
  assert.equal(cookie, `${sessionCookie}; Path=/; HttpOnly; SameSite=Strict`);
  assert.ok(!cookie!.includes(token), "ciasteczko nie niesie tokenu zapisu");
  const wsUrl = origin.replace(/^http/, 'ws') + '/ws';
  function connect(url: string, headers: Record<string, string>) {
    return new Promise<number | undefined>((resolve, reject) => {
      const ws = new WebSocket(url, { headers });
      ws.once('error', reject);
      ws.once('unexpected-response', (request, response) => {
        resolve(response.statusCode);
        request.destroy();
      });
      ws.once('open', () => {
        resolve(101);
        ws.close();
      });
    });
  }
  assert.equal(await connect(`${wsUrl}?token=${token}`, { Origin: origin }), 401);
  assert.equal(await connect(wsUrl, { Origin: origin, 'X-LexDocx-Token': token }), 401);
  assert.equal(sessionCookie, cookie!.split(';')[0]);
  assert.equal(await connect(wsUrl, { Origin: 'http://spoof.invalid', Cookie: sessionCookie }), 403);
  assert.equal(await connect(wsUrl, { Cookie: sessionCookie }), 403);
  assert.equal(await connect(wsUrl, { Origin: origin, Cookie: sessionCookie, Host: 'spoof.invalid' }), 403);
  assert.equal(await connect(wsUrl, { Origin: origin, Cookie: sessionCookie }), 101);
});

test('G5 listens only on loopback and authenticates IPv6 loopback peers', async (t) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-server-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  await assert.rejects(async () => {
    const hub = await createServer({ workspace, host: '0.0.0.0', port: 0, serveUi: false });
    await hub.close();
  }, { message: 'Hub może nasłuchiwać wyłącznie na adresie lokalnym (loopback).' });

  const token = 'b'.repeat(64);
  const { server, close, issueLaunchToken } = await createServer({ workspace, host: '::1', token, port: 0, serveUi: false });
  t.after(close);
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  assert.equal(address.address, '::1');
  const origin = `http://[::1]:${address.port}`;
  function request(endpoint: string, cookie?: string) {
    return fetch(origin + endpoint, {
      method: 'POST',
      headers: { Origin: origin, 'Content-Type': 'application/json', ...(cookie && { Cookie: cookie }) },
      body: JSON.stringify({ token: issueLaunchToken() }),
    });
  }
  const exchanged = await request('/api/auth/exchange');
  assert.equal(exchanged.status, 200);
  assert.equal((await exchanged.json()).token, token);
  const allowed = await request('/api/auth/bootstrap', exchanged.headers.get('Set-Cookie')!.split(';')[0]);
  assert.equal(allowed.status, 200);
  assert.equal((await allowed.json()).token, token);

  server.prependListener('request', (req) => {
    Object.defineProperty(req.socket, 'remoteAddress', { value: '192.0.2.1', configurable: true });
  });
  for (const endpoint of ['/api/auth/bootstrap', '/api/auth/exchange']) {
    const blocked = await request(endpoint);
    assert.equal(blocked.status, 403);
    assert.deepEqual(await blocked.json(), { error: 'Uwierzytelnianie wymaga połączenia z adresu lokalnego (loopback).' });
  }
});

test('G7 export labels do not change the configured lawyer or decision author', async (t) => {
  const { origin, token, cookie } = await startHub(t);
  const headers = { Origin: origin, 'X-LexDocx-Token': token, 'Content-Type': 'application/json' };
  const bootstrap = () => fetch(origin + '/api/auth/bootstrap', { headers: { ...headers, Cookie: cookie } }).then((response) => response.json());
  const configuredAuthor = (await bootstrap()).author;
  assert.equal(configuredAuthor, 'r.pr. Jan Kowalski');
  const { active } = await fetch(origin + '/api/documents/active', { headers }).then((response) => response.json());
  const foreignAuthor = 'mec. Anna Nowak (Strona przeciwna)';
  const endpoint = `${origin}/api/documents/${active.docId}`;
  function post(subpath: string, body: object) {
    return fetch(endpoint + subpath, { method: 'POST', headers, body: JSON.stringify(body) });
  }
  const colliding = await post('/export', { mode: 'redline', lawyerAuthor: foreignAuthor });
  assert.equal(colliding.status, 400);
  assert.match((await colliding.json()).error, /nazwisk/);
  assert.equal((await post('/export', { mode: 'redline', lawyerAuthor: 'r.pr. Ewa Lis' })).status, 200);
  assert.equal((await bootstrap()).author, configuredAuthor);
  assert.match((await (await post('/export', { mode: 'clean', lawyerAuthor: foreignAuthor })).json()).error,
    /nazwisk/);
  const response = await post('/changes/accept-all', { onlyAuthor: foreignAuthor, decidedBy: foreignAuthor });
  assert.equal(response.status, 200);
  assert.equal((await response.json()).decision.decidedBy, configuredAuthor);
});

// R5: manual paragraph edits are a feature of the sheet window (the old engine); folio edits go through editor-save (R3).
test('[ooxml] G9 manual edits use the configured lawyer and track only review-mode changes', async (t) => {
  const { origin, token, workspace } = await startHub(t, 'ooxml');
  const headers = { Origin: origin, 'X-LexDocx-Token': token, 'Content-Type': 'application/json' };
  const { active } = await fetch(origin + '/api/documents/active', { headers }).then((response) => response.json());
  const anchor = active.snapshot.anchors.find((item: { visibleText: string; hasTrackedChanges: boolean }) =>
    item.visibleText.length > 10 && !item.hasTrackedChanges);
  assert.ok(anchor);
  const endpoint = `${origin}/api/documents/${active.docId}`;
  function post(subpath: string, body: object) {
    return fetch(endpoint + subpath, { method: 'POST', headers, body: JSON.stringify(body) });
  }
  const author = 'r.pr. Jan Kowalski';
  const reviewText = 'Ż' + anchor.visibleText.slice(1);
  const edit = (newText: string) => post('/manual-edit', { anchorId: anchor.anchorId, newText, author: 'Inny autor' });
  assert.equal(active.model.mode, 'review');
  const review = await (await edit(reviewText)).json();
  assert.equal(review.result.status, 'applied');
  assert.equal(review.model.metadata.lastModifiedBy, author);
  const change = review.snapshot.trackedChanges.find((item: { changeId: string }) => item.changeId === review.result.changeId);
  assert.deepEqual([change.author, change.oldText, change.newText], [author, anchor.visibleText[0], 'Ż']);

  assert.equal((await post('/mode', { mode: 'draft' })).status, 200);
  const draft = await (await edit(reviewText + '!')).json();
  assert.equal(draft.result.status, 'applied');
  assert.equal(draft.model.metadata.lastModifiedBy, author);
  assert.equal(draft.snapshot.trackedChanges.length, review.snapshot.trackedChanges.length);
  assert.equal(draft.snapshot.anchors.find((item: { anchorId: string }) => item.anchorId === anchor.anchorId).visibleText, reviewText + '!');
  const file = await fs.readFile(path.join(workspace, 'Umowa_wspolpracy_IT_2026.asystent.docx'));
  const zip = await (await import('jszip')).default.loadAsync(file);
  const xml = await zip.file('word/document.xml')!.async('string');
  assert.match(xml, /<w:del\b[^>]*w:author="r\.pr\. Jan Kowalski"[^>]*><w:r>.*?<w:delText/);
  assert.match(xml, /<w:ins\b[^>]*w:author="r\.pr\. Jan Kowalski"[^>]*><w:r>.*?<w:t[^>]*>Ż<\/w:t>/);
  assert.doesNotMatch(xml, /Inny autor/);
});
