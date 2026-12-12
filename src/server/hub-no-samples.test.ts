import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import { createServer } from '../../server';
import { spawnHubProcess } from './hub-process';

const TOKEN = 'd'.repeat(64);

async function inProcessHub(t: TestContext, workspace: string, extra: Record<string, unknown> = {}) {
  const options = { workspace, token: TOKEN, port: 0, serveUi: false, ...extra };
  const hub = await createServer(options);
  t.after(hub.close);
  const address = hub.server.address();
  assert.ok(address && typeof address !== 'string');
  return `http://127.0.0.1:${address.port}`;
}

test('RH4 an empty workspace stays empty: the hub does not write sample contracts or session files', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh4-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  const origin = await inProcessHub(t, workspace);
  assert.deepEqual(await fs.readdir(workspace), []);
  const headers = { Origin: origin, 'X-LexDocx-Token': TOKEN };
  const files = await (await fetch(origin + '/api/workspace/files', { headers })).json();
  assert.deepEqual(files.files, []);
  const active = await (await fetch(origin + '/api/documents/active', { headers })).json();
  // QA P1-2 (additive): the answer also carries the hub process epoch when nothing is open.
  assert.deepEqual({ ...active, hubEpoch: undefined }, { active: null, hubEpoch: undefined });
  assert.equal(typeof active.hubEpoch, 'string');
});

test('RH4 the started hub (server.ts) leaves an empty workspace empty', async (t: TestContext) => {
  const cwd = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh4-cli-'));
  const uiDir = path.join(cwd, 'ui');
  const workspace = path.join(cwd, 'sprawy');
  await fs.mkdir(uiDir);
  await fs.mkdir(workspace);
  await fs.writeFile(path.join(uiDir, 'index.html'), '<!doctype html><title>UI</title>');
  const hub = await spawnHubProcess(['--port', '0', '--no-open', '--workspace', workspace], {
    cwd, env: { LEX_HUB_STATE_DIR: path.join(cwd, 'state'), LEX_UI_DIR: uiDir },
  });
  t.after(async () => { await hub.stop(); await fs.rm(cwd, { recursive: true, force: true }); });
  assert.deepEqual(await fs.readdir(workspace), []);
});

test('RH4 samples appear only when demo mode is switched on explicitly', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh4-demo-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  const origin = await inProcessHub(t, workspace, { demo: true });
  const names = (await fs.readdir(workspace)).sort();
  assert.ok(names.includes('Umowa_wspolpracy_IT_2026.docx'), names.join(', '));
  assert.equal(names.filter((name) => name.endsWith('.docx')).length, 3);
  const active = await (await fetch(origin + '/api/documents/active', { headers: { Origin: origin, 'X-LexDocx-Token': TOKEN } })).json();
  assert.equal(active.active.model.fileName, 'Umowa_wspolpracy_IT_2026.docx');
});

test('RH4 a workspace that already holds a contract is never given sample files, even in demo mode', async (t: TestContext) => {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-rh4-real-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  await fs.writeFile(path.join(workspace, 'Moja_umowa.docx'), 'to nie jest prawdziwy docx');
  await inProcessHub(t, workspace, { demo: true });
  assert.deepEqual(await fs.readdir(workspace), ['Moja_umowa.docx']);
});
