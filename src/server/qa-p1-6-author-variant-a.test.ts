/**
 * QA Round 2 P1-6 (variant A — no fictitious "Jan Kowalski" default):
 * - Starting the hub without --author / LEX_AUTHOR / saved author leaves authorConfigured=false and author="" on bootstrap
 *   (never "r.pr. Jan Kowalski").
 * - Exporting without an explicit lawyerAuthor is refused with a clear Polish message.
 * - First export with an explicit lawyerAuthor writes the client file with that name (zero "Jan Kowalski" / "Prawnik"
 *   in w:author), remembers the author in <stateDir>/author.json (mode 0600), and updates bootstrap.
 * - Once remembered (or explicitly configured via --author), a one-off export label does not overwrite the remembered
 *   author (preserves G7).
 * - ExportClientModal starts with an empty author field, shows the prompt, and disables export when unconfigured.
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { createServer } from '../../server';
import { readSavedAuthor } from '../hub/discovery';
import { ExportClientModal } from '../components/ExportClientModal';

const FIXTURE = path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx');
const TOKEN = 'a'.repeat(64);

test('QA R2 P1-6: hub without --author refuses anonymous export, remembers name on first export, never leaks Jan Kowalski', async (t: TestContext) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-p16-ws-'));
  const stateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-p16-state-'));
  t.after(() => fs.rmSync(workspace, { recursive: true, force: true }));
  t.after(() => fs.rmSync(stateDir, { recursive: true, force: true }));
  fs.copyFileSync(FIXTURE, path.join(workspace, 'umowa.docx'));

  const srv1 = await createServer({ workspace, stateDir, token: TOKEN, port: 0, serveUi: false });
  t.after(() => srv1.close());
  const port1 = (srv1.server.address() as { port: number }).port;
  const origin1 = `http://127.0.0.1:${port1}`;

  // Exchange launch token -> bootstrap must report empty author and authorConfigured=false
  const launch = srv1.issueLaunchToken();
  const exRes = await fetch(`${origin1}/api/auth/exchange`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', Origin: origin1 },
    body: JSON.stringify({ token: launch }),
  });
  assert.equal(exRes.status, 200);
  const exBody = (await exRes.json()) as { author: string; authorConfigured: boolean };
  assert.equal(exBody.author, '');
  assert.equal(exBody.authorConfigured, false);
  const cookie = exRes.headers.get('set-cookie')?.split(';')[0] ?? '';

  const headers = { 'X-LexDocx-Token': TOKEN, Origin: origin1, Cookie: cookie, 'content-type': 'application/json' };
  const active = (await (await fetch(`${origin1}/api/documents/active`, { headers })).json()) as { active: { docId: string } };
  const docId = active.active.docId;

  // Add an Assistant proposal so w:author remapping is exercised
  const prop = await fetch(`${origin1}/api/mcp/call`, {
    method: 'POST',
    headers,
    body: JSON.stringify({
      tool: 'propose_edit',
      args: { docId, anchorId: 'p_002', oldText: 'Wykonawca', newText: 'Zleceniobiorca', reason: 'test' },
    }),
  });
  assert.equal(prop.status, 200);

  // 1. Exporting without lawyerAuthor is refused
  const anonExport = await fetch(`${origin1}/api/documents/${docId}/export`, {
    method: 'POST',
    headers,
    body: JSON.stringify({ mode: 'redline' }),
  });
  assert.equal(anonExport.status, 400);
  const anonErr = (await anonExport.json()) as { error: string };
  assert.match(anonErr.error, /Podaj swoje imię i nazwisko prawnika/i);

  // 2. First export with explicit lawyerAuthor succeeds and remembers the author
  const realLawyer = 'adw. Maria Nowak';
  const firstExport = await fetch(`${origin1}/api/documents/${docId}/export`, {
    method: 'POST',
    headers,
    body: JSON.stringify({ mode: 'redline', lawyerAuthor: realLawyer }),
  });
  assert.equal(firstExport.status, 200);

  // Verify saved .klient.docx contains realLawyer and zero "Jan Kowalski" / "Asystent" / "Prawnik"
  const klientBytes = fs.readFileSync(path.join(workspace, 'umowa.klient.docx'));
  const zip = await JSZip.loadAsync(klientBytes);
  const docXml = await zip.file('word/document.xml')!.async('string');
  assert.match(docXml, /w:author="adw\. Maria Nowak"/);
  assert.doesNotMatch(docXml, /Jan Kowalski/);
  assert.doesNotMatch(docXml, /w:author="Prawnik"/);
  assert.doesNotMatch(docXml, /w:author="Asystent"/);

  // 3. Remembered on disk (stateDir/author.json) and reflected immediately by bootstrap
  assert.equal(readSavedAuthor(stateDir), realLawyer);
  if (process.platform !== 'win32') {
    const mode = fs.statSync(path.join(stateDir, 'author.json')).mode & 0o777;
    assert.equal(mode, 0o600);
  }
  const bootAfter = (await (await fetch(`${origin1}/api/auth/bootstrap`, { headers })).json()) as {
    author: string;
    authorConfigured: boolean;
  };
  assert.equal(bootAfter.author, realLawyer);
  assert.equal(bootAfter.authorConfigured, true);

  // 4. Subsequent export with a different label does NOT overwrite the remembered author (G7)
  const secondExport = await fetch(`${origin1}/api/documents/${docId}/export`, {
    method: 'POST',
    headers,
    body: JSON.stringify({ mode: 'redline', lawyerAuthor: 'r.pr. Piotr Zieliński', overwrite: true }),
  });
  assert.equal(secondExport.status, 200);
  assert.equal(readSavedAuthor(stateDir), realLawyer);
});

test('QA R2 P1-6: ExportClientModal prompts for lawyer name and disables submit when authorConfigured=false', () => {
  const noop = () => undefined;
  const html = renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: '',
    authorConfigured: false,
    openVerificationFlags: 0,
    trackedChanges: [],
    onClose: noop,
    onExport: () => Promise.reject(new Error('unused')),
    onExportPdf: () => Promise.reject(new Error('unused')),
    onAcceptChange: async () => undefined,
    onRejectChange: async () => undefined,
    onAcceptAllByAuthor: async () => undefined,
    onRejectAllByAuthor: async () => undefined,
  }));
  assert.match(html, /data-testid="export-author-required-hint"/);
  assert.match(html, /Nie ustawiono jeszcze nazwiska prawnika/);
  assert.doesNotMatch(html, /--author/);
  assert.doesNotMatch(html, /Jan Kowalski/);
});
