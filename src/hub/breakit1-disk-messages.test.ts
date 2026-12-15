/**
 * Break-it round 1, item 6: two messages that told the lawyer something untrue or unreadable.
 *  (a) an original or working copy that exists but cannot be read (permissions, a lock) was reported as „został usunięty”;
 *  (b) a case folder without write permission leaked the raw English "EACCES: permission denied, open '…tmp…'".
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { LexDocxHubService } from './hub-service';
import { inspectExternalChange, stampFile } from './editor-sync';
import { writeFileAtomicSync } from './hub-files';
import { buildDeterministicDocx } from '../../tests/helpers/r-tc-fixtures';

const LAWYER = 'r.pr. Testowa Prawniczka';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const isRoot = typeof process.getuid === 'function' && process.getuid() === 0;

async function simpleDocx(): Promise<Buffer> {
  return buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>Kwota wynagrodzenia wynosi pięćset złotych.</w:t></w:r></w:p><w:p><w:r><w:t>Drugi akapit umowy.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
    },
  });
}

test('break-it 1.6a: a file that exists but cannot be read is "unreadable", not "removed"', { skip: isRoot }, () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi6a-'));
  const file = path.join(dir, 'Umowa.docx');
  try {
    fs.writeFileSync(file, 'abc');
    const recorded = stampFile(file)!;
    fs.writeFileSync(file, 'abcdef'); // the size moved: the hash must decide, which needs a read
    fs.chmodSync(file, 0o000);
    assert.equal(inspectExternalChange(file, recorded)?.change, 'unreadable');
    fs.chmodSync(file, 0o644);
    fs.unlinkSync(file);
    assert.equal(inspectExternalChange(file, recorded)?.change, 'removed');
  } finally {
    try { fs.chmodSync(file, 0o644); } catch { /* removed */ }
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('break-it 1.6a: a locked original is reported as unreadable by the save', { skip: isRoot }, async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi6a2-'));
  const original = path.join(dir, 'umowa.docx');
  try {
    fs.writeFileSync(original, await simpleDocx());
    const hub = new LexDocxHubService(dir, LAWYER);
    const opened = await hub.openDocument('umowa.docx', 'review');
    fs.writeFileSync(original, Buffer.concat([fs.readFileSync(original), Buffer.from(' ')]));
    fs.chmodSync(original, 0o000);
    const out = await hub.executeMcpTool('propose_edit', {
      docId: opened.docId, anchorId: 'p_001', oldText: 'pięćset', newText: 'sześćset', reason: 'Test.', legalBasis: [],
    }) as { status: string; reason?: string };
    fs.chmodSync(original, 0o644);
    assert.equal(out.status, 'rejected');
    assert.doesNotMatch(out.reason ?? '', /został usunięty/);
    assert.match(out.reason ?? '', /nie można go odczytać|nie udało się odczytać|brak uprawnień/);
    assert.match(out.reason ?? '', /umowa\.docx/);
  } finally {
    try { fs.chmodSync(original, 0o644); } catch { /* */ }
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('break-it 1.6b: a case folder without write permission gives a Polish message without the temp path', { skip: isRoot }, async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi6b-'));
  try {
    fs.writeFileSync(path.join(dir, 'umowa.docx'), await simpleDocx());
    const hub = new LexDocxHubService(dir, LAWYER);
    const opened = await hub.openDocument('umowa.docx', 'review');
    fs.chmodSync(dir, 0o555);
    let reason = '';
    try {
      const out = await hub.executeMcpTool('propose_edit', {
        docId: opened.docId, anchorId: 'p_001', oldText: 'pięćset', newText: 'sześćset', reason: 'Test.', legalBasis: [],
      }) as { status: string; reason?: string };
      assert.equal(out.status, 'rejected');
      reason = out.reason ?? '';
    } catch (error) {
      reason = error instanceof Error ? error.message : String(error);
    } finally {
      fs.chmodSync(dir, 0o755);
    }
    assert.doesNotMatch(reason, /EACCES|permission denied|\.tmp\./i);
    assert.match(reason, /brak uprawnień do zapisu/);
    assert.match(reason, /umowa\.asystent\.docx/);
  } finally {
    try { fs.chmodSync(dir, 0o755); } catch { /* */ }
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('break-it 1.6b: writeFileAtomicSync keeps the errno code and leaves no temp file', { skip: isRoot }, () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi6b2-'));
  try {
    fs.chmodSync(dir, 0o555);
    let caught: (Error & { code?: string }) | undefined;
    try {
      writeFileAtomicSync(path.join(dir, 'a.docx'), 'x');
    } catch (error) {
      caught = error as Error & { code?: string };
    }
    fs.chmodSync(dir, 0o755);
    assert.ok(caught);
    assert.equal(caught.code, 'EACCES');
    assert.doesNotMatch(caught.message, /EACCES|\.tmp\./);
    assert.deepEqual(fs.readdirSync(dir), []);
  } finally {
    try { fs.chmodSync(dir, 0o755); } catch { /* */ }
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
