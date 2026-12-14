/**
 * T-11 (PROP-11, AUD-03, audit A20): the agent cannot switch the document to `draft` by itself, neither on a
 * document in review nor on a document it opens first, and cannot apply typography to the whole document without
 * tracked changes. Only the lawyer changes the mode (the window's /mode, hub.setWorkMode). Fixture recenzja-lo (FX-2).
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { LexDocxHubService } from '../../src/hub/hub-service';
import { ENGINES, LAWYER, call, fixtureBytes, openCase } from './helpers';
import os from 'node:os';
import path from 'node:path';

const AGENT_MODE = /tryb „draft” \(bez śledzenia zmian\) włącza wyłącznie prawnik w oknie TropWord/;
const FULL_CLEAN = /nie zastosowano: typografia całego dokumentu bez śledzenia zmian \(full_clean_no_track_changes\) wymaga trybu „draft”, który włącza wyłącznie prawnik w oknie TropWord; dokument jest w trybie „review”\./;

for (const engine of ENGINES) {
  test(`[${engine}] T-11 open_document(mode: "draft") from the agent keeps review; full-clean typography is refused`, async (t) => {
    const c = await openCase(engine, 'recenzja-lo');
    t.after(c.cleanup);
    const reopened = await c.hub.executeMcpTool('open_document', { filePath: c.fileName, mode: 'draft' }) as { mode: string; modeNotice?: string };
    assert.equal(reopened.mode, 'review');
    assert.match(reopened.modeNotice ?? '', AGENT_MODE);
    assert.equal(c.hub.getDocument(c.docId)?.mode, 'review');

    await c.hub.saveWorkingCopy(c.docId);
    const before = fs.readFileSync(c.workingPath);
    const typography = await call(c, 'apply_typography', { scope: 'full_clean_no_track_changes' });
    assert.equal(typography.status, 'rejected');
    assert.match(typography.reason ?? '', FULL_CLEAN);
    assert.equal(fs.readFileSync(c.workingPath).equals(before), true, 'the working copy did not change');
    assert.equal(c.hub.getDocument(c.docId)?.mode, 'review');
  });

  test(`[${engine}] T-11 a document the agent opens first with mode "draft" opens in review`, async (t) => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), `lex-t11-${engine}-`));
    t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
    fs.writeFileSync(path.join(dir, 'recenzja-lo.docx'), fixtureBytes('recenzja-lo'));
    const hub = new LexDocxHubService(dir, LAWYER);
    const opened = await hub.executeMcpTool('open_document', { filePath: 'recenzja-lo.docx', mode: 'draft' }) as { docId: string; mode: string; modeNotice?: string };
    assert.equal(opened.mode, 'review');
    assert.match(opened.modeNotice ?? '', AGENT_MODE);
    assert.equal(hub.getDocument(opened.docId)?.mode, 'review');
    // The lawyer's decision in the window still switches the mode.
    const switched = await hub.setWorkMode(opened.docId, 'draft');
    assert.equal(switched.mode, 'draft');
  });
}
