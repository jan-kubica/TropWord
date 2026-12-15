/**
 * QA R4 P0: "Przyjmij" in the window on an Assistant proposal must not hand the other side silently changed text.
 * The approved change stays tracked in the working copy, reaches `.klient.docx` as a tracked change of the lawyer,
 * is merged into `.final.docx`, survives reopening (session file), and can still be rejected.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import { buildDeterministicDocx } from '../../tests/helpers/r-tc-fixtures';
import { collapseCompanionParagraphMarks } from '../components/review-flow';

const LAWYER = 'r.pr. Testowa Prawniczka';

async function documentXml(file: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return zip.file('word/document.xml')!.async('string');
}

/** What the export screen sends for the changes "do sprawdzenia" of the assistant: both exports ask for it (break-it 1.1). */
async function confirmationFor(hub: LexDocxHubService, docId: string) {
  const inspected = await hub.executeMcpTool('inspect_document', { docId }) as { docRevision: number; trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }> };
  const flagged = inspected.trackedChanges.filter((change) => change.author === 'Asystent' && change.needsVerification);
  if (flagged.length === 0) return {};
  return {
    confirmFlaggedAcceptance: true,
    confirmedChangeIds: flagged.map((change) => change.changeId).sort(),
    confirmedDocRevision: inspected.docRevision,
    confirmedFingerprints: Object.fromEntries(flagged.map((change) => [change.changeId, change.fingerprint ?? ''])),
  };
}

async function proposeFirstEdit(hub: LexDocxHubService, docId: string) {
  const inspected = await hub.executeMcpTool('inspect_document', { docId }) as { anchors: Array<{ anchorId: string; visibleText: string; hasTrackedChanges: boolean }> };
  const anchor = inspected.anchors.find((a) => !a.hasTrackedChanges && /\p{L}{6,}/u.test(a.visibleText) && a.visibleText.length > 30)!;
  const word = anchor.visibleText.match(/\p{L}{6,}/u)![0];
  const out = await hub.executeMcpTool('propose_edit', {
    docId, anchorId: anchor.anchorId, oldText: word, newText: 'ZATWIERDZONEXYZ', reason: 'Test zatwierdzenia.', legalBasis: [],
  }) as { status: string; changeId?: string };
  assert.equal(out.status, 'applied');
  return out.changeId!;
}

test('QA R4 P0: an approved Assistant proposal stays tracked for the client and is merged only in the clean export', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-approve-'));
  try {
    const hub = new LexDocxHubService(dir, LAWYER);
    await hub.ensureSampleContracts();
    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const changeId = await proposeFirstEdit(hub, opened.docId);

    const approved = await hub.approveChange(opened.docId, changeId);
    assert.equal(approved.result.status, 'applied');
    assert.equal(approved.decision?.action, 'accept');
    assert.equal(approved.decision?.context, 'tracked_for_client');
    const card = approved.snapshot.trackedChanges.find((change) => change.changeId === changeId);
    assert.ok(card, 'the approved change is still listed');
    assert.equal(card.approved, true);
    assert.equal(card.author, 'Asystent');

    // The working copy still holds the tracked insertion.
    const working = await documentXml(opened.model.workingPath);
    assert.match(working, /<w:ins\b[^>]*w:author="Asystent"[^>]*>(?:(?!<\/w:ins>).)*ZATWIERDZONEXYZ/s);

    // .klient.docx: a tracked change of the lawyer, never plain text.
    const redline = await hub.exportForClient(opened.docId, 'redline', LAWYER, await confirmationFor(hub, opened.docId));
    const klient = await documentXml(path.join(dir, redline.outputFileName));
    assert.match(klient, new RegExp(`<w:ins\\b[^>]*w:author="${LAWYER.replace(/\./g, '\\.')}"[^>]*>(?:(?!</w:ins>).)*ZATWIERDZONEXYZ`, 's'));
    assert.doesNotMatch(klient, /Asystent/);

    // Reopen: the approval comes back from the session file.
    const hub2 = new LexDocxHubService(dir, LAWYER);
    const reopened = await hub2.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const session = JSON.parse(fs.readFileSync(reopened.model.sessionPath, 'utf8')) as { approvedChangeIds?: string[] };
    assert.ok(session.approvedChangeIds?.includes(changeId));
    const again = await hub2.executeMcpTool('inspect_document', { docId: reopened.docId }) as { trackedChanges: Array<{ changeId: string; newText: string; approved?: boolean }> };
    const reloaded = again.trackedChanges.find((change) => change.newText.includes('ZATWIERDZONEXYZ'))!;
    assert.equal(reloaded.approved, true);

    // Rejecting after approval still works and clears the approval.
    const rejected = await hub2.resolveChange(reopened.docId, reloaded.changeId, 'reject');
    assert.equal(rejected.result.status, 'applied');
    assert.equal(rejected.snapshot.trackedChanges.some((change) => change.newText.includes('ZATWIERDZONEXYZ')), false);
    const after = JSON.parse(fs.readFileSync(reopened.model.sessionPath, 'utf8')) as { approvedChangeIds?: string[] };
    assert.equal(after.approvedChangeIds?.includes(reloaded.changeId) ?? false, false);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('QA R4 P0: approval refuses another author\'s change; the clean export merges an approved change', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-approve2-'));
  try {
    const hub = new LexDocxHubService(dir, LAWYER);
    await hub.ensureSampleContracts();
    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const foreign = opened.snapshot.trackedChanges.find((change) => change.author !== 'Asystent' && change.author !== LAWYER)!;
    const refused = await hub.approveChange(opened.docId, foreign.changeId);
    assert.equal(refused.result.status, 'rejected');
    assert.equal(refused.decision, undefined);

    const changeId = await proposeFirstEdit(hub, opened.docId);
    await hub.approveChange(opened.docId, changeId);
    await hub.acceptAllChanges(opened.docId, foreign.author);
    const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { docRevision: number; trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }> };
    const flagged = inspected.trackedChanges.filter((change) => change.author === 'Asystent' && change.needsVerification);
    const clean = await hub.exportForClient(opened.docId, 'clean', LAWYER, {
      confirmFlaggedAcceptance: true,
      confirmedChangeIds: flagged.map((change) => change.changeId).sort(),
      confirmedDocRevision: inspected.docRevision,
      confirmedFingerprints: Object.fromEntries(flagged.map((change) => [change.changeId, change.fingerprint ?? ''])),
    });
    const final = await documentXml(path.join(dir, clean.outputFileName));
    assert.match(final, /ZATWIERDZONEXYZ/);
    assert.doesNotMatch(final, /<w:ins\b|<w:del\b/);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('QA R4 F2: deleting the whole text of a paragraph deletes the paragraph, so no empty numbered item stays behind', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-delpara-'));
  try {
    const hub = new LexDocxHubService(dir, LAWYER);
    await hub.ensureSampleContracts();
    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { anchors: Array<{ anchorId: string; visibleText: string; hasTrackedChanges: boolean; hasAutoNumbering?: boolean }> };
    const target = inspected.anchors.find((a) => /^p_\d+$/.test(a.anchorId) && !a.hasTrackedChanges && a.visibleText.length > 40)!;
    const out = await hub.executeMcpTool('propose_edit', {
      docId: opened.docId, anchorId: target.anchorId, oldText: target.visibleText, newText: '', reason: 'Usunięcie klauzuli.', legalBasis: [],
    }) as { status: string; changeId?: string; reason?: string };
    assert.equal(out.status, 'applied', out.reason);

    // .klient.docx: the paragraph mark is deleted too (w:del inside the paragraph's run properties).
    const redline = await hub.exportForClient(opened.docId, 'redline', LAWYER, await confirmationFor(hub, opened.docId));
    const klient = await documentXml(path.join(dir, redline.outputFileName));
    const snippet = target.visibleText.slice(0, 20);
    const para = klient.split('</w:p>').find((p) => p.includes(snippet))!;
    assert.ok(para, 'the deleted text is still shown as a tracked deletion');
    assert.match(para, /<w:pPr>(?:(?!<\/w:pPr>).)*<w:rPr>(?:(?!<\/w:rPr>).)*<w:del\b/s, 'the paragraph mark is a tracked deletion');

    // Accepting it removes the paragraph entirely from the clean export.
    const decided = await hub.resolveChange(opened.docId, out.changeId!, 'accept');
    assert.equal(decided.result.status, 'applied');
    const after = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { anchors: Array<{ visibleText: string }> };
    assert.equal(after.anchors.length, inspected.anchors.length - 1, 'one paragraph fewer, no empty one left');
    assert.equal(after.anchors.some((a) => a.visibleText.includes(snippet)), false);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('QA R4 F3: propose_insert_paragraph with afterText refuses an anchor that moved after an earlier insert', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-aftertext-'));
  try {
    const hub = new LexDocxHubService(dir, LAWYER);
    await hub.ensureSampleContracts();
    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { anchors: Array<{ anchorId: string; visibleText: string }> };
    const body = inspected.anchors.filter((a) => /^p_\d+$/.test(a.anchorId) && a.visibleText.trim().length > 20);
    const [first, later] = [body[1], body[body.length - 2]];
    const ok = await hub.executeMcpTool('propose_insert_paragraph', {
      docId: opened.docId, afterAnchorId: first.anchorId, afterText: first.visibleText.slice(0, 15), text: 'Nowy ustęp pierwszy.', reason: 'Test.',
    }) as { status: string; reason?: string };
    assert.equal(ok.status, 'applied', ok.reason);
    // The agent still uses the anchor it read before the insert: that paragraph has moved down by one.
    const moved = await hub.executeMcpTool('propose_insert_paragraph', {
      docId: opened.docId, afterAnchorId: later.anchorId, afterText: later.visibleText.slice(0, 15), text: 'Nowy ustęp drugi.', reason: 'Test.',
    }) as { status: string; reason?: string };
    assert.equal(moved.status, 'rejected');
    assert.match(moved.reason ?? '', /afterText|inspect_document/);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('QA R4 review: an approval bound to other content (split or reused id) is dropped, so the change is open again', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-approve-fp-'));
  try {
    const hub = new LexDocxHubService(dir, LAWYER);
    await hub.ensureSampleContracts();
    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const changeId = await proposeFirstEdit(hub, opened.docId);
    await hub.approveChange(opened.docId, changeId);
    const session = JSON.parse(fs.readFileSync(opened.model.sessionPath, 'utf8')) as { approvedChangeIds?: string[]; approvedFingerprints?: Record<string, string> };
    assert.ok(session.approvedFingerprints?.[changeId], 'the approval is bound to the content');
    // Simulate an id that now names other content (e.g. a split by typing, or an id reused by Word).
    session.approvedFingerprints![changeId] = 'f'.repeat(64);
    fs.writeFileSync(opened.model.sessionPath, JSON.stringify(session, null, 2));
    const hub2 = new LexDocxHubService(dir, LAWYER);
    const reopened = await hub2.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const again = await hub2.executeMcpTool('inspect_document', { docId: reopened.docId }) as { trackedChanges: Array<{ changeId: string; approved?: boolean }> };
    assert.equal(again.trackedChanges.find((change) => change.changeId === changeId)?.approved, undefined);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('QA R4 verify: an approved whole-paragraph deletion leaves no empty numbered item in the clean export', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-delpara-final-'));
  try {
    fs.copyFileSync(path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'), path.join(dir, 'umowa-lo.docx'));
    const hub = new LexDocxHubService(dir, LAWYER);
    const opened = await hub.openDocument('umowa-lo.docx', 'review');
    const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { anchors: Array<{ anchorId: string; visibleText: string }> };
    const target = inspected.anchors.find((a) => a.visibleText.startsWith('przekazania dokumentacji'))!;
    assert.ok(target, 'the numbered point exists in the fixture');
    const out = await hub.executeMcpTool('propose_edit', {
      docId: opened.docId, anchorId: target.anchorId, oldText: target.visibleText, newText: '', reason: 'Usunięcie punktu.', legalBasis: [],
    }) as { status: string; changeId?: string; reason?: string };
    assert.equal(out.status, 'applied', out.reason);
    const approved = await hub.approveChange(opened.docId, out.changeId!);
    assert.equal(approved.result.status, 'applied');
    const inspected2 = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { docRevision: number; trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }> };
    const flagged = inspected2.trackedChanges.filter((change) => change.author === 'Asystent' && change.needsVerification);
    const clean = await hub.exportForClient(opened.docId, 'clean', LAWYER, {
      confirmFlaggedAcceptance: true,
      confirmedChangeIds: flagged.map((change) => change.changeId).sort(),
      confirmedDocRevision: inspected2.docRevision,
      confirmedFingerprints: Object.fromEntries(flagged.map((change) => [change.changeId, change.fingerprint ?? ''])),
    });
    const final = await documentXml(path.join(dir, clean.outputFileName));
    assert.doesNotMatch(final, /przekazania dokumentacji/);
    const emptyNumbered = final.split('</w:p>').filter((p) => /<w:numPr\b/.test(p) && !/<w:t\b/.test(p));
    assert.equal(emptyNumbered.length, 0, `empty numbered paragraphs: ${emptyNumbered.length}`);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('QA R4 verify: comparing a sent .final.docx with a file holding a formatting change shows the word differences', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-cmp-fmt-'));
  try {
    const fixture = path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx');
    const variant = async (replace: (xml: string) => string) => {
      const zip = await JSZip.loadAsync(fs.readFileSync(fixture));
      zip.file('word/document.xml', replace(await zip.file('word/document.xml')!.async('string')));
      return zip.generateAsync({ type: 'nodebuffer' });
    };
    fs.writeFileSync(path.join(dir, 'umowa-lo.final.docx'), await variant((x) => x.replace('dzieła', 'MARKERKLAW')));
    fs.writeFileSync(path.join(dir, 'umowa-fmt.docx'), await variant((x) => x.replace(/(<w:p\b[^>]*>)(<w:pPr>)/, '$1$2<w:jc w:val="center"/><w:pPrChange w:id="991" w:author="Jan Kowalski" w:date="2026-12-01T10:00:00Z"><w:pPr/></w:pPrChange>')));
    const hub = new LexDocxHubService(dir, LAWYER);
    for (const mode of ['accept', 'reject'] as const) {
      const res = await hub.compareWorkspaceDocuments({ left: 'umowa-lo.final.docx', right: 'umowa-fmt.docx', openChanges: { right: mode }, overwrite: true } as never) as { ok: boolean; reason?: string };
      assert.equal(res.ok, true, res.reason);
      const out = await documentXml(path.join(dir, 'umowa-fmt.redline.docx'));
      assert.match(out, /<w:del\b[^>]*>(?:(?!<\/w:del>).)*MARKERKLAW/s, `${mode}: Wersja A's word is a deletion`);
      assert.match(out, /<w:ins\b[^>]*>(?:(?!<\/w:ins>).)*dzieła/s, `${mode}: Wersja B's word is an insertion`);
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
async function syntheticDoc(paragraphs: string[]): Promise<Buffer> {
  return buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body>${paragraphs.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
    },
  });
}

test('QA R4 review: a paragraph holding a formula is never deleted whole; only its text is a tracked deletion', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-math-'));
  try {
    fs.writeFileSync(path.join(dir, 'umowa.docx'), await syntheticDoc([
      '<w:p w14:paraId="10000001" w14:textId="77777777"><w:r><w:t>Strony zawierają umowę.</w:t></w:r></w:p>',
      '<w:p w14:paraId="10000002" w14:textId="77777777"><w:r><w:t xml:space="preserve">Wzór kary: </w:t></w:r><m:oMath><m:r><m:t>k=0,1</m:t></m:r></m:oMath></w:p>',
      '<w:p w14:paraId="10000003" w14:textId="77777777"><w:r><w:t>Koniec.</w:t></w:r></w:p>',
    ]));
    const hub = new LexDocxHubService(dir, LAWYER);
    const opened = await hub.openDocument('umowa.docx', 'review');
    const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { anchors: Array<{ anchorId: string; visibleText: string }> };
    const target = inspected.anchors.find((a) => a.visibleText.startsWith('Wzór kary'))!;
    const out = await hub.executeMcpTool('propose_edit', { docId: opened.docId, anchorId: target.anchorId, oldText: target.visibleText, newText: '', reason: 'Test.', legalBasis: [] }) as { status: string; reason?: string };
    if (out.status === 'applied') {
      const xml = await documentXml(opened.model.workingPath);
      const para = xml.split('</w:p>').find((p) => p.includes('k=0,1'))!;
      assert.ok(para, 'the formula is still in the document');
      assert.doesNotMatch(para, /<w:pPr>(?:(?!<\/w:pPr>).)*<w:rPr>(?:(?!<\/w:rPr>).)*<w:del\b/s, 'the paragraph mark is not deleted');
    } else {
      assert.match(out.reason ?? '', /nie zastosowano/); // refusing is also safe; deleting the formula silently is not
    }
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('QA R4 review: a whole-paragraph deletion leaves no empty ghost card, and its approval covers the paragraph mark', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-r4-ghost-'));
  try {
    fs.copyFileSync(path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx'), path.join(dir, 'umowa-lo.docx'));
    const hub = new LexDocxHubService(dir, LAWYER);
    const opened = await hub.openDocument('umowa-lo.docx', 'review');
    const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as { anchors: Array<{ anchorId: string; visibleText: string }> };
    const target = inspected.anchors.find((a) => a.visibleText.startsWith('przekazania dokumentacji'))!;
    const out = await hub.executeMcpTool('propose_edit', { docId: opened.docId, anchorId: target.anchorId, oldText: target.visibleText, newText: '', reason: 'Test.', legalBasis: [] }) as { status: string; changeId?: string };
    assert.equal(out.status, 'applied');
    const approved = await hub.approveChange(opened.docId, out.changeId!);
    const visible = collapseCompanionParagraphMarks(approved.snapshot.trackedChanges);
    assert.equal(visible.some((c) => /^part:word\/document\.xml:w:del:/.test(c.changeId)), false, 'no empty paragraph-mark card');
    const open = approved.snapshot.trackedChanges.filter((c) => c.author === 'Asystent' && !c.approved);
    assert.deepEqual(open.map((c) => c.changeId), [], 'nothing of the deletion stays open');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('perf-1 bulk approve: approveChanges matches N single approveChange calls in session.json and stops on first refusal', async () => {
  const dirBatch = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-batch-approve-'));
  const dirSingle = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-single-approve-'));
  try {
    const doc = await syntheticDoc([
      '<w:p w14:paraId="10000011"><w:r><w:t>Pierwszy akapit umowy zawiera termin czternastu dni roboczych.</w:t></w:r></w:p>',
      '<w:p w14:paraId="10000012"><w:r><w:t>Drugi akapit umowy przewiduje wynagrodzenie miesięczne.</w:t></w:r></w:p>',
      '<w:p w14:paraId="10000013"><w:r><w:t>Trzeci akapit umowy określa poufność danych.</w:t></w:r></w:p>',
      '<w:p w14:paraId="10000014"><w:ins w:id="90" w:author="Kontrahent" w:date="2026-01-01T00:00:00Z"><w:r><w:t>Uwaga kontrahenta.</w:t></w:r></w:ins></w:p>',
    ]);
    fs.writeFileSync(path.join(dirBatch, 'umowa.docx'), doc);
    fs.writeFileSync(path.join(dirSingle, 'umowa.docx'), doc);

    const setupEdits = async (dir: string) => {
      const hub = new LexDocxHubService(dir, LAWYER, { enableDiskWatch: false });
      const opened = await hub.openDocument('umowa.docx', 'review');
      const inspected = await hub.executeMcpTool('inspect_document', { docId: opened.docId }) as {
        anchors: Array<{ anchorId: string; visibleText: string }>;
      };
      const ids: string[] = [];
      for (const [needle, replacement] of [
        ['czternastu', 'dwudziestu'],
        ['miesięczne', 'kwartalne'],
        ['poufność', 'ochronę'],
      ] as const) {
        const anchor = inspected.anchors.find((a) => a.visibleText.includes(needle))!;
        const out = await hub.executeMcpTool('propose_edit', {
          docId: opened.docId,
          anchorId: anchor.anchorId,
          oldText: needle,
          newText: replacement,
          reason: `Zmiana ${needle}`,
          legalBasis: [],
        }) as { status: string; changeId?: string };
        assert.equal(out.status, 'applied');
        ids.push(out.changeId!);
      }
      return { hub, opened, ids };
    };

    const a = await setupEdits(dirBatch);
    const b = await setupEdits(dirSingle);
    try {
      const batchOut = await a.hub.approveChanges(a.opened.docId, a.ids);
      assert.equal(batchOut.approvedCount, 3);
      assert.equal(batchOut.stoppedAt, undefined);
      assert.equal(batchOut.decisions.length, 3);

      for (const id of b.ids) {
        const singleOut = await b.hub.approveChange(b.opened.docId, id);
        assert.equal(singleOut.result.status, 'applied');
      }

      const normSession = (p: string) => {
        const raw = JSON.parse(fs.readFileSync(p, 'utf8')) as {
          approvedChangeIds?: string[];
          approvedChangeBindings?: Record<string, string>;
          decisions?: Array<Record<string, unknown>>;
          logs?: Array<Record<string, unknown>>;
        };
        const stripVol = (items: Array<Record<string, unknown>> = []) =>
          items.map(({ id: _id, timestamp: _ts, decision: _dec, ...rest }) => rest);
        return {
          approvedChangeIds: raw.approvedChangeIds,
          approvedChangeBindings: raw.approvedChangeBindings,
          decisions: stripVol(raw.decisions),
          logs: stripVol(raw.logs),
        };
      };
      assert.deepEqual(
        normSession(a.opened.model.sessionPath),
        normSession(b.opened.model.sessionPath),
        'batch approveChanges must write the exact same session.json content as N single approveChange calls',
      );
    } finally {
      await a.hub.close();
      await b.hub.close();
    }

    // Stop at first refusal: first own change approved, foreign change refuses, third own change untouched.
    const dirStop = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-stop-approve-'));
    try {
      fs.writeFileSync(path.join(dirStop, 'umowa.docx'), doc);
      const c = await setupEdits(dirStop);
      try {
        const snap = await c.hub.executeMcpTool('inspect_document', { docId: c.opened.docId }) as {
          trackedChanges: Array<{ changeId: string; author: string }>;
        };
        const foreign = snap.trackedChanges.find((ch) => ch.author === 'Kontrahent')!;
        const singleRefusal = await c.hub.approveChange(c.opened.docId, foreign.changeId);
        const res = await c.hub.approveChanges(c.opened.docId, [c.ids[0], foreign.changeId, c.ids[1]]);
        assert.equal(res.approvedCount, 1);
        assert.equal(res.stoppedAt?.changeId, foreign.changeId);
        assert.equal(res.stoppedAt?.reason, singleRefusal.decisionMessage);
        const byId = new Map(res.snapshot.trackedChanges.map((ch) => [ch.changeId, ch]));
        assert.equal(byId.get(c.ids[0])?.approved, true, 'first change was approved');
        assert.equal(byId.get(c.ids[1])?.approved, undefined, 'change after refusal stays unapproved');
      } finally {
        await c.hub.close();
      }
    } finally {
      fs.rmSync(dirStop, { recursive: true, force: true });
    }
  } finally {
    fs.rmSync(dirBatch, { recursive: true, force: true });
    fs.rmSync(dirSingle, { recursive: true, force: true });
  }
});
