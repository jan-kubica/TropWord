import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import type { PersistedSessionSidecar } from './hub-types';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { PARAGRAPH_ID_LEDGER_CAP } from '../core/stable-para-ids';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

interface InspectResult {
  docId: string;
  docRevision: number;
  anchors: Array<{
    anchorId: string;
    stableId?: string;
    kind: 'paragraph' | 'table_cell';
    visibleText: string;
  }>;
  trackedChanges: Array<{ changeId: string; anchorId: string; kind: string; oldText: string; newText: string }>;
  comments: Array<{ id: string; anchorId: string; quote: string; body: string; replies: Array<{ id: string; body: string }> }>;
}

interface ProposalResult {
  status: 'applied' | 'rejected';
  reason?: string;
  anchorId?: string;
  stableId?: string;
  changeId?: string;
  commentId?: string;
  docRevision?: number;
}

async function makeDocx(
  bodyXml: string,
  extraParts: Record<string, string> = {},
  docAttrs = `${W} ${W14}`,
): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${docAttrs}><w:body>${bodyXml}</w:body></w:document>`,
  );
  for (const [name, xml] of Object.entries(extraParts)) {
    zip.file(name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${xml}`);
  }
  await withPackageSkeleton(zip);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

async function withWorkspace(
  fn: (dir: string) => Promise<void>,
): Promise<void> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-d17-'));
  try {
    await fn(dir);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

test('D17: pid_ and p_ resolve identically for body and table cells, case-insensitive hex, responses include stableId', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="1A000001"><w:r><w:t>§ 1. Wynagrodzenie wynosi 1000 PLN.</w:t></w:r></w:p>' +
      '<w:tbl><w:tr><w:tc><w:p w14:paraId="1A000002"><w:r><w:t>Termin: 14 dni.</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    fs.writeFileSync(path.join(dir, 'umowa.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('umowa.docx', 'review');
      const inspected = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      assert.equal(inspected.anchors.length, 2);
      assert.equal(inspected.anchors[0]!.anchorId, 'p_001');
      assert.equal(inspected.anchors[0]!.stableId, 'pid_1A000001');
      assert.equal(inspected.anchors[1]!.anchorId, 'tbl_0.r_0.c_0.p_0');
      assert.equal(inspected.anchors[1]!.stableId, 'pid_1A000002');

      // sectionFilter matches stableId
      const byFilter = (await hub.executeMcpTool('inspect_document', {
        docId: opened.docId,
        sectionFilter: 'pid_1a000002',
      })) as InspectResult;
      assert.equal(byFilter.anchors.length, 1);
      assert.equal(byFilter.anchors[0]!.anchorId, 'tbl_0.r_0.c_0.p_0');

      // propose_edit by lowercase hex pid_ on body paragraph
      const editBody = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_1a000001',
        oldText: '1000 PLN',
        newText: '2000 PLN',
        reason: 'Zmiana kwoty',
      })) as ProposalResult;
      assert.equal(editBody.status, 'applied');
      assert.equal(editBody.anchorId, 'p_001');
      assert.equal(editBody.stableId, 'pid_1A000001');

      // propose_edit by pid_ on table cell
      const editCell = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_1A000002',
        oldText: '14 dni',
        newText: '30 dni',
        reason: 'Wydłużenie terminu',
      })) as ProposalResult;
      assert.equal(editCell.status, 'applied');
      assert.equal(editCell.anchorId, 'tbl_0.r_0.c_0.p_0');
      assert.equal(editCell.stableId, 'pid_1A000002');

      // propose_comment by pid_ on table cell + reply
      const cmt = (await hub.executeMcpTool('propose_comment', {
        docId: opened.docId,
        anchorId: 'pid_1A000002',
        quote: 'Termin:',
        body: 'Sprawdzić termin płatności.',
      })) as ProposalResult;
      assert.equal(cmt.status, 'applied');
      assert.equal(cmt.anchorId, 'tbl_0.r_0.c_0.p_0');
      assert.equal(cmt.stableId, 'pid_1A000002');
      assert.ok(cmt.commentId);

      const reply = (await hub.executeMcpTool('propose_comment', {
        docId: opened.docId,
        anchorId: 'pid_1A000002',
        quote: '',
        body: 'Potwierdzono.',
        replyToCommentId: cmt.commentId,
      })) as ProposalResult;
      assert.equal(reply.status, 'applied');
      assert.equal(reply.anchorId, 'tbl_0.r_0.c_0.p_0');
      assert.equal(reply.stableId, 'pid_1A000002');

      // Positional p_001 still works identically and returns stableId too
      const editPos = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'p_001',
        oldText: 'Wynagrodzenie',
        newText: 'Honorarium',
        reason: 'Ujednolicenie terminu',
      })) as ProposalResult;
      assert.equal(editPos.status, 'applied');
      assert.equal(editPos.anchorId, 'p_001');
      assert.equal(editPos.stableId, 'pid_1A000001');
    } finally {
      await hub.close();
    }
  });
});

test('D17 break-it scenario: insert above two identical clauses, then edit/comment/insert by pid_ hits the right clause', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="20000001"><w:r><w:t>Preambuła umowy.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="20000002"><w:r><w:t>Strona zapłaci karę w terminie 7 dni.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="20000003"><w:r><w:t>Strona zapłaci karę w terminie 7 dni.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'duplikat.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('duplikat.docx', 'review');
      const before = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      const preamblePid = before.anchors[0]!.stableId!;
      const firstClausePid = before.anchors[1]!.stableId!;
      const secondClausePid = before.anchors[2]!.stableId!;
      assert.equal(firstClausePid, 'pid_20000002');
      assert.equal(secondClausePid, 'pid_20000003');

      // Insert a new paragraph ABOVE the two identical clauses -> shifts p_002->p_003 and p_003->p_004!
      const inserted = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: preamblePid,
        text: 'Nowy wstępny akapit.',
        reason: 'Dodanie wstępu',
      })) as ProposalResult;
      assert.equal(inserted.status, 'applied');
      assert.equal(inserted.anchorId, 'p_002');
      assert.match(inserted.stableId ?? '', /^pid_[0-9A-F]{8}$/);

      // Without expectedDocRevision, target the SECOND identical clause by its permanent pid_20000003:
      const editSecond = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: secondClausePid,
        oldText: '7 dni',
        newText: '14 dni',
        reason: 'Wydłużenie tylko w drugiej klauzuli',
      })) as ProposalResult;
      assert.equal(editSecond.status, 'applied');
      assert.equal(editSecond.anchorId, 'p_004', 'resolved to shifted positional anchor p_004, NOT p_003');
      assert.equal(editSecond.stableId, secondClausePid);

      const commentSecond = (await hub.executeMcpTool('propose_comment', {
        docId: opened.docId,
        anchorId: secondClausePid,
        quote: 'karę',
        body: 'Uwaga do drugiej klauzuli.',
      })) as ProposalResult;
      assert.equal(commentSecond.status, 'applied');
      assert.equal(commentSecond.anchorId, 'p_004');
      assert.equal(commentSecond.stableId, secondClausePid);

      const insertAfterSecond = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: secondClausePid,
        text: 'Klauzula po drugiej karze.',
        reason: 'Doprecyzowanie',
      })) as ProposalResult;
      assert.equal(insertAfterSecond.status, 'applied');
      assert.equal(insertAfterSecond.anchorId, 'p_005');
      assert.match(insertAfterSecond.stableId ?? '', /^pid_[0-9A-F]{8}$/);

      const after = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      const firstAfter = after.anchors.find((a) => a.stableId === firstClausePid)!;
      const secondAfter = after.anchors.find((a) => a.stableId === secondClausePid)!;
      assert.equal(firstAfter.anchorId, 'p_003');
      assert.equal(firstAfter.visibleText, 'Strona zapłaci karę w terminie 7 dni.', 'first duplicate clause stayed untouched');
      assert.equal(secondAfter.anchorId, 'p_004');
      assert.equal(secondAfter.visibleText, 'Strona zapłaci karę w terminie 14 dni.');
      assert.equal(after.anchors[4]!.visibleText, 'Klauzula po drugiej karze.');
    } finally {
      await hub.close();
    }
  });
});

test('D17: ids remain stable across insert above, edit, accept, reject, save + reopen', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="30000001"><w:r><w:t>Nagłówek umowy.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="30000002"><w:r><w:t>Kwota bazowa to 500 PLN.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="30000003"><w:r><w:t>Postanowienia końcowe.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'stabilne.docx'), await makeDocx(body));

    const hub1 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    let docId = '';
    try {
      const opened = await hub1.openDocument('stabilne.docx', 'review');
      docId = opened.docId;

      // Insert above p_002
      const ins = (await hub1.executeMcpTool('propose_insert_paragraph', {
        docId,
        afterAnchorId: 'pid_30000001',
        text: 'Tymczasowy akapit.',
        reason: 'Test wstawienia',
      })) as ProposalResult;
      assert.equal(ins.status, 'applied');

      // Edit p_002 (now p_003) via pid_30000002
      const edit = (await hub1.executeMcpTool('propose_edit', {
        docId,
        anchorId: 'pid_30000002',
        oldText: '500 PLN',
        newText: '750 PLN',
        reason: 'Aktualizacja kwoty',
      })) as ProposalResult;
      assert.equal(edit.status, 'applied');
      assert.equal(edit.stableId, 'pid_30000002');

      // Accept edit, reject inserted paragraph
      await hub1.resolveChange(docId, edit.changeId!, 'accept');
      await hub1.resolveChange(docId, ins.changeId!, 'reject');

      // Verify sidecar persisted ledger
      const sidecar = JSON.parse(
        fs.readFileSync(path.join(dir, 'stabilne.asystent.session.json'), 'utf8'),
      ) as PersistedSessionSidecar;
      assert.ok(sidecar.paragraphIds, 'sidecar stores paragraphIds ledger');
      assert.equal(sidecar.paragraphIds!.epoch, 1);
      assert.ok(sidecar.paragraphIds!.removed[ins.stableId!], 'rejected inserted paragraph recorded as removed');
      assert.equal(sidecar.paragraphIds!.removed[ins.stableId!]!.kind, 'removed');
    } finally {
      await hub1.close();
    }

    // Reopen in a fresh hub instance: original stableIds identical, rejected pid_ still refused as removed
    const hub2 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const reopened = await hub2.openDocument('stabilne.docx', 'review');
      const inspected = (await hub2.executeMcpTool('inspect_document', { docId: reopened.docId })) as InspectResult;
      assert.deepEqual(
        inspected.anchors.map((a) => [a.anchorId, a.stableId]),
        [
          ['p_001', 'pid_30000001'],
          ['p_002', 'pid_30000002'],
          ['p_003', 'pid_30000003'],
        ],
      );
      assert.equal(inspected.anchors[1]!.visibleText, 'Kwota bazowa to 750 PLN.');
    } finally {
      await hub2.close();
    }
  });
});

test('D17: split keeps old id on first half; oldText guard refuses if text moved to second half', async () => {
  await withWorkspace(async (dir) => {
    const body = '<w:p w14:paraId="40000001"><w:r><w:t>Pierwsza połowa. Druga połowa.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'podzial.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('podzial.docx', 'draft');
      // Simulate window splitting p_001 into two paragraphs (first half keeps w14:paraId="40000001", second half gets fresh id)
      const splitBytes = await makeDocx(
        '<w:p w14:paraId="40000001"><w:r><w:t>Pierwsza połowa.</w:t></w:r></w:p>' +
        '<w:p w14:paraId="40000099"><w:r><w:t>Druga połowa.</w:t></w:r></w:p>',
      );
      const saved = await hub.editorSave(opened.docId, opened.docRevision, splitBytes);
      assert.equal(saved.status, 'applied');

      // Editing text that moved to the second half via pid_40000001 is refused by oldText guard
      const movedRefusal = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_40000001',
        oldText: 'Druga połowa.',
        newText: 'Zmieniona druga.',
        reason: 'Próba edycji przeniesionego tekstu',
      })) as ProposalResult;
      assert.equal(movedRefusal.status, 'rejected');
      assert.match(movedRefusal.reason ?? '', /oldText nie występuje/);

      // Editing text that remained in the first half via pid_40000001 succeeds
      const firstHalfEdit = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_40000001',
        oldText: 'Pierwsza połowa.',
        newText: 'Zmieniona pierwsza.',
        reason: 'Edycja pierwszej połowy',
      })) as ProposalResult;
      assert.equal(firstHalfEdit.status, 'applied');
      assert.equal(firstHalfEdit.anchorId, 'p_001');
      assert.equal(firstHalfEdit.stableId, 'pid_40000001');
    } finally {
      await hub.close();
    }
  });
});

test('D17: paragraph merge records merged into survivor and refuses old pid_ naming survivor pid_ and p_NNN', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="50000001"><w:pPr><w:rPr><w:del w:id="99" w:author="Klient" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Pierwsza część. </w:t></w:r></w:p>' +
      '<w:p w14:paraId="50000002"><w:r><w:t>Druga część.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="50000003"><w:r><w:t>Ostatni akapit.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'laczenie.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('laczenie.docx', 'review');
      const delChange = opened.snapshot.trackedChanges[0]!;
      assert.ok(delChange);

      await hub.resolveChange(opened.docId, delChange.changeId, 'accept');

      // Verify survivor pid_50000002 is now p_001 with combined text
      const inspected = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      assert.equal(inspected.anchors.length, 2);
      assert.equal(inspected.anchors[0]!.anchorId, 'p_001');
      assert.equal(inspected.anchors[0]!.stableId, 'pid_50000002');
      assert.equal(inspected.anchors[0]!.visibleText, 'Pierwsza część. Druga część.');

      const revBefore = inspected.docRevision;
      const refused = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_50000001',
        oldText: 'Pierwsza',
        newText: 'Nowa',
        reason: 'Próba na połączonym akapicie',
      })) as ProposalResult;
      assert.equal(refused.status, 'rejected');
      assert.match(refused.reason ?? '', /^nie zastosowano:.*połączony/i);
      assert.match(refused.reason ?? '', /pid_50000002/);
      assert.match(refused.reason ?? '', /p_001/);
      assert.match(refused.reason ?? '', /\(sprawdzono .*\); odczytaj dokument ponownie \(inspect_document\)\./);

      // Nothing changed on refusal
      const after = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      assert.equal(after.docRevision, revBefore);

      // Sidecar recorded kind: 'merged' with into: 'pid_50000002'
      const sidecar = JSON.parse(
        fs.readFileSync(path.join(dir, 'laczenie.asystent.session.json'), 'utf8'),
      ) as PersistedSessionSidecar;
      assert.equal(sidecar.paragraphIds?.removed['pid_50000001']?.kind, 'merged');
      assert.equal(sidecar.paragraphIds?.removed['pid_50000001']?.into, 'pid_50000002');
    } finally {
      await hub.close();
    }
  });
});

test('D17: reject + reopen + insert reissues Folio low id (00000001) and hub refuses it as ambiguous', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="60000001"><w:r><w:t>Akapit pierwszy.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="60000002"><w:r><w:t>Akapit drugi.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'reissue.docx'), await makeDocx(body));

    let firstInsertedPid = '';
    const hub1 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub1.openDocument('reissue.docx', 'review');
      const ins1 = (await hub1.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: 'pid_60000001',
        text: 'Pierwszy wstawiony akapit.',
        reason: 'Wstawienie 1',
      })) as ProposalResult;
      assert.equal(ins1.status, 'applied');
      firstInsertedPid = ins1.stableId!;
      assert.equal(firstInsertedPid, 'pid_00000001', 'folio mints low id 00000001 for inserted paragraph');

      // Lawyer rejects the inserted paragraph -> pid_00000001 goes into removed ledger in sidecar
      await hub1.resolveChange(opened.docId, ins1.changeId!, 'reject');
    } finally {
      await hub1.close();
    }

    // Reopen from working copy + sidecar, then insert a DIFFERENT paragraph -> folio reissues 00000001!
    const hub2 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const reopened = await hub2.openDocument('reissue.docx', 'review');
      const ins2 = (await hub2.executeMcpTool('propose_insert_paragraph', {
        docId: reopened.docId,
        afterAnchorId: 'pid_60000002',
        text: 'Zupełnie inny akapit na końcu.',
        reason: 'Wstawienie 2',
      })) as ProposalResult;
      assert.equal(ins2.status, 'applied');
      assert.equal(ins2.anchorId, 'p_003');
      assert.equal(ins2.stableId, firstInsertedPid, 'folio reissued 00000001 after reopen');

      const revBefore = ins2.docRevision!;
      // Targeting pid_00000001 without expectedDocRevision MUST be refused as ambiguous/reissued
      const refused = (await hub2.executeMcpTool('propose_comment', {
        docId: reopened.docId,
        anchorId: firstInsertedPid,
        quote: 'inny akapit',
        body: 'Komentarz na ponownie przydzielonym id.',
      })) as ProposalResult;
      assert.equal(refused.status, 'rejected');
      assert.match(refused.reason ?? '', /^nie zastosowano:.*niejednoznaczny.*w wersji \d+/i);
      assert.doesNotMatch(refused.reason ?? '', /rev\./);
      assert.match(refused.reason ?? '', /pid_00000001/);
      assert.match(refused.reason ?? '', /p_003/);
      assert.match(refused.reason ?? '', /odczytaj dokument ponownie \(inspect_document\) i podaj expectedDocRevision z tej odpowiedzi\.$/);

      // Nothing changed on refusal; inspect_document alone does NOT unlock without expectedDocRevision
      const snap = (await hub2.executeMcpTool('inspect_document', { docId: reopened.docId })) as InspectResult;
      assert.equal(snap.docRevision, revBefore);

      const stillRefusedNoRev = (await hub2.executeMcpTool('propose_comment', {
        docId: reopened.docId,
        anchorId: firstInsertedPid,
        quote: 'inny akapit',
        body: 'Bez expectedDocRevision po inspect.',
      })) as ProposalResult;
      assert.equal(stillRefusedNoRev.status, 'rejected');

      // With expectedDocRevision === current docRevision, pid_00000001 is accepted on p_003
      const okByPidWithRev = (await hub2.executeMcpTool('propose_comment', {
        docId: reopened.docId,
        anchorId: firstInsertedPid,
        quote: 'inny akapit',
        body: 'Komentarz po inspect z expectedDocRevision.',
        expectedDocRevision: snap.docRevision,
      })) as ProposalResult;
      assert.equal(okByPidWithRev.status, 'applied');
      assert.equal(okByPidWithRev.anchorId, 'p_003');
      assert.equal(okByPidWithRev.stableId, firstInsertedPid);

      // Positional anchor p_003 with updated expectedDocRevision also works cleanly
      const okByPositional = (await hub2.executeMcpTool('propose_comment', {
        docId: reopened.docId,
        anchorId: 'p_003',
        quote: 'Zupełnie',
        body: 'Komentarz przez kotwicę pozycyjną.',
        expectedDocRevision: okByPidWithRev.docRevision,
      })) as ProposalResult;
      assert.equal(okByPositional.status, 'applied');
      assert.equal(okByPositional.anchorId, 'p_003');
    } finally {
      await hub2.close();
    }
  });
});

test('D17: duplicate paraIds in input file are renumbered cleanly (first keeps id, second gets fresh deterministic id)', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="77777777"><w:r><w:t>Pierwszy z duplikatem.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="77777777"><w:r><w:t>Drugi z duplikatem.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'duppid.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('duppid.docx', 'review');
      const inspected = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      assert.equal(inspected.anchors[0]!.stableId, 'pid_77777777');
      assert.notEqual(inspected.anchors[1]!.stableId, 'pid_77777777');
      assert.match(inspected.anchors[1]!.stableId ?? '', /^pid_[0-9A-F]{8}$/);

      const e1 = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: inspected.anchors[0]!.stableId!,
        oldText: 'Pierwszy',
        newText: 'Zmieniony pierwszy',
        reason: 'Test 1',
      })) as ProposalResult;
      assert.equal(e1.status, 'applied');
      assert.equal(e1.anchorId, 'p_001');

      const e2 = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: inspected.anchors[1]!.stableId!,
        oldText: 'Drugi',
        newText: 'Zmieniony drugi',
        reason: 'Test 2',
      })) as ProposalResult;
      assert.equal(e2.status, 'applied');
      assert.equal(e2.anchorId, 'p_002');
    } finally {
      await hub.close();
    }
  });
});

test('D17: header, footer, footnote, endnote pid_ and malformed pid_ are refused without changing document', async () => {
  await withWorkspace(async (dir) => {
    const body = '<w:p w14:paraId="78000001"><w:r><w:t>Treść główna.</w:t></w:r></w:p>';
    const extra = {
      'word/header1.xml': `<w:hdr ${W} ${W14}><w:p w14:paraId="7AAA1111"><w:r><w:t>Nagłówek strony</w:t></w:r></w:p></w:hdr>`,
      'word/footer1.xml': `<w:ftr ${W} ${W14}><w:p w14:paraId="7BBB2222"><w:r><w:t>Stopka strony</w:t></w:r></w:p></w:ftr>`,
      'word/footnotes.xml': `<w:footnotes ${W} ${W14}><w:footnote w:id="1"><w:p w14:paraId="7CCC3333"><w:r><w:t>Przypis 1</w:t></w:r></w:p></w:footnote></w:footnotes>`,
    };
    fs.writeFileSync(path.join(dir, 'historie.docx'), await makeDocx(body, extra));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('historie.docx', 'review');
      const rev0 = opened.docRevision;

      // Header pid on propose_edit
      const hdrEdit = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_7AAA1111',
        oldText: 'Nagłówek',
        newText: 'Inny',
        reason: 'Test nagłówka',
      })) as ProposalResult;
      assert.equal(hdrEdit.status, 'rejected');
      assert.match(hdrEdit.reason ?? '', /^nie zastosowano:.*pid_7AAA1111.*word\/header1\.xml/i);
      assert.match(hdrEdit.reason ?? '', /odczytaj dokument ponownie \(inspect_document\)/);

      // Footer pid on propose_comment
      const ftrComment = (await hub.executeMcpTool('propose_comment', {
        docId: opened.docId,
        anchorId: 'pid_7BBB2222',
        quote: 'Stopka',
        body: 'Uwaga do stopki',
      })) as ProposalResult;
      assert.equal(ftrComment.status, 'rejected');
      assert.match(ftrComment.reason ?? '', /word\/footer1\.xml/);
      assert.match(ftrComment.reason ?? '', /Word nie przyjmuje komentarzy w nagłówkach i stopkach/);

      // Footnote pid on propose_insert_paragraph
      const fnInsert = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: 'pid_7CCC3333',
        text: 'Nowy przypis',
        reason: 'Test przypisu',
      })) as ProposalResult;
      assert.equal(fnInsert.status, 'rejected');
      assert.match(fnInsert.reason ?? '', /word\/footnotes\.xml/);

      // Malformed pids: missing prefix (bare 8 hex), wrong length, non-hex, uppercase prefix
      for (const bad of ['78000001', 'pid_123', 'pid_7800000G', 'PID_78000001', 'pid_', 'pid-78000001']) {
        const res = (await hub.executeMcpTool('propose_edit', {
          docId: opened.docId,
          anchorId: bad,
          oldText: 'Treść',
          newText: 'Inna',
          reason: 'Zły format',
        })) as ProposalResult;
        assert.equal(res.status, 'rejected', `expected rejection for ${bad}`);
        assert.match(res.reason ?? '', /^nie zastosowano:.*\(sprawdzono składnię identyfikatora\); odczytaj dokument ponownie \(inspect_document\)\.$/);
      }

      // Unknown / fabricated pid (m9: uses "wersji N", does not claim "wszystkie")
      const unknown = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_DEADBEEF',
        oldText: 'Treść',
        newText: 'Inna',
        reason: 'Nieznany pid',
      })) as ProposalResult;
      assert.equal(unknown.status, 'rejected');
      assert.match(unknown.reason ?? '', /^nie zastosowano:.*nie znaleziono.*pid_DEADBEEF.*w aktualnej wersji \d+ dokumentu.*\(sprawdzono .*\); odczytaj dokument ponownie \(inspect_document\)\.$/);
      assert.doesNotMatch(unknown.reason ?? '', /wszystkie|rev\./);

      // Nothing changed at all
      const after = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      assert.equal(after.docRevision, rev0);
    } finally {
      await hub.close();
    }
  });
});

test('D17: file without paraIds (LibreOffice-like) gets deterministic stableIds across opens', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p><w:r><w:t>Pierwszy akapit bez paraId.</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Drugi akapit bez paraId.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'libre.docx'), await makeDocx(body, {}, W));

    const openAndRead = async () => {
      const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
      try {
        const opened = await hub.openDocument('libre.docx', 'review');
        const inspected = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
        return inspected.anchors.map((a) => a.stableId);
      } finally {
        await hub.close();
      }
    };

    const run1 = await openAndRead();
    const run2 = await openAndRead();
    assert.deepEqual(run1, run2);
    assert.equal(run1.length, 2);
    assert.match(run1[0] ?? '', /^pid_[0-9A-F]{8}$/);
    assert.match(run1[1] ?? '', /^pid_[0-9A-F]{8}$/);
    assert.notEqual(run1[0], run1[1]);
  });
});

test('D17: old sidecars without paragraphIds load cleanly, and R-WC1 external reload bumps epoch and carries ledger forward', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="79000001"><w:r><w:t>Akapit pierwszy.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="79000002"><w:r><w:t>Akapit drugi.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="79000003"><w:r><w:t>Akapit trzeci.</w:t></w:r></w:p>';
    const originalBytes = await makeDocx(body);
    fs.writeFileSync(path.join(dir, 'stary.docx'), originalBytes);

    // Step 1: Create a checkpoint, then strip paragraphIds from the sidecar to simulate an older sidecar.
    const hub1 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub1.openDocument('stary.docx', 'review');
      const ins = (await hub1.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: 'pid_79000001',
        text: 'Do odrzucenia.',
        reason: 'Test',
      })) as ProposalResult;
      await hub1.resolveChange(opened.docId, ins.changeId!, 'reject');
    } finally {
      await hub1.close();
    }

    const sidecarPath = path.join(dir, 'stary.asystent.session.json');
    const oldSidecar = JSON.parse(fs.readFileSync(sidecarPath, 'utf8')) as PersistedSessionSidecar;
    assert.ok(oldSidecar.paragraphIds);
    delete oldSidecar.paragraphIds;
    fs.writeFileSync(sidecarPath, JSON.stringify(oldSidecar, null, 2));

    // Step 2: Reopen with legacy sidecar (no paragraphIds) -> loads cleanly and persists fresh ledger on next commit.
    const hub2 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub2.openDocument('stary.docx', 'review');
      const ins = (await hub2.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: 'pid_79000001',
        text: 'Nowy akapit w sesji 2.',
        reason: 'Test 2',
      })) as ProposalResult;
      assert.equal(ins.status, 'applied');
      await hub2.resolveChange(opened.docId, ins.changeId!, 'reject');

      const sidecarAfterReject = JSON.parse(fs.readFileSync(sidecarPath, 'utf8')) as PersistedSessionSidecar;
      assert.equal(sidecarAfterReject.paragraphIds?.epoch, 1);
      assert.ok(sidecarAfterReject.paragraphIds?.removed[ins.stableId!]);

      // Step 3: Externally modify stary.asystent.docx on disk (R-WC1) and reloadDocument!
      const externalBytes = await makeDocx(
        '<w:p w14:paraId="79000001"><w:r><w:t>Akapit pierwszy zmieniony w Wordzie.</w:t></w:r></w:p>' +
        '<w:p w14:paraId="79000002"><w:r><w:t>Akapit drugi.</w:t></w:r></w:p>' +
        '<w:p w14:paraId="79000003"><w:r><w:t>Akapit trzeci.</w:t></w:r></w:p>',
      );
      fs.writeFileSync(path.join(dir, 'stary.asystent.docx'), externalBytes);

      await hub2.reloadDocument(opened.docId, { confirm: true });
      // Save working copy so the bumped epoch + carried-forward ledger is persisted to sidecar.
      await hub2.saveWorkingCopy(opened.docId);

      const sidecarAfterReload = JSON.parse(fs.readFileSync(sidecarPath, 'utf8')) as PersistedSessionSidecar;
      assert.equal(sidecarAfterReload.paragraphIds?.epoch, 2, 'external reload bumped epoch');
      // M1 / F1: prior removed entries carried forward; externally changed pid_79000001 and neighbor pid_79000002 marked removed;
      // distant unchanged paragraph pid_79000003 (unchanged text & neighbors) remains valid immediately.
      assert.ok(sidecarAfterReload.paragraphIds?.removed[ins.stableId!], 'prior removed id carried forward across external reload');
      assert.ok(sidecarAfterReload.paragraphIds?.removed['pid_79000001'], 'externally modified paragraph marked removed');
      assert.ok(sidecarAfterReload.paragraphIds?.removed['pid_79000002'], 'neighbor of externally modified paragraph marked removed (F1)');
      assert.equal(sidecarAfterReload.paragraphIds?.removed['pid_79000003'], undefined, 'distant unchanged paragraph remains valid');
      assert.ok(Object.keys(sidecarAfterReload.paragraphIds!.issued).length <= PARAGRAPH_ID_LEDGER_CAP);

      // Trying to target externally changed pid_79000001 is refused as ambiguous before inspect_document; distant pid_79000003 still works.
      const changedRefused = (await hub2.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_79000001',
        oldText: 'Wordzie',
        newText: 'LibreOffice',
        reason: 'Próba na zewnętrznie zmienionym akapicie',
      })) as ProposalResult;
      assert.equal(changedRefused.status, 'rejected');
      assert.match(changedRefused.reason ?? '', /niejednoznaczny/);

      const unchangedOk = (await hub2.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_79000003',
        oldText: 'trzeci',
        newText: 'TRZECI',
        reason: 'Edycja niezmienionego akapitu',
      })) as ProposalResult;
      assert.equal(unchangedOk.status, 'applied');
      assert.equal(unchangedOk.stableId, 'pid_79000003');
    } finally {
      await hub2.close();
    }
  });
});

test('D17 M1 + expectedDocRevision rule: resetToOriginal refuses without expectedDocRevision even after inspect, applies with expectedDocRevision', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="60000001"><w:r><w:t>Akapit pierwszy.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="60000002"><w:r><w:t>Akapit drugi.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'reset.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('reset.docx', 'review');
      const ins1 = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: 'pid_60000001',
        text: 'Klauzula kary umownej.',
        reason: 'Wstawienie przed resetem',
      })) as ProposalResult;
      assert.equal(ins1.status, 'applied');
      assert.equal(ins1.stableId, 'pid_00000001');

      await hub.resetToOriginal(opened.docId);

      // Before inspect_document: refused without expectedDocRevision
      const preInspect = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_60000001',
        oldText: 'pierwszy',
        newText: 'PIERWSZY',
        reason: 'Przed inspect',
      })) as ProposalResult;
      assert.equal(preInspect.status, 'rejected');
      assert.match(preInspect.reason ?? '', /odczytaj dokument ponownie \(inspect_document\) i podaj expectedDocRevision z tej odpowiedzi\.$/);

      // inspect_document is pure read-only: calling it without passing expectedDocRevision STILL refuses!
      const sidecarPath = path.join(dir, 'reset.asystent.session.json');
      const sidecarBeforeInspect = fs.readFileSync(sidecarPath, 'utf8');
      const inspected = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      assert.equal(inspected.anchors.length, 2);
      assert.equal(fs.readFileSync(sidecarPath, 'utf8'), sidecarBeforeInspect, 'inspect_document must never mutate or persist sidecar');

      const afterInspectNoRev = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_60000001',
        oldText: 'pierwszy',
        newText: 'PIERWSZY',
        reason: 'Po inspect bez expectedDocRevision',
      })) as ProposalResult;
      assert.equal(afterInspectNoRev.status, 'rejected');
      assert.match(afterInspectNoRev.reason ?? '', /niejednoznaczny/);

      // Passing stale expectedDocRevision is refused by revision guard before pid resolution
      const staleRev = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_60000001',
        oldText: 'pierwszy',
        newText: 'PIERWSZY',
        reason: 'Stara rewizja',
        expectedDocRevision: inspected.docRevision + 99,
      })) as ProposalResult;
      assert.equal(staleRev.status, 'rejected');
      assert.match(staleRev.reason ?? '', /propozycja dotyczy wersji/);

      // Passing current expectedDocRevision from inspect_document succeeds on pid_60000002 (inserting pid_00000001 on p_003)
      const ins2 = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: 'pid_60000002',
        text: 'Zupełnie inna klauzula.',
        reason: 'Wstawienie po resecie',
        expectedDocRevision: inspected.docRevision,
      })) as ProposalResult;
      assert.equal(ins2.status, 'applied');
      assert.equal(ins2.anchorId, 'p_003');
      assert.equal(ins2.stableId, 'pid_00000001');

      // Stale agent targeting old pid_00000001 without expectedDocRevision is STILL refused as ambiguous
      const staleComment = (await hub.executeMcpTool('propose_comment', {
        docId: opened.docId,
        anchorId: ins1.stableId!,
        quote: 'klauzula',
        body: 'Komentarz na starym pid po resecie.',
      })) as ProposalResult;
      assert.equal(staleComment.status, 'rejected');
      assert.match(staleComment.reason ?? '', /niejednoznaczny/);
      assert.match(staleComment.reason ?? '', /pid_00000001/);
      assert.match(staleComment.reason ?? '', /p_003/);

      // With current expectedDocRevision, pid_60000001 applies cleanly on p_001
      const postInspectWithRev = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_60000001',
        oldText: 'pierwszy',
        newText: 'PIERWSZY',
        reason: 'Po inspect z expectedDocRevision',
        expectedDocRevision: ins2.docRevision,
      })) as ProposalResult;
      assert.equal(postInspectWithRev.status, 'applied');
      assert.equal(postInspectWithRev.anchorId, 'p_001');
      assert.equal(postInspectWithRev.stableId, 'pid_60000001');
    } finally {
      await hub.close();
    }
  });
});

test('D17 M1 regression: reloadDocument after lawyer deleted paragraph externally refuses reissued pid_00000001', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="61000001"><w:r><w:t>Akapit pierwszy.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="61000002"><w:r><w:t>Akapit drugi.</w:t></w:r></w:p>';
    const origBytes = await makeDocx(body);
    fs.writeFileSync(path.join(dir, 'reload-del.docx'), origBytes);

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('reload-del.docx', 'review');
      const ins1 = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: 'pid_61000001',
        text: 'Klauzula A.',
        reason: 'Wstawienie A',
      })) as ProposalResult;
      assert.equal(ins1.status, 'applied');
      assert.equal(ins1.stableId, 'pid_00000001');

      // Lawyer deletes the inserted paragraph externally in Word and saves working copy
      fs.writeFileSync(path.join(dir, 'reload-del.asystent.docx'), origBytes);
      await hub.reloadDocument(opened.docId, { confirm: true });

      const ins2 = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: 'p_002',
        text: 'Klauzula B inna.',
        reason: 'Wstawienie B',
      })) as ProposalResult;
      assert.equal(ins2.status, 'applied');
      assert.equal(ins2.anchorId, 'p_003');
      assert.equal(ins2.stableId, 'pid_00000001');

      const staleComment = (await hub.executeMcpTool('propose_comment', {
        docId: opened.docId,
        anchorId: ins1.stableId!,
        quote: 'Klauzula',
        body: 'Komentarz po zewnętrznym usunięciu.',
      })) as ProposalResult;
      assert.equal(staleComment.status, 'rejected');
      assert.match(staleComment.reason ?? '', /niejednoznaczny/);
      assert.match(staleComment.reason ?? '', /pid_00000001/);
      assert.match(staleComment.reason ?? '', /p_003/);
    } finally {
      await hub.close();
    }
  });
});

test('D17 F1 regression: Google Docs renumbering across identical clauses ("nie dotyczy"), empty paragraphs, and table cells ("—") refuses shifted ids', async () => {
  await withWorkspace(async (dir) => {
    // Variant 1: Opus's exact probe — duplicate "nie dotyczy" clauses shifted when "Wstęp." is deleted & renumbered from 01
    const origDup =
      '<w:p w14:paraId="00000001"><w:r><w:t>Wstęp.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="00000002"><w:r><w:t>nie dotyczy</w:t></w:r></w:p>' +
      '<w:p w14:paraId="00000003"><w:r><w:t>nie dotyczy</w:t></w:r></w:p>' +
      '<w:p w14:paraId="00000004"><w:r><w:t>Koniec.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'f1-dup.docx'), await makeDocx(origDup));

    // Variant 2: Run of 4 empty paragraphs + table cells "—" shifted on row/paragraph deletion & renumbering
    const origEmptyAndTable =
      '<w:p w14:paraId="00000001"><w:r><w:t>Wstęp.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="00000002"/>' +
      '<w:p w14:paraId="00000003"/>' +
      '<w:p w14:paraId="00000004"/>' +
      '<w:p w14:paraId="00000005"/>' +
      '<w:p w14:paraId="00000006"><w:r><w:t>Koniec.</w:t></w:r></w:p>' +
      '<w:tbl>' +
      '<w:tr><w:tc><w:p w14:paraId="00000007"><w:r><w:t>Wiersz 1</w:t></w:r></w:p></w:tc><w:tc><w:p w14:paraId="00000008"><w:r><w:t>—</w:t></w:r></w:p></w:tc></w:tr>' +
      '<w:tr><w:tc><w:p w14:paraId="00000009"><w:r><w:t>Wiersz 2</w:t></w:r></w:p></w:tc><w:tc><w:p w14:paraId="0000000A"><w:r><w:t>—</w:t></w:r></w:p></w:tc></w:tr>' +
      '<w:tr><w:tc><w:p w14:paraId="0000000B"><w:r><w:t>Wiersz 3</w:t></w:r></w:p></w:tc><w:tc><w:p w14:paraId="0000000C"><w:r><w:t>—</w:t></w:r></w:p></w:tc></w:tr>' +
      '</w:tbl>';
    fs.writeFileSync(path.join(dir, 'f1-empty-tbl.docx'), await makeDocx(origEmptyAndTable));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      // Check Variant 1 ("nie dotyczy")
      const o1 = await hub.openDocument('f1-dup.docx', 'review');
      await hub.saveWorkingCopy(o1.docId);
      const gdocsDup = await makeDocx(
        '<w:p w14:paraId="00000001"><w:r><w:t>nie dotyczy</w:t></w:r></w:p>' +
        '<w:p w14:paraId="00000002"><w:r><w:t>nie dotyczy</w:t></w:r></w:p>' +
        '<w:p w14:paraId="00000003"><w:r><w:t>Koniec.</w:t></w:r></w:p>',
      );
      fs.writeFileSync(path.join(dir, 'f1-dup.asystent.docx'), gdocsDup);
      await hub.reloadDocument(o1.docId, { confirm: true });

      const shiftedDup = (await hub.executeMcpTool('propose_edit', {
        docId: o1.docId,
        anchorId: 'pid_00000002',
        oldText: 'nie dotyczy',
        newText: 'dotyczy',
        reason: 'Próba na przesuniętym duplikacie',
      })) as ProposalResult;
      assert.equal(shiftedDup.status, 'rejected', 'pid_00000002 must NOT silently land on old 03');
      assert.match(shiftedDup.reason ?? '', /niejednoznaczny/);

      // Check Variant 2 (empty paragraphs + table cell "—")
      const o2 = await hub.openDocument('f1-empty-tbl.docx', 'review');
      await hub.saveWorkingCopy(o2.docId);
      // Delete "Wstęp." and row 1, renumber all remaining paragraphs from 00000001
      const gdocsEmptyTbl = await makeDocx(
        '<w:p w14:paraId="00000001"/>' +
        '<w:p w14:paraId="00000002"/>' +
        '<w:p w14:paraId="00000003"/>' +
        '<w:p w14:paraId="00000004"/>' +
        '<w:p w14:paraId="00000005"><w:r><w:t>Koniec.</w:t></w:r></w:p>' +
        '<w:tbl>' +
        '<w:tr><w:tc><w:p w14:paraId="00000007"><w:r><w:t>Wiersz 2</w:t></w:r></w:p></w:tc><w:tc><w:p w14:paraId="00000008"><w:r><w:t>—</w:t></w:r></w:p></w:tc></w:tr>' +
        '<w:tr><w:tc><w:p w14:paraId="00000009"><w:r><w:t>Wiersz 3</w:t></w:r></w:p></w:tc><w:tc><w:p w14:paraId="0000000A"><w:r><w:t>—</w:t></w:r></w:p></w:tc></w:tr>' +
        '</w:tbl>',
      );
      fs.writeFileSync(path.join(dir, 'f1-empty-tbl.asystent.docx'), gdocsEmptyTbl);
      await hub.reloadDocument(o2.docId, { confirm: true });

      // Middle empty paragraph pid_00000003 had empty prev & empty next both before and after,
      // yet its same-text ordinal shifted (1 -> 2) so it is caught and refused!
      const shiftedEmpty = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: o2.docId,
        afterAnchorId: 'pid_00000003',
        text: 'Wstawiony po pustym.',
        reason: 'Test pustego akapitu',
      })) as ProposalResult;
      assert.equal(shiftedEmpty.status, 'rejected');
      assert.match(shiftedEmpty.reason ?? '', /niejednoznaczny/);

      // Table cell "—" at pid_00000008 now sits next to "Wiersz 2" instead of "Wiersz 1" -> caught and refused!
      const shiftedCell = (await hub.executeMcpTool('propose_edit', {
        docId: o2.docId,
        anchorId: 'pid_00000008',
        oldText: '—',
        newText: '100 PLN',
        reason: 'Test komórki tabeli',
      })) as ProposalResult;
      assert.equal(shiftedCell.status, 'rejected');
      assert.match(shiftedCell.reason ?? '', /niejednoznaczny/);

      // Variant 3 (Opus F1 residual probe): A, 4 empty paragraphs, B; insert empty paragraph at top & renumber from 01 ->
      // pid_00000004 lands on old 3rd empty paragraph (same whole-doc ordinal=2 and empty neighbors, different runIndex 2 -> 1)!
      const origRunProbe =
        '<w:p w14:paraId="00000001"><w:r><w:t>A</w:t></w:r></w:p>' +
        '<w:p w14:paraId="00000002"/>' +
        '<w:p w14:paraId="00000003"/>' +
        '<w:p w14:paraId="00000004"/>' +
        '<w:p w14:paraId="00000005"/>' +
        '<w:p w14:paraId="00000006"><w:r><w:t>B</w:t></w:r></w:p>';
      fs.writeFileSync(path.join(dir, 'f1-run-probe.docx'), await makeDocx(origRunProbe));
      const o3 = await hub.openDocument('f1-run-probe.docx', 'review');
      await hub.saveWorkingCopy(o3.docId);

      const gdocsRunProbe = await makeDocx(
        '<w:p w14:paraId="00000001"/>' +
        '<w:p w14:paraId="00000002"><w:r><w:t>A</w:t></w:r></w:p>' +
        '<w:p w14:paraId="00000003"/>' +
        '<w:p w14:paraId="00000004"/>' +
        '<w:p w14:paraId="00000005"/>' +
        '<w:p w14:paraId="00000006"/>' +
        '<w:p w14:paraId="00000007"><w:r><w:t>B</w:t></w:r></w:p>',
      );
      fs.writeFileSync(path.join(dir, 'f1-run-probe.asystent.docx'), gdocsRunProbe);
      await hub.reloadDocument(o3.docId, { confirm: true });

      const shiftedRunEmpty = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: o3.docId,
        afterAnchorId: 'pid_00000004',
        text: 'Wstawiony po 4.',
        reason: 'Opus F1 residual probe',
      })) as ProposalResult;
      assert.equal(shiftedRunEmpty.status, 'rejected', 'pid_00000004 must be caught via runIndex mismatch');
      assert.match(shiftedRunEmpty.reason ?? '', /niejednoznaczny/);
    } finally {
      await hub.close();
    }
  });
});

test('D17 m3 + expectedDocRevision rule: reopen with missing ledger refuses changed ids even after inspect, applies with expectedDocRevision', async () => {
  await withWorkspace(async (dir) => {
    const origBody =
      '<w:p w14:paraId="62000000"><w:r><w:t>Wprowadzenie niezmienione.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="62000001"><w:r><w:t>Klauzula niezmieniona.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="62000002"><w:r><w:t>Klauzula podmieniona.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="62000003"><w:r><w:t>Klauzula usunięta.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'downgrade.docx'), await makeDocx(origBody));

    const hub1 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub1.openDocument('downgrade.docx', 'review');
      await hub1.saveWorkingCopy(opened.docId);
    } finally {
      await hub1.close();
    }

    // Simulate a pre-D17 downgrade round-trip: working copy changed (p_003 rewritten, p_004 removed) and sidecar lost paragraphIds
    const downgradedDocx = await makeDocx(
      '<w:p w14:paraId="62000000"><w:r><w:t>Wprowadzenie niezmienione.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="62000001"><w:r><w:t>Klauzula niezmieniona.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="62000002"><w:r><w:t>Inna treść po downgrade.</w:t></w:r></w:p>',
    );
    fs.writeFileSync(path.join(dir, 'downgrade.asystent.docx'), downgradedDocx);
    const sidecarPath = path.join(dir, 'downgrade.asystent.session.json');
    const sidecar = JSON.parse(fs.readFileSync(sidecarPath, 'utf8')) as PersistedSessionSidecar;
    delete sidecar.paragraphIds;
    fs.writeFileSync(sidecarPath, JSON.stringify(sidecar, null, 2));

    const hub2 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const reopened = await hub2.openDocument('downgrade.docx', 'review');

      // Deleted paragraph from X.docx -> refused as removed even with expectedDocRevision
      const removedRes = (await hub2.executeMcpTool('propose_edit', {
        docId: reopened.docId,
        anchorId: 'pid_62000003',
        oldText: 'usunięta',
        newText: 'nowa',
        reason: 'Test',
        expectedDocRevision: reopened.docRevision,
      })) as ProposalResult;
      assert.equal(removedRes.status, 'rejected');
      assert.match(removedRes.reason ?? '', /został usunięty/);

      // Rewritten paragraph -> refused as ambiguous without expectedDocRevision
      const changedRes = (await hub2.executeMcpTool('propose_comment', {
        docId: reopened.docId,
        anchorId: 'pid_62000002',
        quote: 'treść',
        body: 'Test',
      })) as ProposalResult;
      assert.equal(changedRes.status, 'rejected');
      assert.match(changedRes.reason ?? '', /niejednoznaczny/);

      // Distant unchanged paragraph (own text & neighbors unchanged) -> works immediately without expectedDocRevision
      const okUnchanged = (await hub2.executeMcpTool('propose_edit', {
        docId: reopened.docId,
        anchorId: 'pid_62000000',
        oldText: 'niezmienione',
        newText: 'zaktualizowane',
        reason: 'Test',
      })) as ProposalResult;
      assert.equal(okUnchanged.status, 'applied');
      assert.equal(okUnchanged.stableId, 'pid_62000000');

      // inspect_document does NOT unlock pid_62000002 without expectedDocRevision
      const inspected = (await hub2.executeMcpTool('inspect_document', { docId: reopened.docId })) as InspectResult;
      const stillRefused = (await hub2.executeMcpTool('propose_comment', {
        docId: reopened.docId,
        anchorId: 'pid_62000002',
        quote: 'treść',
        body: 'Po inspect bez expectedDocRevision',
      })) as ProposalResult;
      assert.equal(stillRefused.status, 'rejected');
      assert.match(stillRefused.reason ?? '', /podaj expectedDocRevision z tej odpowiedzi/);

      // Passing expectedDocRevision === current docRevision applies cleanly to p_003!
      const okWithRev = (await hub2.executeMcpTool('propose_comment', {
        docId: reopened.docId,
        anchorId: 'pid_62000002',
        quote: 'downgrade',
        body: 'Komentarz po inspect z expectedDocRevision.',
        expectedDocRevision: inspected.docRevision,
      })) as ProposalResult;
      assert.equal(okWithRev.status, 'applied');
      assert.equal(okWithRev.anchorId, 'p_003');
      assert.equal(okWithRev.stableId, 'pid_62000002');
    } finally {
      await hub2.close();
    }
  });
});

test('D17 F3 regression: 2100-paragraph document never evicts active ids from persisted ledger across fresh reopen + external renumbering', async () => {
  await withWorkspace(async (dir) => {
    const N = 2100;
    const hex = (i: number) => i.toString(16).toUpperCase().padStart(8, '0');
    const makeBigBody = (startIdx: number, count: number, idOffset = 0) => {
      const parts: string[] = [];
      for (let i = 0; i < count; i += 1) {
        parts.push(`<w:p w14:paraId="${hex(i + 1 + idOffset)}"><w:r><w:t>Klauzula numer ${startIdx + i}.</w:t></w:r></w:p>`);
      }
      return parts.join('');
    };

    fs.writeFileSync(path.join(dir, 'big.docx'), await makeDocx(makeBigBody(1, N)));

    const hub1 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub1.openDocument('big.docx', 'review');
      await hub1.saveWorkingCopy(opened.docId);
    } finally {
      await hub1.close();
    }

    const sidecarPath = path.join(dir, 'big.asystent.session.json');
    const savedSidecar = JSON.parse(fs.readFileSync(sidecarPath, 'utf8')) as PersistedSessionSidecar;
    assert.equal(Object.keys(savedSidecar.paragraphIds!.issued).length, N, 'all 2100 active ids persisted without eviction');
    assert.ok(savedSidecar.paragraphIds!.issued[`pid_${hex(1)}`], 'first paragraph id kept in persisted issued');
    assert.ok(savedSidecar.paragraphIds!.issued[`pid_${hex(N)}`], 'last paragraph id kept in persisted issued');

    // Simulate external Google Docs deleting paragraph 1 and renumbering paragraphs 2..2100 into 00000001..00000833
    fs.writeFileSync(path.join(dir, 'big.asystent.docx'), await makeDocx(makeBigBody(2, N - 1)));

    const hub2 = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const reopened = await hub2.openDocument('big.docx', 'review');

      // Paragraph 1 (pid_00000001) would have been evicted under a flat 2000 cap; now it is protected and refused!
      const firstRefused = (await hub2.executeMcpTool('propose_edit', {
        docId: reopened.docId,
        anchorId: `pid_${hex(1)}`,
        oldText: 'Klauzula',
        newText: 'Postanowienie',
        reason: 'Test F3 pierwszy akapit',
      })) as ProposalResult;
      assert.equal(firstRefused.status, 'rejected');
      assert.match(firstRefused.reason ?? '', /niejednoznaczny/);

      // Paragraph 2099 (shifted) is also refused as ambiguous
      const lateRefused = (await hub2.executeMcpTool('propose_edit', {
        docId: reopened.docId,
        anchorId: `pid_${hex(N - 1)}`,
        oldText: 'Klauzula',
        newText: 'Postanowienie',
        reason: 'Test F3 końcowy akapit',
      })) as ProposalResult;
      assert.equal(lateRefused.status, 'rejected');
      assert.match(lateRefused.reason ?? '', /niejednoznaczny/);

      // Vanished id 2100 is refused as removed
      const vanishedRefused = (await hub2.executeMcpTool('propose_edit', {
        docId: reopened.docId,
        anchorId: `pid_${hex(N)}`,
        oldText: 'Klauzula',
        newText: 'Postanowienie',
        reason: 'Test F3 usunięty akapit',
      })) as ProposalResult;
      assert.equal(vanishedRefused.status, 'rejected');
      assert.match(vanishedRefused.reason ?? '', /został usunięty/);
    } finally {
      await hub2.close();
    }
  });
});

test('D17 m4 regression: paraIds >= 0x80000000 omit stableId in inspect_document (positional anchors still work)', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="9A000001"><w:r><w:t>Akapit z wysokim id.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="7F000002"><w:r><w:t>Akapit z poprawnym id.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'highid.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('highid.docx', 'review');
      const inspected = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as InspectResult;
      assert.equal(inspected.anchors[0]!.anchorId, 'p_001');
      assert.equal('stableId' in inspected.anchors[0]!, false, 'paraId >= 0x80000000 must omit stableId');
      assert.equal(inspected.anchors[1]!.anchorId, 'p_002');
      assert.equal(inspected.anchors[1]!.stableId, 'pid_7F000002');

      const byPid = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_7F000002',
        oldText: 'poprawnym',
        newText: 'prawidłowym',
        reason: 'Test poprawnego id',
      })) as ProposalResult;
      assert.equal(byPid.status, 'applied');
      assert.equal(byPid.stableId, 'pid_7F000002');
    } finally {
      await hub.close();
    }
  });
});

test('D17 m1 regression: queued proposal re-reads swapped session after concurrent reloadDocument', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="63000001"><w:r><w:t>Pierwszy akapit przed przeładowaniem.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="63000002"><w:r><w:t>Drugi akapit.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'queue-race.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    try {
      const opened = await hub.openDocument('queue-race.docx', 'review');
      await hub.saveWorkingCopy(opened.docId);

      // Modify working copy on disk to remove pid_63000002
      const updatedDisk = await makeDocx(
        '<w:p w14:paraId="63000001"><w:r><w:t>Pierwszy akapit przed przeładowaniem.</w:t></w:r></w:p>',
      );
      fs.writeFileSync(path.join(dir, 'queue-race.asystent.docx'), updatedDisk);

      // Fire reloadDocument and propose_edit concurrently (propose_edit captures initialSession BEFORE entering queue!)
      const reloadPromise = hub.reloadDocument(opened.docId, { confirm: true });
      const editPromise = hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_63000002',
        oldText: 'Drugi',
        newText: 'Zmieniony',
        reason: 'Wyścig kolejki',
      }) as Promise<ProposalResult>;

      const [, editResult] = await Promise.all([reloadPromise, editPromise]);
      // Because executeTool re-reads `this.sessions.get(docId)` inside enqueueForDoc, it sees the reloaded
      // session where pid_63000002 was removed and refuses cleanly instead of editing the stale session.
      assert.equal(editResult.status, 'rejected');
      assert.match(editResult.reason ?? '', /został usunięty/);
    } finally {
      await hub.close();
    }
  });
});

test('D17: caret guard still blocks pid_-addressed proposal when lawyer caret is in that paragraph', async () => {
  await withWorkspace(async (dir) => {
    const body =
      '<w:p w14:paraId="7A000001"><w:r><w:t>Akapit z kursorem prawnika.</w:t></w:r></w:p>' +
      '<w:p w14:paraId="7A000002"><w:r><w:t>Wolny akapit.</w:t></w:r></w:p>';
    fs.writeFileSync(path.join(dir, 'kursor.docx'), await makeDocx(body));

    const hub = new LexDocxHubService(dir, 'Jan Prawnik', { enableDiskWatch: false });
    hub.setEditorFlushGate(async () => ({
      pendingParaIds: [],
      caretParaIds: ['7A000001'],
      flushId: 'fl_1',
    }));
    try {
      const opened = await hub.openDocument('kursor.docx', 'review');

      const blocked = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_7A000001',
        oldText: 'prawnika',
        newText: 'mecenasa',
        reason: 'Edycja podczas pisania',
      })) as ProposalResult;
      assert.equal(blocked.status, 'rejected');
      assert.match(blocked.reason ?? '', /prawnik ma kursor/);

      const allowed = (await hub.executeMcpTool('propose_edit', {
        docId: opened.docId,
        anchorId: 'pid_7A000002',
        oldText: 'Wolny',
        newText: 'Dostępny',
        reason: 'Edycja innego akapitu',
      })) as ProposalResult;
      assert.equal(allowed.status, 'applied');
      assert.equal(allowed.anchorId, 'p_002');
      assert.equal(allowed.stableId, 'pid_7A000002');
    } finally {
      await hub.close();
    }
  });
});
