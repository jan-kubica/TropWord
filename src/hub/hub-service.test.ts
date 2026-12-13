import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { spawnSync } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { polishCount } from '../core/polish';
import { assertWellFormedDocxXml } from './docx-validation';
import { LexDocxHubService } from './hub-service';
import { humanizeLawyerMessage } from './lawyer-place';
import { convertToPdf } from '../../tests/acceptance/soffice';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { testOnOoxml, pinnedEngine } from '../../tests/helpers/engine-pin';

// LibreOffice (LEX_SOFFICE, instalacja macOS albo `soffice` z PATH) uruchamia tests/acceptance/soffice.ts: jedna konwersja naraz.

/** R4b: what the export screen sends for the flagged changes of the assistant it shows now, in the revision it shows. */
async function confirmationFor(hub: LexDocxHubService, docId: string) {
  const inspected = await hub.executeMcpTool('inspect_document', { docId }) as {
    docRevision: number;
    trackedChanges: Array<{ changeId: string; author: string; needsVerification?: boolean; fingerprint?: string }>;
  };
  return {
    confirmFlaggedAcceptance: true,
    confirmedChangeIds: inspected.trackedChanges.filter((change) => change.author === 'Asystent' && change.needsVerification).map((change) => change.changeId).sort(),
    confirmedDocRevision: inspected.docRevision,
    confirmedFingerprints: Object.fromEntries(inspected.trackedChanges
      .filter((change) => change.author === 'Asystent' && change.needsVerification)
      .map((change) => [change.changeId, change.fingerprint ?? ''])),
  };
}

function makeTempWorkspace(): string {
  return fs.mkdtempSync(path.join(os.tmpdir(), 'lex-docx-hub-test-'));
}

test('LexDocxHubService enforces hard block on clean export until foreign changes are resolved and records decision journal in .session.json', async () => {
  const dir = makeTempWorkspace();
  try {
    const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
    await hub.ensureSampleContracts();

    const opened = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx', 'review');
    const originalShaBefore = hub.sha256File(opened.model.originalPath);

    // 1. Clean export MUST be hard-blocked while opposing counsel ("mec. Anna Nowak") has an open Track Change
    await assert.rejects(
      () => hub.exportForClient(opened.docId, 'clean', 'r.pr. Jan Kowalski'),
      /Eksport czysty \(\.final\.docx\) jest zablokowany/
    );

    // 2. Redline export (.klient.docx) is allowed and passes universal ZIP leak scan
    const redline = await hub.exportForClient(opened.docId, 'redline', 'r.pr. Jan Kowalski');
    assert.equal(redline.assistantLeakCount, 0);
    assert.equal(redline.leakAudit.passed, true);
    assert.equal(redline.originalIntact, true);
    assert.equal(redline.originalSha256, originalShaBefore);

    // 3. Bulk-accept opposing counsel changes -> logs LawyerDecisionRecord into .asystent.session.json
    const bulk = await hub.acceptAllChanges(
      opened.docId,
      'mec. Anna Nowak (Strona przeciwna)'
    );
    assert.equal(bulk.acceptedCount, 1);
    assert.ok(bulk.decision);
    assert.equal(bulk.decision.action, 'accept_all_by_author');
    assert.equal(bulk.decision.decidedBy, 'r.pr. Jan Kowalski');
    assert.equal(bulk.decision.targetAuthor, 'mec. Anna Nowak (Strona przeciwna)');
    assert.equal(bulk.decision.count, 1);
    assert.equal(bulk.decision.changeIds.length, 1);

    // Verify persisted .asystent.session.json contains decisions array
    const sessionRaw = JSON.parse(fs.readFileSync(opened.model.sessionPath, 'utf8')) as {
      decisions: Array<{ action: string; targetAuthor: string; count: number; decidedBy: string }>;
    };
    assert.equal(sessionRaw.decisions.length, 1);
    assert.equal(sessionRaw.decisions[0].action, 'accept_all_by_author');
    assert.equal(sessionRaw.decisions[0].decidedBy, 'r.pr. Jan Kowalski');

    // 4. Clean export (.final.docx) now succeeds!
    // R4 DEC-04: the clean export takes changes flagged for checking only with the explicit confirmation.
    const clean = await hub.exportForClient(opened.docId, 'clean', 'r.pr. Jan Kowalski', await confirmationFor(hub, opened.docId));
    assert.equal(clean.outputFileName, 'Umowa_wspolpracy_IT_2026.final.docx');
    assert.equal(clean.assistantLeakCount, 0);
    assert.equal(clean.leakAudit.passed, true);
    assert.equal(clean.originalIntact, true);

    // 5. Verify atomic checkpoint left zero stray .tmp.* files and preserved read-only original
    const allFiles = fs.readdirSync(dir);
    assert.equal(allFiles.some((f) => f.includes('.tmp.')), false);
    assert.equal(hub.sha256File(opened.model.originalPath), originalShaBefore);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('LexDocxHubService atomic checkpoint verifies written OOXML and opens public BIP auto-numbered fixture', async () => {
  const dir = makeTempWorkspace();
  try {
    const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
    await hub.ensureSampleContracts();

    const opened = await hub.openDocument('Wzor_BIP_Zamowienie_Publiczne_2026.docx', 'review');
    assert.equal(opened.audit.crossRefSummary.uncheckedAutoNumberedCount, 3);
    assert.match(
      opened.audit.crossRefSummary.summarySentence,
      /liczba wystąpień pominiętych z powodu numeracji automatycznej Worda: 3\./
    );

    const saved = await hub.saveWorkingCopy(opened.docId);
    assert.equal(saved.verified, true);
    assert.ok(fs.existsSync(saved.workingPath));
    assert.ok(fs.existsSync(saved.sessionPath));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('F2 MCP proposals reject a supplied author and use Asystent when omitted', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy', pinnedEngine());
  await hub.ensureSampleContracts();
  const { docId, snapshot } = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx');
  const anchor = snapshot.anchors.find((a) => a.visibleText.length > 10)!;
  const args = { docId, anchorId: anchor.anchorId, reason: 'Próba testowa' };
  const proposals = [
    ['propose_edit', { oldText: anchor.visibleText, newText: 'Treść testowa' }],
    ['propose_insert_paragraph', { afterAnchorId: anchor.anchorId, text: 'Klauzula testowa' }],
    ['propose_comment', { quote: anchor.visibleText, body: 'Komentarz testowy' }],
  ] as const;
  for (const [tool, input] of proposals) {
    for (const author of ['Mecenas Testowy', 'mec. Anna Nowak (Strona przeciwna)']) {
      assert.deepEqual(await hub.executeMcpTool(tool, { ...args, ...input, author }), {
        status: 'rejected',
        reason: 'nie zastosowano: narzędzie MCP otrzymało pole author.',
      });
    }
  }
  assert.equal((await hub.executeMcpTool('propose_comment', {
    ...args, ...proposals[2][1],
  }) as { status: string }).status, 'applied');
  assert.equal(hub.getDocument(docId)?.comments.at(-1)?.author, 'Asystent');
});

test('F3 export name cannot exempt foreign revisions from the clean export block', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy', pinnedEngine());
  await hub.ensureSampleContracts();
  const { docId, snapshot } = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx');
  const foreign = 'mec. Anna Nowak (Strona przeciwna)';
  assert.equal(snapshot.trackedChanges.filter((change) => change.author === foreign).length, 1);
  await assert.rejects(() => hub.exportForClient(docId, 'clean', foreign), {
    message: 'Nie można zapisać wersji dla klienta pod nazwiskiem innego autora tego dokumentu. Wpisz własne nazwisko.',
  });
  assert.equal(hub.getDecisionLog(docId).length, 0);
  assert.equal(fs.existsSync(path.join(dir, 'Umowa_wspolpracy_IT_2026.final.docx')), false);
});

test('F3b export rejects every mode outside the two exact values', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  await hub.ensureSampleContracts();
  const { docId } = await hub.openDocument('Umowa_wspolpracy_IT_2026.docx');
  for (const mode of ['CLEAN', ' clean', '', undefined, null]) {
    await assert.rejects(() => hub.exportForClient(docId, mode), {
      message: 'Pole mode eksportu musi mieć wartość clean lub redline.',
    });
  }
  assert.equal(fs.readdirSync(dir).some((file) => /\.(?:final|klient)\.docx$/.test(file)), false);
});

testOnOoxml('F5 checkpoint and client export refuse malformed XML and relationship parts before writing', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  await hub.ensureSampleContracts();
  const original = 'Umowa_wspolpracy_IT_2026.docx';
  for (const [part, xml] of [
    ['word/glossary/document.xml', '<x><y></x>'],
    ['word/glossary/_rels/document.xml.rels', '<x key="one" key="two"/>'],
  ]) {
    const badFile = `Test-${path.extname(part).slice(1)}.docx`;
    const zip = await JSZip.loadAsync(fs.readFileSync(path.join(dir, original)));
    zip.file(part, xml);
    fs.writeFileSync(path.join(dir, badFile), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
    const { docId, model } = await hub.openDocument(badFile);
    const partMessage = `Część ${part} zawiera niepoprawny składniowo XML.`;
    await assert.rejects(() => hub.saveWorkingCopy(docId), {
      message: `Anulowano zapis kopii roboczej. ${partMessage}`,
    });
    await assert.rejects(() => hub.exportForClient(docId, 'redline'), { message: partMessage });
    for (const file of [model.workingPath, model.sessionPath, path.join(dir, badFile.replace('.docx', '.klient.docx'))]) {
      assert.equal(fs.existsSync(file), false);
    }
    assert.equal(fs.readdirSync(dir).some((file) => file.includes('.tmp.')), false);
  }
});

test('F6 remaps assistant metadata in custom properties, glossary and comment initials', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  await hub.ensureSampleContracts();
  const file = 'Umowa_wspolpracy_IT_2026.docx';
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(dir, file)));
  zip.file('docProps/custom.xml', '<Properties><property><value>Asystent</value></property></Properties>');
  zip.file('word/glossary/document.xml', '<w:glossaryDocument xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:ins w:id="42" w:author="Asystent"/></w:glossaryDocument>');
  const comments = await zip.file('word/comments.xml')!.async('string');
  zip.file('word/comments.xml', comments.replace('w:author="Asystent"', 'w:author="&#65;systent"').replace('w:initials="AS"', 'w:initials="Asystent"'));
  fs.writeFileSync(path.join(dir, file), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const { docId } = await hub.openDocument(file);
  const out = await hub.exportForClient(docId, 'redline', 'Autor Testowy', { assistantComments: 'include' });
  assert.equal(out.leakAudit.passed, true);
  assert.match(hub.getSessionLogs(docId).find((entry) => entry.tool === 'export_for_client')?.summary ?? '', new RegExp(
    `skan pakietu: ${polishCount(out.leakAudit.scannedFiles, 'plik', 'pliki', 'plików')}, liczba wykrytych par plik–niedozwolony ciąg: 0`
  ));
  const exported = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
  assert.match(await exported.file('docProps/custom.xml')!.async('string'), /<value>Autor Testowy<\/value>/);
  assert.match(await exported.file('word/glossary/document.xml')!.async('string'), /w:author="Autor Testowy"/);
  assert.match(await exported.file('word/comments.xml')!.async('string'), /w:author="Autor Testowy"[^>]+w:initials="AT"/);
});

test('F6 keeps encoded XML and binary Asystent that were already in the opened original', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  await hub.ensureSampleContracts();
  const file = 'Umowa_wspolpracy_IT_2026.docx';
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(dir, file)));
  zip.file('word/unknown.xml', '<x>&#65;systent</x>');
  zip.file('word/media/example.bin', Buffer.concat([Buffer.from([0xff, 0x00]), Buffer.from('Asystent')]));
  fs.writeFileSync(path.join(dir, file), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
  const { docId } = await hub.openDocument(file);
  const out = await hub.exportForClient(docId, 'redline');
  assert.equal(out.leakAudit.passed, true);
  const exported = await JSZip.loadAsync(fs.readFileSync(out.outputPath));
  assert.match(await exported.file('word/unknown.xml')!.async('string'), /&#65;systent/);
  assert.ok((await exported.file('word/media/example.bin')!.async('nodebuffer')).includes(Buffer.from('Asystent')));
});

async function writeSyntheticDocument(dir: string, fileName: string, body: string, parts: Record<string, string> = {}) {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`);
  for (const [part, xml] of Object.entries(parts)) zip.file(part, xml);
  fs.writeFileSync(path.join(dir, fileName), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
}

test('F17 client export preserves original contract text naming models and an assistant', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const clause = 'GPT-4, claude-3 i Asystent prawny';
  await writeSyntheticDocument(dir, 'Test.docx', `<w:p><w:r><w:t>${clause}</w:t></w:r></w:p>`);
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const { docId } = await hub.openDocument('Test.docx');
  const output = await hub.exportForClient(docId, 'redline');
  assert.equal(output.outputFileName, 'Test.klient.docx');
  assert.deepEqual(output.leakAudit.leaks, []);
  const zip = await JSZip.loadAsync(fs.readFileSync(output.outputPath));
  assert.ok((await zip.file('word/document.xml')!.async('string')).includes(clause));
});

test('F17 client export blocks added model metadata even with the same model in the original body', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>GPT-4</w:t></w:r><w:ins w:id="1" w:author="Asystent"><w:r><w:t>Propozycja</w:t></w:r></w:ins></w:p>');
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId } = await hub.openDocument('Test.docx');
  await hub.saveWorkingCopy(docId);
  await assert.rejects(() => hub.exportForClient(docId, 'redline', 'gpt-4'), {
    message: 'Anulowano eksport. word/document.xml — identyfikator modelu „gpt-4” w danych autora zmiany, twórcy pliku albo autora ostatniej zmiany pliku, liczba wystąpień w eksporcie: 1, liczba wystąpień w otwartym oryginale: 0.',
  });
  assert.equal(fs.existsSync(path.join(dir, 'Test.klient.docx')), false);
});

testOnOoxml('F7 MCP edit crossing a foreign deletion is rejected without changing checkpoint bytes', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>Lewo</w:t></w:r><w:del w:author="Anna Nowak" w:id="1"><w:r><w:delText>Usunięte</w:delText></w:r></w:del><w:r><w:t>Prawo</w:t></w:r></w:p>');
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId, model } = await hub.openDocument('Test.docx');
  await hub.saveWorkingCopy(docId);
  const paths = [model.originalPath, model.workingPath, model.sessionPath];
  const before = paths.map((file) => hub.sha256File(file));
  for (const oldText of ['LewoPrawo', 'woPr']) {
    assert.deepEqual(await hub.executeMcpTool('propose_edit', {
      docId, anchorId: 'p_001', oldText, newText: 'Nowe', reason: 'Próba',
    }), {
      status: 'rejected',
      reason: 'nie zastosowano: kotwica wewnątrz zmiany innego autora (Anna Nowak) — najpierw przyjmij lub odrzuć cudzą zmianę albo dodaj komentarz',
    });
    assert.deepEqual(paths.map((file) => hub.sha256File(file)), before);
  }
  for (const oldText of ['Lewo', 'Prawo']) {
    const result = await hub.executeMcpTool('propose_edit', {
      docId, anchorId: 'p_001', oldText, newText: 'Nowe', reason: 'Próba',
    });
    assert.equal((result as { status: string }).status, 'applied', oldText);
  }
});

testOnOoxml('F8 editing and exporting preserve foreign revision and comment bytes and allocate ids above package maximum', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const ins = '<w:ins w:id="1" w:author="Anna Nowak" w:date="2026-01-01T10:01:42Z"><w:r w:rsidR="11111111"><w:t>Dodane</w:t></w:r></w:ins>';
  const del = '<w:del w:author="Anna Nowak" w:id="2"><w:r w:rsidDel="22222222"><w:delText>Usunięte</w:delText></w:r></w:del>';
  const comment = '<w:comment w:author="Anna Nowak" w:id="30"><w:p w:rsidR="33333333"><w:r><w:t>Komentarz</w:t></w:r></w:p></w:comment>';
  const start = '<w:commentRangeStart w:id="30"/>';
  const end = '<w:commentRangeEnd w:id="30"/><w:r><w:commentReference w:id="30"/></w:r>';
  const body = `<w:p w:rsidR="44444444">${start}<w:r><w:t>Test</w:t></w:r>${end}${ins}${del}</w:p>`;
  await writeSyntheticDocument(dir, 'Test.docx', body, {
    'word/comments.xml': `<w:comments ${ns}>${comment}</w:comments>`,
    'word/settings.xml': `<w:settings ${ns}><w:rsids><w:rsid w:val="55555555"/></w:rsids></w:settings>`,
    'word/glossary/document.xml': `<w:glossaryDocument ${ns} w:rsidR="66666666"><w:ins w:id="80" w:author="Asystent" w:rsidR="77777777"/></w:glossaryDocument>`,
  });
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId, model } = await hub.openDocument('Test.docx');
  const args = { docId, anchorId: 'p_001' };
  const edit = await hub.executeMcpTool('propose_edit', {
    ...args, oldText: 'Test', newText: 'Nowe', reason: 'Próba',
  });
  assert.equal((edit as { status: string }).status, 'applied');
  const addComment = await hub.executeMcpTool('propose_comment', {
    ...args, quote: 'Nowe', body: 'Drugi komentarz',
  });
  assert.equal((addComment as { status: string }).status, 'applied');
  const out = await hub.exportForClient(docId, 'redline', 'Autor Testowy', { assistantComments: 'include' });
  for (const file of [model.workingPath, out.outputPath]) {
    const zip = await JSZip.loadAsync(fs.readFileSync(file));
    const document = await zip.file('word/document.xml')!.async('string');
    const comments = await zip.file('word/comments.xml')!.async('string');
    for (const fragment of [ins, del, start, end]) assert.ok(document.includes(fragment), fragment);
    assert.ok(comments.includes(comment), comment);
    const newIds = [...document.matchAll(/<w:(?:ins|del) w:id="(\d+)" w:author="(?:Asystent|Autor Testowy)"/g), ...comments.matchAll(/<w:comment w:id="(\d+)" w:author="(?:Asystent|Autor Testowy)"/g)];
    assert.equal(newIds.length, 3);
    assert.equal(new Set(newIds.map((m) => m[1])).size, 3);
    assert.ok(newIds.every((m) => Number(m[1]) > 80));
    if (file === out.outputPath) {
      assert.doesNotMatch(document.replace(ins, '').replace(del, ''), /w:rsid/);
      assert.doesNotMatch(comments.replace(comment, ''), /w:rsid/);
      for (const part of ['word/settings.xml', 'word/glossary/document.xml']) {
        assert.doesNotMatch(await zip.file(part)!.async('string'), /w:rsid/);
      }
    }
  }
});

test('F10 resumes legacy verification statuses and rewrites canonical checks in metadata and log', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>Przed </w:t></w:r><w:ins w:id="7" w:author="Asystent"><w:r><w:t>art. 471 k.c.</w:t></w:r></w:ins></w:p>');
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId, model } = await hub.openDocument('Test.docx');
  await hub.saveWorkingCopy(docId);
  const sidecar = JSON.parse(fs.readFileSync(model.sessionPath, 'utf8'));
  const words = '  Weryfikator potwierdził cytat.\n';
  const legacy = { citation: { kind: 'act', text: 'art. 471 k.c.' }, checks: [{ check: 'quotation', status: 'checked-found' }], words };
  sidecar.changeReasons.chg_7 = {
    reason: 'Próba migracji', legalBasis: [], needsVerification: true, detectedCitations: [],
    verifications: [legacy],
  };
  sidecar.log = [{
    id: 'legacy', timestamp: '2026-01-01T10:00:00Z', tool: 'propose_edit', status: 'applied', summary: 'Próba',
    verifications: [{ ...legacy, checks: [{ check: 'quotation', status: 'not-found' }] }],
  }];
  fs.writeFileSync(model.sessionPath, JSON.stringify(sidecar));
  const resumed = new LexDocxHubService(dir, undefined, pinnedEngine());
  const opened = await resumed.openDocument('Test.docx');
  const [change] = opened.snapshot.trackedChanges;
  assert.equal(change.verifications[0].checks[0].status, 'checked_found');
  assert.equal(change.verifications[0].words, words);
  assert.equal(change.needsVerification, false);
  await resumed.saveWorkingCopy(docId);
  const written = fs.readFileSync(model.sessionPath, 'utf8');
  assert.doesNotMatch(written, /"(?:checked-found|not-found)"/);
  assert.equal(JSON.parse(written).log[0].verifications[0].checks[0].status, 'not_found');
});

test('F10 MCP input canonicalizes aliases and displays empty checks followed by original words', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>Przed</w:t></w:r></w:p>');
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId } = await hub.openDocument('Test.docx');
  const words = '  Własne słowa weryfikatora.\n';
  const result = await hub.executeMcpTool('propose_edit', {
    docId, anchorId: 'p_001', oldText: 'Przed', newText: 'art. 471 k.c. i art. 472 k.c.', reason: 'Próba',
    verifications: [
      { citation: { kind: 'act', text: 'art. 471 k.c.' }, checks: [{ check: 'quotation', status: 'checked-found' }], words },
      { citation: { kind: 'act', text: 'art. 472 k.c.' }, checks: [], words },
    ],
  }) as { status: string; needsVerification: boolean; verifications: Array<{ checks: Array<{ status: string }>; words: string }>; verificationDisplay: string[] };
  assert.equal(result.status, 'applied');
  assert.equal(result.needsVerification, true);
  assert.equal(result.verifications[0].checks[0].status, 'checked_found');
  assert.equal(result.verifications[1].words, words);
  assert.deepEqual(result.verificationDisplay, [words, `do sprawdzenia: nic nie sprawdzono\n${words}`]);
});

test('F11 refuses to resume a truncated working DOCX or session JSON and preserves both SHA-256 digests', async (t) => {
  for (const badSuffix of ['.asystent.docx', '.asystent.session.json']) {
    await t.test(badSuffix, async (sub) => {
      const dir = makeTempWorkspace();
      sub.after(() => fs.rmSync(dir, { recursive: true, force: true }));
      await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>Przed</w:t></w:r></w:p>');
      const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
      const { docId, model } = await hub.openDocument('Test.docx');
      await hub.saveWorkingCopy(docId);
      const paths = [model.workingPath, model.sessionPath];
      const corrupted = paths.find((file) => file.endsWith(badSuffix))!;
      const complete = fs.readFileSync(corrupted);
      fs.writeFileSync(corrupted, complete.subarray(0, 12));
      const digests = paths.map((file) => hub.sha256File(file));
      const result = await new LexDocxHubService(dir, undefined, pinnedEngine()).openDocument('Test.docx').then(
        () => ({ error: undefined }),
        (error: Error) => ({ error: error.message })
      );
      assert.deepEqual(paths.map((file) => hub.sha256File(file)), digests);
      const message = `Pliku „Test${badSuffix}” nie udało się odczytać i nie został nadpisany.`;
      assert.deepEqual(result, { error: message });
      if (corrupted === model.sessionPath) {
        await assert.rejects(() => hub.saveWorkingCopy(docId), { message });
        assert.deepEqual(paths.map((file) => hub.sha256File(file)), digests);
      }
    });
  }
});

test('F11 opening or uploading a non-ZIP DOCX returns the same localized error without overwriting bytes', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const target = path.join(dir, 'Bledny.docx');
  fs.writeFileSync(target, 'pierwotne dane');
  const digest = hub.sha256File(target);
  const message = 'Pliku „Bledny.docx” nie udało się odczytać i nie został nadpisany.';
  await assert.rejects(() => hub.openDocument('Bledny.docx'), { message });
  await assert.rejects(async () => hub.saveUploadedDocx('Bledny.docx', Buffer.from('nowe dane')), { message });
  assert.equal(hub.sha256File(target), digest);
});

testOnOoxml('F18 lists foreign story revisions and resolves them singly and by author across checkpoints', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const keepRun = '<w:r><w:rPr><w:b/></w:rPr><w:t>Zachowaj wstawienie</w:t></w:r>';
  const removedRun = '<w:r><w:t>Odrzuć wstawienie</w:t></w:r>';
  const restoredRun = '<w:r><w:rPr><w:i/></w:rPr><w:delText xml:space="preserve"> Przywróć usunięcie </w:delText></w:r>';
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>Treść umowy</w:t></w:r></w:p>', {
    'word/header1.xml': `<w:hdr ${ns}><w:p><w:ins w:id="1" w:author="Anna Nowak">${keepRun}</w:ins></w:p></w:hdr>`,
    'word/footer1.xml': `<w:ftr ${ns}><w:p><w:ins w:id="1" w:author="Anna Nowak">${keepRun}</w:ins></w:p></w:ftr>`,
    'word/footnotes.xml': `<w:footnotes ${ns}><w:footnote w:id="3"><w:p><w:ins w:id="1" w:author="Ewa Lis">${removedRun}</w:ins></w:p></w:footnote><w:footnote w:id="4"><w:p><w:del w:id="2" w:author="Ewa Lis">${restoredRun}</w:del></w:p></w:footnote></w:footnotes>`,
    'word/endnotes.xml': `<w:endnotes ${ns}><w:endnote w:id="7"><w:p><w:del w:id="1" w:author="Anna Nowak"><w:r><w:delText>Usuń ten tekst</w:delText></w:r></w:del></w:p></w:endnote></w:endnotes>`,
  });
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const { docId, snapshot, model } = await hub.openDocument('Test.docx');
  const changes = new Map(snapshot.trackedChanges.map((change) => [change.locationLabel, change]));
  assert.deepEqual([...changes.keys()].sort(), ['Nagłówek 1', 'Przypis 3', 'Przypis 4', 'Przypis końcowy 7', 'Stopka 1']);
  assert.equal(new Set([...changes.values()].map(({ changeId }) => changeId)).size, 5);
  assert.equal(changes.get('Stopka 1')?.newText, 'Zachowaj wstawienie');
  assert.equal(changes.get('Przypis 4')?.oldText, ' Przywróć usunięcie ');
  await assert.rejects(() => hub.exportForClient(docId, 'clean', 'Autor Testowy'), {
    message: 'Eksport czysty (.final.docx) jest zablokowany: pozostały otwarte zmiany innych autorów (liczba zmian: 5, autorzy: Anna Nowak, Ewa Lis). Miejsca poza treścią główną: Nagłówek 1, Przypis 3, Przypis 4, Przypis końcowy 7, Stopka 1. Przyjmij lub odrzuć każdą z tych zmian przed wygenerowaniem wersji czystej.',
  });
  assert.equal(fs.existsSync(path.join(dir, 'Test.final.docx')), false);

  const id = (location: string) => changes.get(location)!.changeId;
  assert.deepEqual((await hub.resolveChange(docId, id('Stopka 1'), 'accept')).decision?.changeIds, [id('Stopka 1')]);
  assert.deepEqual((await hub.resolveChange(docId, id('Przypis 3'), 'reject')).decision?.changeIds, [id('Przypis 3')]);

  const reopened = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const remaining = await reopened.openDocument('Test.docx');
  assert.deepEqual(remaining.snapshot.trackedChanges.map(({ changeId }) => changeId).sort(),
    [id('Nagłówek 1'), id('Przypis 4'), id('Przypis końcowy 7')].sort());
  const accepted = await reopened.acceptAllChanges(docId, 'Anna Nowak');
  assert.equal(accepted.acceptedCount, 2);
  assert.deepEqual(accepted.decision?.changeIds.slice().sort(), [id('Nagłówek 1'), id('Przypis końcowy 7')].sort());
  const rejected = await reopened.rejectAllChanges(docId, 'Ewa Lis');
  assert.equal(rejected.rejectedCount, 1);
  assert.deepEqual(rejected.decision?.changeIds, [id('Przypis 4')]);
  assert.deepEqual(rejected.snapshot.trackedChanges, []);

  const journal = reopened.getDecisionLog(docId);
  assert.deepEqual(journal.map(({ action }) => action), ['accept', 'reject', 'accept_all_by_author', 'reject_all_by_author']);
  assert.deepEqual(JSON.parse(fs.readFileSync(model.sessionPath, 'utf8')).decisions, journal);

  const output = await reopened.exportForClient(docId, 'clean');
  const zip = await JSZip.loadAsync(fs.readFileSync(output.outputPath));
  for (const part of ['word/header1.xml', 'word/footer1.xml']) {
    assert.ok((await zip.file(part)!.async('string')).includes(`<w:p>${keepRun}</w:p>`));
  }
  const footnotes = await zip.file('word/footnotes.xml')!.async('string');
  assert.doesNotMatch(footnotes, /Odrzuć wstawienie|w:delText|<w:(?:ins|del)\b/);
  assert.ok(footnotes.includes(restoredRun.replaceAll('w:delText', 'w:t')));
  assert.doesNotMatch(await zip.file('word/endnotes.xml')!.async('string'), /Usuń ten tekst|<w:del\b/);
});

testOnOoxml('F18 resolves paired moves as one decision and names unsupported move locations', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const deletedRun = '<w:r><w:delText>Przeniesiono</w:delText></w:r>';
  const insertedRun = '<w:r><w:t>Przeniesiono</w:t></w:r>';
  const source = `<w:moveFromRangeStart w:id="10" w:name="move1" w:author="Anna Nowak"/><w:moveFrom w:id="11" w:author="Anna Nowak">${deletedRun}</w:moveFrom><w:moveFromRangeEnd w:id="10"/>`;
  const destination = `<w:moveToRangeStart w:id="12" w:name="move1" w:author="Anna Nowak"/><w:moveTo w:id="13" w:author="Anna Nowak">${insertedRun}</w:moveTo><w:moveToRangeEnd w:id="12"/>`;
  const body = '<w:p><w:r><w:t>Treść umowy</w:t></w:r></w:p>';
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  for (const action of ['accept', 'reject'] as const) {
    await writeSyntheticDocument(dir, `${action}.docx`, body, {
      'word/footer2.xml': `<w:ftr ${ns}><w:p>${source}</w:p><w:p>${destination}</w:p></w:ftr>`,
    });
    const { docId, snapshot } = await hub.openDocument(`${action}.docx`);
    assert.equal(snapshot.trackedChanges.length, 1);
    const [move] = snapshot.trackedChanges;
    assert.deepEqual([move.locationLabel, move.oldText, move.newText], ['Stopka 2', 'Przeniesiono', 'Przeniesiono']);
    const resolved = await hub.resolveChange(docId, move.changeId, action);
    assert.deepEqual(resolved.decision?.changeIds, [move.changeId]);
    assert.deepEqual(resolved.snapshot.trackedChanges, []);
    const output = await hub.exportForClient(docId, 'clean');
    const zip = await JSZip.loadAsync(fs.readFileSync(output.outputPath));
    const paragraphs = action === 'accept' ? `<w:p></w:p><w:p>${insertedRun}</w:p>` : `<w:p>${insertedRun}</w:p><w:p></w:p>`;
    assert.equal(await zip.file('word/footer2.xml')!.async('string'), `<w:ftr ${ns}>${paragraphs}</w:ftr>`);
  }

  await writeSyntheticDocument(dir, 'Bez_pary.docx', body, {
    'word/footer2.xml': `<w:ftr ${ns}><w:p>${source}</w:p></w:ftr>`,
  });
  const { docId, snapshot } = await hub.openDocument('Bez_pary.docx');
  assert.equal(snapshot.trackedChanges.length, 1);
  const [unpaired] = snapshot.trackedChanges;
  assert.equal(unpaired.resolutionMessage, 'TropWord nie może rozstrzygnąć tej zmiany.');
  const result = await hub.resolveChange(docId, unpaired.changeId, 'accept');
  assert.deepEqual(result.result, { status: 'rejected', reason: unpaired.resolutionMessage });
  assert.deepEqual(hub.getDecisionLog(docId), []);
  await assert.rejects(() => hub.exportForClient(docId, 'clean'), {
    message: 'Eksport czysty (.final.docx) jest zablokowany: pozostały otwarte zmiany innych autorów (liczba zmian: 1, autorzy: Anna Nowak). Miejsce poza treścią główną: Stopka 2. Liczba zmian, których TropWord nie może rozstrzygnąć: 1. Miejsce: Stopka 2.',
  });
});

testOnOoxml('F8/F13 a checkpoint after bulk rejection keeps later edits on their original paragraph anchors', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const discarded = '<w:p><w:ins w:id="1" w:author="Anna Nowak"><w:r><w:t>Odrzucony akapit</w:t></w:r></w:ins></w:p>';
  const protectedParagraph = '<w:p w:rsidR="11111111"><w:r><w:t>Pozostaje </w:t></w:r><w:ins w:id="2" w:author="Inny autor"><w:r><w:t>cudza zmiana</w:t></w:r></w:ins></w:p>';
  const editable = '<w:p><w:r><w:t>Ostatni akapit</w:t></w:r></w:p>';
  await writeSyntheticDocument(dir, 'Test.docx', discarded + protectedParagraph + editable);
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId, model } = await hub.openDocument('Test.docx');
  const rejected = await hub.rejectAllChanges(docId, 'Anna Nowak');
  assert.equal(rejected.rejectedCount, 1);
  const edited = await hub.executeMcpTool('propose_edit', {
    docId, anchorId: 'p_003', oldText: 'Ostatni akapit', newText: 'Ostatni po edycji', reason: 'Próba',
  }) as { status: string };
  assert.equal(edited.status, 'applied');
  const xml = await (await JSZip.loadAsync(fs.readFileSync(model.workingPath))).file('word/document.xml')!.async('string');
  assert.ok(xml.includes(protectedParagraph), 'The following foreign paragraph lost its original XML');
  assert.ok(xml.includes('Ostatni po edycji'));
  assert.ok(!xml.includes('Odrzucony akapit'));
  const reopened = await new LexDocxHubService(dir, undefined, pinnedEngine()).openDocument('Test.docx');
  assert.deepEqual(reopened.snapshot.anchors.map((anchor) => anchor.visibleText), ['Pozostaje cudza zmiana', 'Ostatni po edycji']);
});

const f19WordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const f19Namespace = `xmlns:w="${f19WordNamespace}"`;
const f19Author = 'Anna Nowak';
const f19Character = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const f19TextRun = (text: string, tag = 't') => `<w:r><w:${tag}>${text}</w:${tag}></w:r>`;
const f19Instruction = (tag = 'instrText') => `<w:r><w:${tag} xml:space="preserve"> PAGE </w:${tag}></w:r>`;

function f19FieldParagraphs(kind: 'ins' | 'del', offset: number, scope = '', includeBothSplits = true) {
  const change = (id: number, content: string, attributes = '') =>
    `<w:${kind} w:id="${offset + id}" w:author="${f19Author}"${attributes}>${content}</w:${kind}>`;
  const begin = f19Character('begin');
  const end = f19Character('end');
  const middle = f19Instruction(kind === 'del' ? 'delInstrText' : 'instrText') +
    f19Character('separate') + f19TextRun('7', kind === 'del' ? 'delText' : 't');
  const outsideMiddle = f19Instruction() + f19Character('separate') + f19TextRun('8');
  return `<w:p>${change(1, f19TextRun('Zapis próbny', kind === 'del' ? 'delText' : 't'))}</w:p>` +
    `<w:p>${change(2, (scope ? begin.replace('<w:r>', '<w:r field:rsidR="00000001">') : begin) + middle + end, scope)}</w:p>` +
    `<w:p>${change(3, begin)}${outsideMiddle}${end}</w:p>` +
    (includeBothSplits ? `<w:p>${begin}${outsideMiddle}${change(4, end)}</w:p>` : '');
}

async function f19AssertClean(hub: LexDocxHubService, docId: string, expected: Record<string, number>, kept: boolean) {
  const output = await hub.exportForClient(docId, 'clean');
  const zip = await JSZip.loadAsync(fs.readFileSync(output.outputPath));
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !/\.(?:xml|rels)$/.test(entry.name)) continue;
    const xml = await entry.async('string');
    const validation = spawnSync('xmllint', ['--nonet', '--noout', '-'], { input: xml });
    assert.equal(validation.status, 0, `${entry.name}: ${validation.stderr}`);
    assert.doesNotMatch(xml, /<w:(?:ins|del|delInstrText|delText)\b/, entry.name);
    if (!(entry.name in expected)) continue;
    const fields = [...xml.matchAll(/w:fldCharType="([^"]+)"/g)].map((match) => match[1]);
    assert.deepEqual(fields, Array.from({ length: expected[entry.name] }, () => ['begin', 'separate', 'end']).flat(), entry.name);
    assert.equal([...xml.matchAll(/<w:instrText xml:space="preserve"> PAGE <\/w:instrText>/g)].length, expected[entry.name], entry.name);
    assert.equal(xml.includes('<w:t>7</w:t>'), kept, entry.name);
    assert.match(xml, /<w:t[^>]*>8<\/w:t>/, entry.name);
    assert.equal(xml.includes('Zapis próbny'), kept, entry.name);
  }
}

testOnOoxml('F19 accepts all three footer revisions including a complete PAGE field', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p/>', {
    'word/footer1.xml': `<w:ftr ${f19Namespace}>${f19FieldParagraphs('ins', 0, ` ${f19Namespace} xmlns:field="${f19WordNamespace}"`, false)}</w:ftr>`,
  });
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const { docId, snapshot } = await hub.openDocument('Test.docx');
  assert.deepEqual(snapshot.trackedChanges.map(({ locationLabel }) => locationLabel), ['Stopka 1', 'Stopka 1', 'Stopka 1']);
  const result = await hub.acceptAllChanges(docId, f19Author);
  assert.equal(result.acceptedCount, snapshot.trackedChanges.length);
  assert.deepEqual(result.snapshot.trackedChanges, []);
  assert.equal(result.listedCount, 3);
  assert.deepEqual(result.unresolved, []);
  assert.equal(result.decisionMessage, 'Liczba przyjętych zmian: 3 z 3.');
  // R4c: the footer binds WordprocessingML a second time, to the prefix `field`; the export refuses such a package
  // (the same content with the usual prefix is exported by the next test).
  await assert.rejects(
    () => f19AssertClean(hub, docId, { 'word/footer1.xml': 2 }, true),
    /word\/footer1\.xml przestrzeń nazw „http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main” jest przypisana do prefiksu „field” zamiast „w”/,
  );
});

testOnOoxml('F19 resolves inserted and deleted PAGE fields in body, footer and footnotes', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  for (const kind of ['ins', 'del'] as const) {
    for (const action of ['accept', 'reject'] as const) {
      for (const mode of ['single', 'bulk'] as const) {
        await t.test(`${kind} ${action} ${mode}`, async () => {
          const fileName = `${kind}-${action}-${mode}.docx`;
          await writeSyntheticDocument(dir, fileName, f19FieldParagraphs(kind, 10), {
            'word/footer1.xml': `<w:ftr ${f19Namespace}>${f19FieldParagraphs(kind, 20)}</w:ftr>`,
            'word/footnotes.xml': `<w:footnotes ${f19Namespace}><w:footnote w:id="2">${f19FieldParagraphs(kind, 30)}</w:footnote></w:footnotes>`,
          });
          const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
          const { docId, snapshot } = await hub.openDocument(fileName);
          assert.equal(snapshot.trackedChanges.length, 12);
          if (mode === 'single') {
            for (const { changeId } of snapshot.trackedChanges) {
              const result = await hub.resolveChange(docId, changeId, action);
              assert.equal(result.result.status, 'applied', changeId);
              assert.deepEqual(result.decision?.changeIds, [changeId]);
              assert.equal(result.decisionMessage, action === 'accept'
                ? 'Przyjęto zmianę i zapisano decyzję w .session.json.'
                : 'Odrzucono zmianę i zapisano decyzję w .session.json.');
            }
          } else {
            const result = action === 'accept' ? await hub.acceptAllChanges(docId, f19Author) : await hub.rejectAllChanges(docId, f19Author);
            assert.equal('acceptedCount' in result ? result.acceptedCount : result.rejectedCount, snapshot.trackedChanges.length);
            assert.deepEqual(result.snapshot.trackedChanges, []);
            assert.equal(result.listedCount, 12);
            assert.deepEqual(result.unresolved, []);
            assert.equal(result.decisionMessage, action === 'accept'
              ? 'Liczba przyjętych zmian: 12 z 12.' : 'Liczba odrzuconych zmian: 12 z 12.');
          }
          const kept = kind === 'ins' ? action === 'accept' : action === 'reject';
          const fieldCount = kept ? 3 : 0;
          const reopened = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
          assert.deepEqual((await reopened.openDocument(fileName)).snapshot.trackedChanges, []);
          await f19AssertClean(reopened, docId, {
            'word/document.xml': fieldCount,
            'word/footer1.xml': fieldCount,
            'word/footnotes.xml': fieldCount,
          }, kept);
        });
      }
    }
  }
});

testOnOoxml('F19 reports an unresolved split field without touching a different author’s revision', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const end = `<w:ins w:id="3" w:author="Ewa Lis">${f19Character('end')}</w:ins>`;
  const field = `<w:p><w:ins w:id="2" w:author="${f19Author}">${f19Character('begin')}</w:ins>` +
    f19Instruction() + f19Character('separate') + f19TextRun('8') + end + '</w:p>';
  const footer = `<w:ftr ${f19Namespace}><w:p><w:ins w:id="1" w:author="${f19Author}">${f19TextRun('Zapis próbny')}</w:ins></w:p>${field}</w:ftr>`;
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p/>', { 'word/footer1.xml': footer });
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const { docId, snapshot, model } = await hub.openDocument('Test.docx');
  const [plain, begin, otherAuthor] = snapshot.trackedChanges;
  const single = await hub.resolveChange(docId, begin.changeId, 'reject');
  assert.equal(single.result.status, 'rejected');
  assert.equal(single.decisionMessage, 'TropWord nie może rozstrzygnąć tej zmiany. Miejsce zmiany Stopka 1.');
  assert.deepEqual(single.snapshot.trackedChanges, snapshot.trackedChanges);
  assert.deepEqual(hub.getDecisionLog(docId), []);

  const result = await hub.rejectAllChanges(docId, f19Author);
  assert.equal(result.rejectedCount, 1);
  assert.equal(result.listedCount, 2);
  assert.deepEqual(result.decision?.changeIds, [plain.changeId]);
  assert.deepEqual(result.unresolved, [{ changeId: begin.changeId, locationLabel: 'Stopka 1' }]);
  assert.equal(result.decisionMessage, 'Liczba odrzuconych zmian: 1 z 2. Liczba nierozstrzygniętych zmian: 1. Miejsce: Stopka 1.');
  assert.deepEqual(result.snapshot.trackedChanges, [begin, otherAuthor]);
  const zip = await JSZip.loadAsync(fs.readFileSync(model.workingPath));
  assert.ok((await zip.file('word/footer1.xml')!.async('string')).includes(field));
  await assert.rejects(() => hub.exportForClient(docId, 'clean'), /liczba zmian: 2.*Stopka 1/);

  const retry = await hub.rejectAllChanges(docId, f19Author);
  assert.equal(retry.rejectedCount, 0);
  assert.equal(retry.decision, undefined);
  assert.equal(retry.decisionMessage, 'Liczba odrzuconych zmian: 0 z 1. Liczba nierozstrzygniętych zmian: 1. Miejsce: Stopka 1.');
  const keep = await hub.acceptAllChanges(docId, f19Author);
  assert.equal(keep.acceptedCount, 1);
  assert.deepEqual(keep.snapshot.trackedChanges, [otherAuthor]);
  assert.equal((await hub.resolveChange(docId, otherAuthor.changeId, 'reject')).result.status, 'applied');
  await f19AssertClean(hub, docId, { 'word/footer1.xml': 0 }, false);
});

test('F19 preserves field controls when editing adjacent body text after acceptance', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const field = f19Character('begin') + f19Instruction() + f19Character('separate') + f19TextRun('7') + f19Character('end');
  const body = `<w:p><w:ins w:id="1" w:author="${f19Author}">${field}</w:ins>${f19TextRun(' Zapis obok')}</w:p>`;
  await writeSyntheticDocument(dir, 'Test.docx', body);
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const { docId, snapshot } = await hub.openDocument('Test.docx');
  assert.equal((await hub.resolveChange(docId, snapshot.trackedChanges[0].changeId, 'accept')).result.status, 'applied');
  const edit = (oldText: string, newText: string) => hub.executeMcpTool('propose_edit', {
    docId, anchorId: 'p_001', oldText, newText, reason: 'Próba',
  }) as Promise<{ status: string; reason?: string }>;
  assert.deepEqual(await edit('7', '9'), { status: 'rejected', reason: 'nie zastosowano: zakres edycji obejmuje pole programu Word.' });
  assert.equal((await edit('Zapis obok', 'Zmieniony zapis')).status, 'applied');
  const output = await hub.exportForClient(docId, 'clean');
  const zip = await JSZip.loadAsync(fs.readFileSync(output.outputPath));
  const xml = await zip.file('word/document.xml')!.async('string');
  assert.ok(xml.includes(field));
  assert.ok(xml.includes('Zmieniony zapis'));
});

testOnOoxml('F19 rejects a body field split across two paragraphs and preserves neighbouring text', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const body = `<w:p>${f19TextRun('Lewo')}<w:ins w:id="1" w:author="${f19Author}">${f19Character('begin')}</w:ins></w:p>` +
    `<w:p>${f19Instruction()}${f19Character('separate')}${f19TextRun('8')}${f19Character('end')}${f19TextRun('Prawo')}</w:p>`;
  await writeSyntheticDocument(dir, 'Test.docx', body);
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const { docId, snapshot } = await hub.openDocument('Test.docx');
  const result = await hub.resolveChange(docId, snapshot.trackedChanges[0].changeId, 'reject');
  assert.equal(result.result.status, 'applied');
  assert.deepEqual(result.snapshot.anchors.map(({ visibleText }) => visibleText), ['Lewo', '8Prawo']);
  await f19AssertClean(hub, docId, { 'word/document.xml': 0 }, false);
});

testOnOoxml('G1 indexes nested body content controls without anchoring text boxes', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const inner = '<w:sdt><w:sdtPr><w:id w:val="20"/></w:sdtPr><w:sdtContent>';
  const outer = '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent>';
  const end = '</w:sdtContent></w:sdt>';
  const textbox = '<w:r><w:pict><w:txbxContent><w:p><w:r><w:t>Ramka</w:t></w:r></w:p></w:txbxContent></w:pict></w:r>';
  const table = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Komórka</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  await writeSyntheticDocument(dir, 'Test.docx', outer + inner +
    '<w:p><w:r><w:t>Treść kontrolki</w:t></w:r>' + textbox + '</w:p>' + table + end + end);
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId, model, snapshot } = await hub.openDocument('Test.docx');
  assert.deepEqual(snapshot.anchors.map(({ anchorId, visibleText }) => [anchorId, visibleText]),
    [['p_001', 'Treść kontrolki'], ['tbl_0.r_0.c_0.p_0', 'Komórka']]);
  for (const [anchorId, oldText, newText] of [['p_001', 'Treść', 'Zapis'], ['tbl_0.r_0.c_0.p_0', 'Komórka', 'Wartość']]) {
    const result = await hub.executeMcpTool('propose_edit', {
      docId, anchorId, oldText, newText, reason: 'Próba',
    }) as { status: string };
    assert.equal(result.status, 'applied');
  }
  const xml = await (await JSZip.loadAsync(fs.readFileSync(model.workingPath))).file('word/document.xml')!.async('string');
  assert.ok(xml.includes(outer + inner));
  assert.ok(xml.includes(end + end));
  assert.ok(xml.includes(textbox));
  const reopened = await new LexDocxHubService(dir, undefined, pinnedEngine()).openDocument('Test.docx');
  assert.deepEqual(reopened.snapshot.anchors.map(({ visibleText }) => visibleText), ['Zapis kontrolki', 'Wartość']);
});

test('G3 resetting to a corrupt original preserves the checkpoint and journal', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>Treść umowy</w:t></w:r></w:p>');
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId, model } = await hub.openDocument('Test.docx');
  const result = await hub.executeMcpTool('propose_edit', {
    docId, anchorId: 'p_001', oldText: 'Treść', newText: 'Zmiana', reason: 'Próba',
  }) as { status: string };
  assert.equal(result.status, 'applied');
  const paths = [model.workingPath, model.sessionPath];
  const before = paths.map((file) => fs.readFileSync(file));
  fs.writeFileSync(model.originalPath, 'Uszkodzony oryginał');
  await assert.rejects(() => hub.resetToOriginal(docId), {
    message: 'Pliku „Test.docx” nie udało się odczytać i nie został nadpisany.',
  });
  assert.ok(fs.existsSync(model.workingPath), 'Kopia robocza powinna pozostać na dysku');
  assert.deepEqual(paths.map((file) => fs.readFileSync(file)), before);
  const reopened = await hub.openDocument('Test.docx');
  assert.equal(reopened.snapshot.anchors[0].visibleText, 'Zmiana umowy');
});

test('G4 skips only section references that could match a Word list', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Test.docx',
    '<w:p><w:r><w:t>§ 1. Treść jawna</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:numPr><w:numId w:val="9"/></w:numPr></w:pPr><w:r><w:t>Treść numerowana</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>Zob. § 4, § 5, § 6 i § 5a oraz § 999.</w:t></w:r></w:p>', {
      'word/numbering.xml': `<w:numbering ${f19Namespace}>
        <w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="4"/><w:numFmt w:val="decimal"/><w:lvlText w:val="§ %1."/></w:lvl></w:abstractNum>
        <w:num w:numId="9"><w:abstractNumId w:val="2"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num>
      </w:numbering>`,
    });
  const { audit } = await new LexDocxHubService(dir, undefined, pinnedEngine()).openDocument('Test.docx');
  const findings = audit.findings.filter(({ category }) => category === 'cross_refs');
  assert.equal(audit.crossRefSummary.uncheckedAutoNumberedCount, 1);
  assert.deepEqual(findings.map(({ description }) => description), [
    'W wykrytym jawnym nagłówku paragrafu nie znaleziono § 4.',
    'Nie wykryto jawnego nagłówka § 5. Wykryto jeden akapit z numeracją Worda w formacie paragrafu (§). Kod nie potwierdza jego numeru.',
    'W wykrytym jawnym nagłówku paragrafu nie znaleziono § 6.',
    'W wykrytym jawnym nagłówku paragrafu nie znaleziono § 5a.',
    'W wykrytym jawnym nagłówku paragrafu nie znaleziono § 999.',
  ]);
});

testOnOoxml('G2 preserves foreign moves and their range markers when editing adjacent text', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const source = '<w:moveFromRangeStart w:id="40" w:name="przeniesienie" w:author="Anna Nowak"/>' +
    '<w:moveFrom w:id="41" w:author="Anna Nowak"><w:r w:rsidDel="12345678"><w:delText>Przeniesiono</w:delText></w:r></w:moveFrom>' +
    '<w:moveFromRangeEnd w:id="40"/>';
  const destination = '<w:moveToRangeStart w:id="42" w:name="przeniesienie" w:author="Anna Nowak"/>' +
    '<w:moveTo w:id="43" w:author="Anna Nowak"><w:r w:rsidR="87654321"><w:t>Przeniesiono</w:t></w:r></w:moveTo>' +
    '<w:moveToRangeEnd w:id="42"/>';
  const paragraph = (change: string) => `<w:p>${f19TextRun('Przed ')}${change}${f19TextRun(' koniec')}</w:p>`;
  await writeSyntheticDocument(dir, 'Test.docx', paragraph(source) + paragraph(destination));
  const hub = new LexDocxHubService(dir, 'Anna Nowak', pinnedEngine());
  const { docId, model, snapshot } = await hub.openDocument('Test.docx');
  assert.deepEqual(snapshot.anchors.map(({ hasTrackedChanges, visibleText }) => [hasTrackedChanges, visibleText]),
    [[true, 'Przed  koniec'], [true, 'Przed Przeniesiono koniec']]);
  assert.equal(snapshot.trackedChanges.length, 1);
  const [move] = snapshot.trackedChanges;
  assert.equal(move.author, 'Anna Nowak');
  assert.equal(move.oldText, 'Przeniesiono');
  assert.equal(move.newText, 'Przeniesiono');
  await hub.saveWorkingCopy(docId);
  const edit = (anchorId: string, oldText: string) => hub.executeMcpTool('propose_edit', {
    docId, anchorId, oldText, newText: 'Zapis', reason: 'Próba',
  }) as Promise<{ status: string; reason?: string }>;
  for (const [anchorId, text] of [['p_001', 'Przed  koniec'], ['p_002', 'Przeniesiono']]) {
    const original = fs.readFileSync(model.workingPath);
    const result = await edit(anchorId, text);
    assert.deepEqual({ status: result.status, reason: result.reason }, {
      status: 'rejected',
      reason: 'nie zastosowano: zakres edycji obejmuje przeniesienie tekstu (autor: Anna Nowak).',
    });
    assert.deepEqual(fs.readFileSync(model.workingPath), original);
    assert.equal((await edit(anchorId, 'Przed')).status, 'applied');
  }
  const xml = await (await JSZip.loadAsync(fs.readFileSync(model.workingPath))).file('word/document.xml')!.async('string');
  assert.ok(xml.includes(source));
  assert.ok(xml.includes(destination));
  const rejected = await hub.resolveChange(docId, move.changeId, 'accept');
  assert.equal(rejected.result.status, 'rejected');
  assert.equal(rejected.result.reason, 'TropWord nie może rozstrzygnąć tej zmiany.');
  assert.equal(rejected.decisionMessage, 'TropWord nie może rozstrzygnąć tej zmiany. Miejsce zmiany akapit 1 / akapit 2.');
  await assert.rejects(() => hub.exportForClient(docId, 'clean'), {
    message: 'Eksport czysty (.final.docx) jest zablokowany. Liczba zmian, których TropWord nie może rozstrzygnąć: 1. Miejsce: akapit 1 / akapit 2.',
  });
});

test('G6 preserves fields, hyperlinks, bookmarks, comment anchors and proofing marks', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const cases = [
    { xml: '<w:fldSimple w:instr="PAGE"><w:r><w:t>Wynik</w:t></w:r></w:fldSimple>', text: 'Wynik', element: 'pole programu Word' },
    { xml: f19Character('begin') + f19Instruction() + f19Character('separate') + '<w:r w:rsidR="00001234"><w:t>Wynik</w:t></w:r>' + f19Character('end'), text: 'Wynik', element: 'pole programu Word' },
    { xml: '<w:hyperlink w:anchor="cel"><w:r><w:t>Łącze</w:t></w:r></w:hyperlink>', text: 'Łącze', element: 'hiperłącze' },
    { xml: '<w:bookmarkStart w:id="7" w:name="cel"/><w:bookmarkEnd w:id="7"/>', text: '' },
    { xml: '<w:commentRangeStart w:id="8"/><w:commentRangeEnd w:id="8"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="8"/></w:r>', text: '' },
    { xml: '<w:proofErr w:type="spellStart"/><w:proofErr w:type="spellEnd"/>', text: '' },
  ];
  await writeSyntheticDocument(dir, 'Test.docx', cases.map(({ xml }) =>
    `<w:p>${f19TextRun('Przed ')}${xml}${f19TextRun(' dalej')}</w:p>`).join(''), {
      'word/comments.xml': `<w:comments ${f19Namespace}><w:comment w:id="8" w:author="Anna Nowak"><w:p>${f19TextRun('Próba')}</w:p></w:comment></w:comments>`,
    });
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId, model } = await hub.openDocument('Test.docx');
  await hub.saveWorkingCopy(docId);
  for (const [index, { xml, text, element }] of cases.entries()) {
    const anchorId = `p_${String(index + 1).padStart(3, '0')}`;
    const edit = (oldText: string) => hub.executeMcpTool('propose_edit', {
      docId, anchorId, oldText, newText: 'Zapis', reason: 'Próba',
    }) as Promise<{ status: string; reason?: string }>;
    if (element) {
      const before = fs.readFileSync(model.workingPath);
      const result = await edit(`Przed ${text.slice(0, 2)}`);
      assert.deepEqual({ status: result.status, reason: result.reason }, {
        status: 'rejected', reason: `nie zastosowano: zakres edycji obejmuje ${element}.`,
      });
      assert.deepEqual(fs.readFileSync(model.workingPath), before);
    }
    for (const adjacent of ['Przed', 'dalej']) {
      assert.equal((await edit(adjacent)).status, 'applied', adjacent);
      const saved = await (await JSZip.loadAsync(fs.readFileSync(model.workingPath))).file('word/document.xml')!.async('string');
      assert.ok(saved.includes(xml), xml);
    }
  }
});

testOnOoxml('F19b accepts the wrapped PAGE footer and its custom XML insertion as three changes', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const change = (id: number, content: string) =>
    `<w:ins w:id="${id}" w:author="${f19Author}" w:date="2017-02-09T19:48:00Z">${content}</w:ins>`;
  const start = `<w:customXmlInsRangeStart w:id="35" w:author="${f19Author}" w:date="2017-02-09T19:48:00Z"/>`;
  const control = '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent>';
  const footer = `<w:ftr ${f19Namespace}>${start}${control}<w:p><w:pPr/>` +
    change(33, f19Character('begin') + '<w:r><w:instrText> PAGE </w:instrText></w:r>' + f19Character('separate')) +
    f19TextRun('12') + change(34, f19Character('end')) +
    '</w:p></w:sdtContent></w:sdt><w:customXmlInsRangeEnd w:id="35"/><w:p><w:pPr/></w:p></w:ftr>';
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p/>', { 'word/footer1.xml': footer });
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const { docId, snapshot } = await hub.openDocument('Test.docx');
  assert.deepEqual(snapshot.trackedChanges.map(({ locationLabel }) => locationLabel), ['Stopka 1', 'Stopka 1', 'Stopka 1']);
  const result = await hub.acceptAllChanges(docId, f19Author);
  assert.equal(result.acceptedCount, 3);
  assert.equal(result.listedCount, 3);
  assert.deepEqual(result.unresolved, []);
  assert.equal(result.decisionMessage, 'Liczba przyjętych zmian: 3 z 3.');
  assert.deepEqual(result.snapshot.trackedChanges, []);
  const output = await hub.exportForClient(docId, 'clean');
  const zip = await JSZip.loadAsync(fs.readFileSync(output.outputPath));
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !/\.(?:xml|rels)$/.test(entry.name)) continue;
    const xml = await entry.async('string');
    const validation = spawnSync('xmllint', ['--nonet', '--noout', '-'], { input: xml });
    assert.equal(validation.status, 0, `${entry.name}: ${validation.stderr}`);
  }
  const xml = await zip.file('word/footer1.xml')!.async('string');
  assert.ok(xml.includes(control));
  assert.ok(xml.includes(f19TextRun('12')));
  assert.ok(xml.includes('<w:instrText> PAGE </w:instrText>'));
  assert.doesNotMatch(xml, /<w:(?:ins\b|customXmlInsRange)/);
  assert.deepEqual([...xml.matchAll(/w:fldCharType="([^"]+)"/g)].map((match) => match[1]), ['begin', 'separate', 'end']);

  await writeSyntheticDocument(dir, 'Odrzucenie.docx', '<w:p/>', { 'word/footer1.xml': footer });
  const forRejection = await hub.openDocument('Odrzucenie.docx');
  const rejected = await hub.rejectAllChanges(forRejection.docId, f19Author);
  assert.equal(rejected.rejectedCount, 2);
  assert.equal(rejected.listedCount, 3);
  assert.equal(rejected.unresolved.length, 1);
  const kept = await f19cPartXml(forRejection.model.workingPath, 'word/footer1.xml');
  assert.match(kept, /<w:sdt>/);
  assert.match(kept, /customXmlInsRange/);
  await assert.rejects(() => hub.exportForClient(forRejection.docId, 'clean'), /Stopka 1/);
});

testOnOoxml('F19b keeps an accepted inserted control and blocks deletion or move ranges', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const control = (kind: string, id: number, content: string) =>
    `<w:customXml${kind}RangeStart w:id="${id}" w:author="${f19Author}"/>` +
    `<w:sdt><w:sdtContent>${content}</w:sdtContent></w:sdt>` +
    `<w:customXml${kind}RangeEnd w:id="${id}"/>`;
  const keep = '<w:p><w:r><w:t>Treść do zachowania</w:t></w:r></w:p>';
  const inserted = '<w:p><w:r><w:t>Usuwana kontrolka</w:t></w:r></w:p>';
  const table = (content: string) => `<w:tbl><w:tr><w:tc>${content}</w:tc></w:tr></w:tbl>`;
  await writeSyntheticDocument(dir, 'Test.docx', control('Ins', 1, inserted + table(inserted)) + keep + table(keep), {
    'word/header1.xml': `<w:hdr ${f19Namespace}>${control('Ins', 2, inserted)}${keep}</w:hdr>`,
    'word/footnotes.xml': `<w:footnotes ${f19Namespace}><w:footnote w:id="3">${control('MoveFrom', 3, keep)}</w:footnote></w:footnotes>`,
    'word/endnotes.xml': `<w:endnotes ${f19Namespace}><w:endnote w:id="4">${control('MoveTo', 4, keep)}</w:endnote></w:endnotes>`,
    'word/footer1.xml': `<w:ftr ${f19Namespace}>${control('Del', 5, keep)}</w:ftr>`,
  });
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const { docId, model, snapshot } = await hub.openDocument('Test.docx');
  const changes = new Map(snapshot.trackedChanges.map((item) => [item.partName, item]));
  assert.equal(changes.size, 5);
  for (const part of ['word/document.xml', 'word/header1.xml']) {
    const change = changes.get(part)!;
    const rejected = await hub.resolveChange(docId, change.changeId, 'reject');
    assert.equal(rejected.result.status, 'rejected', part);
    const accepted = await hub.resolveChange(docId, change.changeId, 'accept');
    assert.equal(accepted.result.status, 'applied', part);
    const saved = await (await JSZip.loadAsync(fs.readFileSync(model.workingPath))).file(part)!.async('string');
    assert.match(saved, /Usuwana kontrolka/, part);
    assert.match(saved, /<w:sdt>/, part);
    assert.doesNotMatch(saved, /customXmlInsRange/, part);
    assert.ok(saved.includes(keep), part);
  }
  const bulk = await hub.acceptAllChanges(docId, f19Author);
  assert.equal(bulk.acceptedCount, 0);
  assert.equal(bulk.unresolved.length, 3);
  for (const part of ['word/footnotes.xml', 'word/endnotes.xml', 'word/footer1.xml']) {
    const xml = await f19cPartXml(model.workingPath, part);
    assert.match(xml, /customXml(?:Del|MoveFrom|MoveTo)Range/, part);
    assert.match(xml, /<w:sdt>/, part);
    assert.match(xml, /Treść do zachowania/, part);
  }
  await assert.rejects(() => hub.exportForClient(docId, 'clean'), /nie rozstrzyga takich zmian/);
});

testOnOoxml('F19b rejecting an inline insertion leaves the control in the paragraph', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const inserted = '<w:customXmlInsRangeStart w:id="1" w:author="Anna Nowak"/>' +
    '<w:sdt><w:sdtContent><w:r><w:t>Kontrolka</w:t></w:r></w:sdtContent></w:sdt>' +
    '<w:customXmlInsRangeEnd w:id="1"/>';
  await writeSyntheticDocument(dir, 'Test.docx', `<w:p>${f19TextRun('Pierwszy ')}${inserted}${f19TextRun(' ostatni')}</w:p>`);
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const { docId, model, snapshot } = await hub.openDocument('Test.docx');
  assert.equal(snapshot.anchors[0].visibleText, 'Pierwszy Kontrolka ostatni');
  const change = snapshot.trackedChanges[0];
  const edit = (oldText: string, newText: string) => hub.executeMcpTool('propose_edit', {
    docId, anchorId: 'p_001', oldText, newText, reason: 'Próba',
  }) as Promise<{ status: string }>;
  assert.equal((await edit('Pierwszy', 'Początek')).status, 'applied');
  assert.ok((await (await JSZip.loadAsync(fs.readFileSync(model.workingPath))).file('word/document.xml')!.async('string')).includes(inserted));
  const result = await hub.resolveChange(docId, change.changeId, 'reject');
  assert.equal(result.result.status, 'rejected');
  assert.equal(result.snapshot.anchors[0].visibleText, 'Początek Kontrolka ostatni');
  assert.equal((await edit('ostatni', 'koniec')).status, 'applied');
  const xml = await (await JSZip.loadAsync(fs.readFileSync(model.workingPath))).file('word/document.xml')!.async('string');
  assert.match(xml, /customXmlInsRange/);
  assert.match(xml, /<w:sdt>/);
  assert.match(xml, /Kontrolka/);
  assert.match(xml, /koniec/);
});

test('F19b clean export strips supported markers by the configured author', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const start = '<w:customXmlInsRangeStart w:id="1" w:author="Anna Nowak"/>';
  const end = '<w:customXmlInsRangeEnd w:id="1"/>';
  const control = '<w:sdt><w:sdtContent><w:p><w:r><w:t>Kontrolka</w:t></w:r></w:p></w:sdtContent></w:sdt>';
  await writeSyntheticDocument(dir, 'Test.docx', start + control + end);
  await writeSyntheticDocument(dir, 'Bez_pary.docx', start + control);
  const hub = new LexDocxHubService(dir, 'Anna Nowak', pinnedEngine());
  const { docId } = await hub.openDocument('Test.docx');
  const output = await hub.exportForClient(docId, 'clean');
  const xml = await (await JSZip.loadAsync(fs.readFileSync(output.outputPath))).file('word/document.xml')!.async('string');
  assert.ok(xml.includes(control));
  assert.doesNotMatch(xml, /customXmlInsRange/);
  const { docId: orphanDocId } = await hub.openDocument('Bez_pary.docx');
  await assert.rejects(() => hub.exportForClient(orphanDocId, 'clean'), {
    message: 'Zmiana w miejscu Treść główna (wstawiona kontrolka treści) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.',
  });
});

const f19cDate = '2017-02-09T19:48:00Z';
const f19cMark = (kind: 'ins' | 'del', id: number) =>
  `<w:${kind} w:id="${id}" w:author="${f19Author}" w:date="${f19cDate}"/>`;
const f19cInsertedControl =
  `<w:customXmlInsRangeStart w:id="31" w:author="${f19Author}" w:date="${f19cDate}"/>` +
  '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtEndPr/><w:sdtContent><w:customXmlInsRangeEnd w:id="31"/>' +
  '<w:p><w:pPr><w:pStyle w:val="Stopka"/><w:jc w:val="right"/><w:rPr>' +
  `${f19cMark('ins', 32)}</w:rPr></w:pPr>` +
  `<w:ins w:id="33" w:author="${f19Author}" w:date="${f19cDate}">` +
  `${f19Character('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>${f19Character('separate')}</w:ins>` +
  `${f19TextRun('12')}<w:ins w:id="34" w:author="${f19Author}" w:date="${f19cDate}">${f19Character('end')}</w:ins></w:p>` +
  `<w:customXmlInsRangeStart w:id="35" w:author="${f19Author}" w:date="${f19cDate}"/></w:sdtContent></w:sdt>` +
  '<w:customXmlInsRangeEnd w:id="35"/><w:p><w:pPr/></w:p>';

function f19cMarkedParagraphs(kind: 'ins' | 'del', id: number) {
  return `<w:p><w:pPr><w:pStyle w:val="Nagwek1"/><w:rPr>${f19cMark(kind, id)}</w:rPr></w:pPr>${f19TextRun('Pierwszy')}</w:p>` +
    `<w:p><w:pPr><w:jc w:val="right"/></w:pPr>${f19TextRun('Drugi')}</w:p>`;
}

async function f19cPartXml(filePath: string, part: string) {
  return (await JSZip.loadAsync(fs.readFileSync(filePath))).file(part)!.async('string');
}

async function f19cAssertWellFormed(filePath: string) {
  const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !/\.(?:xml|rels)$/.test(entry.name)) continue;
    const xml = await entry.async('string');
    const validation = spawnSync('xmllint', ['--nonet', '--noout', '-'], { input: xml });
    assert.equal(validation.status, 0, `${entry.name}: ${validation.stderr}`);
  }
  return zip;
}

testOnOoxml('F19c accepts the footer paragraph mark and the cross-level PAGE control', { timeout: 900_000 }, async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const places = {
    footer: {
      body: '<w:p/>',
      part: 'word/footer1.xml',
      location: 'Stopka 1',
      parts: {
        'word/document.xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
          '<w:body><w:p/><w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr></w:body></w:document>',
        'word/footer1.xml': `<w:ftr ${f19Namespace}>${f19cInsertedControl}</w:ftr>`,
        '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
          '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
          '</Types>',
        '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
          '</Relationships>',
        'word/_rels/document.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
          '</Relationships>',
      },
    },
    body: { body: f19cInsertedControl, part: 'word/document.xml', location: 'p_001', parts: {} },
    note: {
      body: '<w:p/>',
      part: 'word/footnotes.xml',
      location: 'Przypis 2',
      parts: { 'word/footnotes.xml': `<w:footnotes ${f19Namespace}><w:footnote w:id="2">${f19cInsertedControl}</w:footnote></w:footnotes>` },
    },
  } as const;
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());

  for (const [place, spec] of Object.entries(places)) {
    const fileName = `Znacznik-${place}.docx`;
    await writeSyntheticDocument(dir, fileName, spec.body, spec.parts);
    const opened = await hub.openDocument(fileName);
    const mark = opened.snapshot.trackedChanges.find((change) => change.changeId.endsWith(':w:ins:32'));
    assert.ok(mark, place);
    assert.equal(mark.locationLabel, spec.location, place);
    assert.equal(mark.resolutionMessage, undefined, place);
    assert.equal(opened.snapshot.trackedChanges.length, 5, place);
    const single = await hub.resolveChange(opened.docId, mark.changeId, 'accept');
    assert.equal(single.result.status, 'applied', place);
    assert.deepEqual(single.decision?.changeIds, [mark.changeId], place);
    const afterMark = await f19cPartXml(opened.model.workingPath, spec.part);
    assert.doesNotMatch(afterMark, /w:id="32"/, place);
    assert.match(afterMark, /w:val="Stopka"/, place);
    assert.match(afterMark, /customXmlInsRangeStart w:id="31"/, place);
    assert.match(afterMark, /w:id="33"/, place);

    const freshName = `Przyjecie-${place}.docx`;
    await writeSyntheticDocument(dir, freshName, spec.body, spec.parts);
    const fresh = await hub.openDocument(freshName);
    const accepted = await hub.acceptAllChanges(fresh.docId, f19Author);
    const changeIds = fresh.snapshot.trackedChanges.map((change) => change.changeId).sort();
    assert.equal(accepted.acceptedCount, 5, place);
    assert.equal(accepted.listedCount, 5, place);
    assert.deepEqual(accepted.unresolved, [], place);
    assert.deepEqual(accepted.decision?.changeIds.slice().sort(), changeIds, place);
    assert.deepEqual(hub.getDecisionLog(fresh.docId).flatMap((decision) => decision.changeIds).sort(), changeIds, place);
    assert.deepEqual(accepted.snapshot.trackedChanges, [], place);
    const xml = await f19cPartXml(fresh.model.workingPath, spec.part);
    assert.match(xml, /<w:sdt>/, place);
    assert.match(xml, /<w:pStyle w:val="Stopka"\/>/, place);
    assert.match(xml, /<w:jc w:val="right"\/>/, place);
    assert.match(xml, /<w:t>12<\/w:t>/, place);
    assert.deepEqual([...xml.matchAll(/w:fldCharType="([^"]+)"/g)].map((match) => match[1]), ['begin', 'separate', 'end'], place);
    assert.doesNotMatch(xml, /customXmlInsRange|<w:ins\b|<w:del\b/, place);
    const output = await hub.exportForClient(fresh.docId, 'clean');
    await f19cAssertWellFormed(output.outputPath);
    const cleanXml = await f19cPartXml(output.outputPath, spec.part);
    assert.match(cleanXml, /<w:sdt>/, place);
    assert.deepEqual([...cleanXml.matchAll(/w:fldCharType="([^"]+)"/g)].map((match) => match[1]), ['begin', 'separate', 'end'], place);
    if (place === 'footer') {
      const out = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-lo-'));
      t.after(() => fs.rmSync(out, { recursive: true, force: true }));
      const converted = convertToPdf(output.outputPath, out);
      assert.equal(converted.status, 0, converted.stderr);
      assert.ok(fs.readdirSync(out).some((name) => name.endsWith('.pdf')));
    }
  }
});

test('F19c does not reject an inserted content control whose markers cross its boundary', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const places = {
    footer: {
      body: '<w:p/>',
      part: 'word/footer1.xml',
      parts: { 'word/footer1.xml': `<w:ftr ${f19Namespace}>${f19cInsertedControl}</w:ftr>` },
    },
    body: { body: f19cInsertedControl, part: 'word/document.xml', parts: {} },
    note: {
      body: '<w:p/>',
      part: 'word/footnotes.xml',
      parts: { 'word/footnotes.xml': `<w:footnotes ${f19Namespace}><w:footnote w:id="2">${f19cInsertedControl}</w:footnote></w:footnotes>` },
    },
  } as const;
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  for (const [place, spec] of Object.entries(places)) {
    const fileName = `Odrzucenie-${place}.docx`;
    await writeSyntheticDocument(dir, fileName, spec.body, spec.parts);
    const opened = await hub.openDocument(fileName);
    const range = opened.snapshot.trackedChanges.find((change) => change.changeId.endsWith(':31'));
    assert.ok(range, place);
    const before = fs.readFileSync(opened.model.originalPath);
    const single = await hub.resolveChange(opened.docId, range.changeId, 'reject');
    assert.equal(single.result.status, 'rejected', place);
    assert.equal(single.decision, undefined, place);
    assert.deepEqual(fs.readFileSync(opened.model.originalPath), before, place);
    assert.equal(fs.existsSync(opened.model.workingPath), false, place);
    const xml = await f19cPartXml(opened.model.originalPath, spec.part);
    assert.match(xml, /<w:sdt\b/, place);
    assert.match(xml, /customXmlInsRange/, place);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /otwarte zmiany innych autorów/);
  }
});

testOnOoxml('F19c resolves paragraph-mark insertions and deletions by another author', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());

  for (const [kind, action, merged] of [
    ['ins', 'accept', false],
    ['ins', 'reject', true],
    ['del', 'accept', true],
    ['del', 'reject', false],
  ] as const) {
    const fileName = `Akapit-${kind}-${action}.docx`;
    await writeSyntheticDocument(dir, fileName, f19cMarkedParagraphs(kind, 4));
    const opened = await hub.openDocument(fileName);
    const mark = opened.snapshot.trackedChanges.find((change) => change.changeId.endsWith(`:w:${kind}:4`));
    assert.ok(mark, `${kind} ${action}`);
    assert.equal(mark.locationLabel, 'p_001', `${kind} ${action}`);
    assert.equal(mark.author, f19Author, `${kind} ${action}`);
    const result = await hub.resolveChange(opened.docId, mark.changeId, action);
    assert.equal(result.result.status, 'applied', `${kind} ${action}`);
    assert.deepEqual(result.decision?.changeIds, [mark.changeId], `${kind} ${action}`);
    assert.deepEqual(result.snapshot.trackedChanges, [], `${kind} ${action}`);
    const texts = result.snapshot.anchors.map((anchor) => anchor.visibleText);
    assert.deepEqual(texts, merged ? ['PierwszyDrugi'] : ['Pierwszy', 'Drugi'], `${kind} ${action}`);
    const xml = await f19cPartXml(opened.model.workingPath, 'word/document.xml');
    assert.match(xml, /<w:pStyle w:val="Nagwek1"\/>/, `${kind} ${action}`);
    assert.doesNotMatch(xml, /<w:ins\b|<w:del\b/, `${kind} ${action}`);
    assert.equal(xml.includes('<w:jc w:val="right"/>'), !merged, `${kind} ${action}`);
    assert.equal([...xml.matchAll(/<w:p[\s>]/g)].length, merged ? 1 : 2, `${kind} ${action}`);
    await f19cAssertWellFormed(opened.model.workingPath);
    const output = await hub.exportForClient(opened.docId, 'clean');
    await f19cAssertWellFormed(output.outputPath);
  }

  await writeSyntheticDocument(dir, 'Komorka.docx',
    '<w:tbl><w:tr><w:tc>' +
    `<w:p><w:pPr><w:rPr>${f19cMark('del', 8)}</w:rPr></w:pPr>${f19TextRun('Komórka')}</w:p>` +
    `<w:p>${f19TextRun('dalej')}</w:p>` +
    '</w:tc></w:tr></w:tbl>');
  const cell = await hub.openDocument('Komorka.docx');
  const cellMark = cell.snapshot.trackedChanges.find((change) => change.changeId.endsWith(':w:del:8'));
  assert.equal(cellMark?.locationLabel, 'tbl_0.r_0.c_0.p_0');
  const cellResult = await hub.acceptAllChanges(cell.docId, f19Author);
  assert.equal(cellResult.acceptedCount, 1);
  assert.deepEqual(cellResult.unresolved, []);
  assert.deepEqual(cellResult.decision?.changeIds, [cellMark!.changeId]);
  assert.deepEqual(cellResult.snapshot.anchors.map((anchor) => anchor.visibleText), ['Komórkadalej']);
  const cellXml = await f19cPartXml(cell.model.workingPath, 'word/document.xml');
  assert.equal([...cellXml.matchAll(/<w:p[\s>]/g)].length, 1);
  assert.doesNotMatch(cellXml, /<w:del\b/);

  await writeSyntheticDocument(dir, 'Naglowek.docx', '<w:p/>', {
    'word/header1.xml': `<w:hdr ${f19Namespace}><w:p><w:pPr><w:rPr>${f19cMark('ins', 6)}</w:rPr></w:pPr>${f19TextRun('Góra')}</w:p></w:hdr>`,
  });
  const header = await hub.openDocument('Naglowek.docx');
  const headerMark = header.snapshot.trackedChanges[0];
  assert.equal(headerMark.locationLabel, 'Nagłówek 1');
  assert.equal(headerMark.changeId, 'part:word/header1.xml:w:ins:6');
  const headerResult = await hub.acceptAllChanges(header.docId, f19Author);
  assert.deepEqual(headerResult.unresolved, []);
  assert.equal(headerResult.acceptedCount, 1);
  assert.doesNotMatch(await f19cPartXml(header.model.workingPath, 'word/header1.xml'), /<w:ins\b/);

  await writeSyntheticDocument(dir, 'Przypis.docx', '<w:p/>', {
    'word/footnotes.xml': `<w:footnotes ${f19Namespace}><w:footnote w:id="2">${f19cMarkedParagraphs('del', 7)}</w:footnote></w:footnotes>`,
  });
  const note = await hub.openDocument('Przypis.docx');
  assert.equal(note.snapshot.trackedChanges[0]?.locationLabel, 'Przypis 2');
  const noteResult = await hub.acceptAllChanges(note.docId, f19Author);
  assert.equal(noteResult.acceptedCount, 1);
  assert.deepEqual(noteResult.unresolved, []);
  const noteXml = await f19cPartXml(note.model.workingPath, 'word/footnotes.xml');
  assert.match(noteXml, /Pierwszy/);
  assert.match(noteXml, /Drugi/);
  assert.equal([...noteXml.matchAll(/<w:p[\s>]/g)].length, 1);
  assert.doesNotMatch(noteXml, /<w:jc w:val="right"\/>|<w:del\b/);

  await writeSyntheticDocument(dir, 'Tabela-obok.docx',
    `<w:p><w:pPr><w:rPr>${f19cMark('del', 9)}</w:rPr></w:pPr>${f19TextRun('Koniec')}</w:p>` +
    `<w:tbl><w:tr><w:tc><w:p>${f19TextRun('Tabela')}</w:p></w:tc></w:tr></w:tbl>`);
  const blocked = await hub.openDocument('Tabela-obok.docx');
  const blockedMark = blocked.snapshot.trackedChanges.find((change) => change.changeId.endsWith(':w:del:9'));
  assert.equal(blockedMark?.locationLabel, 'p_001');
  const blockedResult = await hub.acceptAllChanges(blocked.docId, f19Author);
  assert.equal(blockedResult.acceptedCount, 0);
  assert.equal(blockedResult.decision, undefined);
  assert.deepEqual(blockedResult.unresolved, [{ changeId: blockedMark!.changeId, locationLabel: 'p_001' }]);
  assert.equal(blockedResult.snapshot.trackedChanges[0]?.changeId, blockedMark!.changeId);
  assert.match(await f19cPartXml(blocked.model.originalPath, 'word/document.xml'), /<w:del\b/);
  await assert.rejects(() => hub.exportForClient(blocked.docId, 'clean'), /Eksport czysty \(\.final\.docx\) jest zablokowany/);

  await writeSyntheticDocument(dir, 'Sasiedni.docx',
    `<w:p><w:pPr><w:rPr>${f19cMark('ins', 4)}</w:rPr></w:pPr>${f19TextRun('Umowa ')}` +
    `<w:ins w:id="5" w:author="${f19Author}"><w:r><w:t>cudza</w:t></w:r></w:ins></w:p>`);
  const guarded = await hub.openDocument('Sasiedni.docx');
  const edit = (oldText: string) => hub.executeMcpTool('propose_edit', {
    docId: guarded.docId, anchorId: 'p_001', oldText, newText: 'Zapis', reason: 'Próba',
  }) as Promise<{ status: string }>;
  assert.equal((await edit('Umowa')).status, 'applied');
  assert.match(await f19cPartXml(guarded.model.workingPath, 'word/document.xml'), /w:id="4"/);
  assert.equal((await edit('cudza')).status, 'rejected');
});

test('H4 client export keeps Asystent that the original already used as a style name and a title', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const style = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:style w:type="paragraph" w:styleId="Asystent"><w:name w:val="Asystent"/></w:style></w:styles>';
  const core = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    '<dc:title>Tytuł Asystent</dc:title></cp:coreProperties>';
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>Asystent w treści umowy</w:t></w:r></w:p>', {
    'word/styles.xml': style,
    'docProps/core.xml': core,
  });
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId } = await hub.openDocument('Test.docx');
  const output = await hub.exportForClient(docId, 'redline', 'Autor Testowy');
  assert.equal(output.outputFileName, 'Test.klient.docx');
  assert.equal(output.leakAudit.passed, true);
  const zip = await JSZip.loadAsync(fs.readFileSync(output.outputPath));
  const styles = await zip.file('word/styles.xml')!.async('string');
  assert.match(styles, /<w:style\b[^>]*w:styleId="Asystent"/);
  assert.match(styles, /<w:name\b[^>]*w:val="Asystent"/);
  assert.match(await zip.file('docProps/core.xml')!.async('string'), /<dc:title>Tytuł Asystent<\/dc:title>/);
  assert.match(await zip.file('word/document.xml')!.async('string'), /Asystent w treści umowy/);
});

testOnOoxml('H4 client export blocks an Asystent author attribute introduced after the original was opened', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Test.docx', '<w:p><w:r><w:t>Treść</w:t></w:r></w:p>');
  const hub = new LexDocxHubService(dir, undefined, pinnedEngine());
  const { docId, model } = await hub.openDocument('Test.docx');
  const paragraph = model.blocks[0];
  assert.equal(paragraph.kind, 'paragraph');
  if (paragraph.kind !== 'paragraph') return;
  paragraph.dirty = true;
  paragraph.segments.push({
    id: 'h4-author',
    type: 'text',
    text: '',
    rawInlineXml: '<w:r w:author="Asystent"><w:t></w:t></w:r>',
  });
  // Since T4 the export refuses this before the leak scan, naming the element and attribute.
  await assert.rejects(() => hub.exportForClient(docId, 'redline', 'Autor Testowy'), {
    message: 'Eksport dla klienta jest zablokowany. W części pakietu word/document.xml atrybut w:author elementu w:r zawiera tożsamość „Asystent”, której TropWord nie zamienia przy eksporcie.',
  });
  assert.equal(fs.existsSync(path.join(dir, 'Test.klient.docx')), false);
});

function h5DeletedControlMessage(location: string, kind: string): string {
  const label = kind === 'Del' ? 'usunięta kontrolka treści' : 'przeniesiona kontrolka treści';
  return `Zmiana w miejscu ${location} (${label}) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.`;
}

test('H5 leaves deleted and moved content controls untouched', { timeout: 180_000 }, async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const control = (id: number, inner: string) =>
    `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent><w:p>${inner}</w:p></w:sdtContent></w:sdt>`;
  const range = (kind: string, id: number, inner: string) =>
    `<w:customXml${kind}RangeStart w:id="${id}" w:author="${f19Author}"/>${control(id, inner)}<w:customXml${kind}RangeEnd w:id="${id}"/>`;
  const kept = '<w:p><w:r><w:t>Zostaje</w:t></w:r></w:p>';
  const places = [
    {
      name: 'body',
      part: 'word/document.xml',
      wrap: (xml: string) => ({
        body: xml + kept,
        parts: {
          '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
            '<Default Extension="xml" ContentType="application/xml"/>' +
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
            '</Types>',
          '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
            '</Relationships>',
        },
      }),
    },
    { name: 'header', part: 'word/header1.xml', wrap: (xml: string) => ({ body: '<w:p/>', parts: { 'word/header1.xml': `<w:hdr ${f19Namespace}>${xml}${kept}</w:hdr>` } }) },
    { name: 'footer', part: 'word/footer1.xml', wrap: (xml: string) => ({ body: '<w:p/>', parts: { 'word/footer1.xml': `<w:ftr ${f19Namespace}>${xml}${kept}</w:ftr>` } }) },
    { name: 'footnote', part: 'word/footnotes.xml', wrap: (xml: string) => ({ body: '<w:p/>', parts: { 'word/footnotes.xml': `<w:footnotes ${f19Namespace}><w:footnote w:id="2">${xml}${kept}</w:footnote></w:footnotes>` } }) },
    { name: 'endnote', part: 'word/endnotes.xml', wrap: (xml: string) => ({ body: '<w:p/>', parts: { 'word/endnotes.xml': `<w:endnotes ${f19Namespace}><w:endnote w:id="2">${xml}${kept}</w:endnote></w:endnotes>` } }) },
  ];
  for (const kind of ['Del', 'MoveFrom', 'MoveTo']) {
    for (const action of ['accept', 'reject'] as const) {
      for (const place of places) {
        const label = `${kind} ${action} ${place.name}`;
        const fileName = `H5-${kind}-${action}-${place.name}.docx`;
        const built = place.wrap(range(kind, 4, '<w:r><w:t>Klauzula</w:t></w:r>'));
        await writeSyntheticDocument(dir, fileName, built.body, built.parts);
        const opened = await hub.openDocument(fileName);
        const change = opened.snapshot.trackedChanges.find((item) => item.changeId.includes(`customXml${kind}Range`));
        assert.ok(change, label);
        assert.equal(change.resolutionMessage, h5DeletedControlMessage(change.locationLabel, kind), label);
        const before = fs.readFileSync(opened.model.originalPath);
        const result = action === 'accept'
          ? await hub.acceptAllChanges(opened.docId, f19Author)
          : await hub.rejectAllChanges(opened.docId, f19Author);
        assert.equal('acceptedCount' in result ? result.acceptedCount : result.rejectedCount, 0, label);
        assert.ok(result.unresolved.length >= 1, label);
        assert.deepEqual(fs.readFileSync(opened.model.originalPath), before, label);
        const xml = await f19cPartXml(opened.model.originalPath, place.part);
        assert.match(xml, new RegExp(`customXml${kind}Range`), label);
        assert.match(xml, /<w:sdt\b/, label);
        assert.match(xml, /Klauzula/, label);
        assert.match(xml, /Zostaje/, label);
        await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), {
          message: humanizeLawyerMessage(change.resolutionMessage ?? '', opened.snapshot.anchors.map((anchor) => anchor.anchorId)),
        });
        assert.equal(fs.existsSync(path.join(dir, fileName.replace('.docx', '.final.docx'))), false, label);
      }
    }
  }
});

test('H5 names the deleted content-control range that blocks the clean export', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const cases = [
    ['Del', 'control', '<w:p/>'],
    ['MoveFrom', 'control', '<w:p/>'],
    ['MoveTo', 'control', '<w:p/>'],
    ['Del', 'pair', '<w:sdt><w:sdtContent><w:p><w:r><w:t>Klauzula</w:t></w:r></w:p></w:sdtContent></w:sdt>'],
    ['Del', 'markup', '<w:sdt><w:sdtContent><w:p><w:del w:id="8" w:author="Anna Nowak"><w:r><w:delText>Klauzula</w:delText></w:r></w:del></w:p></w:sdtContent></w:sdt>'],
  ] as const;
  for (const [kind, reason, inner] of cases) {
    const end = reason === 'pair' ? '' : `<w:customXml${kind}RangeEnd w:id="1"/>`;
    const body = `<w:customXml${kind}RangeStart w:id="1" w:author="${f19Author}"/>${inner}${end}`;
    const fileName = `H5-blokada-${kind}-${reason}.docx`;
    await writeSyntheticDocument(dir, fileName, body);
    const opened = await hub.openDocument(fileName);
    const change = opened.snapshot.trackedChanges.find((item) => item.changeId.includes(`customXml${kind}Range`));
    assert.ok(change, `${kind} ${reason}`);
    const location = reason === 'markup' ? 'p_001' : 'Treść główna';
    const message = h5DeletedControlMessage(location, kind);
    assert.equal(change.locationLabel, location, `${kind} ${reason}`);
    assert.equal(change.resolutionMessage, message, `${kind} ${reason}`);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), {
      message: humanizeLawyerMessage(message, opened.snapshot.anchors.map((anchor) => anchor.anchorId)),
    });
    assert.equal(fs.existsSync(path.join(dir, fileName.replace('.docx', '.final.docx'))), false, `${kind} ${reason}`);
  }
});

async function jWellFormed(filePath: string) {
  const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !/\.(?:xml|rels)$/i.test(entry.name)) continue;
    const xml = await entry.async('string');
    const result = spawnSync('xmllint', ['--nonet', '--noout', '-'], { input: xml });
    assert.equal(result.status, 0, `${entry.name}: ${result.stderr}`);
  }
}

testOnOoxml('J1 bulk resolution groups a split PAGE field of one author in the body and the footer', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const split = (kind: 'ins' | 'del') => {
    const instruction = kind === 'del' ? 'delInstrText' : 'instrText';
    const opening = `<w:${kind} w:id="33" w:author="${f19Author}">${f19Character('begin')}${f19Instruction(instruction)}${f19Character('separate')}</w:${kind}>`;
    const closing = `<w:${kind} w:id="34" w:author="${f19Author}">${f19Character('end')}</w:${kind}>`;
    return `<w:p>${opening}${f19TextRun('12')}${closing}</w:p>`;
  };
  const footer = (body: string) => ({
    'word/footer1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${f19Namespace}>${body}</w:ftr>`,
  });
  const cases = [
    ['reject', 'ins', 'body', split('ins'), {}] as const,
    ['reject', 'ins', 'footer', '<w:p/>', footer(split('ins'))] as const,
    ['accept', 'del', 'body', split('del'), {}] as const,
    ['accept', 'del', 'footer', '<w:p/>', footer(split('del'))] as const,
  ];
  for (const [action, kind, place, body, parts] of cases) {
    const fileName = `J1-${action}-${kind}-${place}.docx`;
    await writeSyntheticDocument(dir, fileName, body, parts);
    const opened = await hub.openDocument(fileName);
    const result = action === 'reject'
      ? await hub.rejectAllChanges(opened.docId, f19Author)
      : await hub.acceptAllChanges(opened.docId, f19Author);
    const count = 'rejectedCount' in result ? result.rejectedCount : result.acceptedCount;
    assert.equal(count, 2, `${action} ${kind} ${place}: ${result.decisionMessage}`);
    assert.equal(result.listedCount, 2, place);
    assert.deepEqual(result.unresolved, [], place);
    const part = place === 'footer' ? 'word/footer1.xml' : 'word/document.xml';
    const xml = await (await JSZip.loadAsync(fs.readFileSync(opened.model.workingPath))).file(part)!.async('string');
    assert.equal(xml.includes('fldChar'), false, place);
    assert.equal(xml.includes('instrText'), false, place);
    assert.match(xml, /<w:t[^>]*>12<\/w:t>/, place);
    await jWellFormed(opened.model.workingPath);
  }
});

test('J2 rejecting an inline content control leaves both identical controls', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const sdt = '<w:sdt><w:sdtContent><w:r><w:t>Data</w:t></w:r></w:sdtContent></w:sdt>';
  const body =
    `<w:p><w:r><w:t>Pierwszy </w:t></w:r><w:customXmlInsRangeStart w:id="1" w:author="${f19Author}"/>${sdt}<w:customXmlInsRangeEnd w:id="1"/></w:p>` +
    `<w:p>${sdt}<w:r><w:t> końcowa</w:t></w:r></w:p>`;
  await writeSyntheticDocument(dir, 'J2.docx', body);
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J2.docx');
  const [change] = opened.snapshot.trackedChanges;
  const rejected = await hub.resolveChange(opened.docId, change.changeId, 'reject');
  assert.equal(rejected.result.status, 'rejected');
  assert.equal(rejected.snapshot.anchors[0]?.visibleText, 'Pierwszy Data');
  assert.equal(rejected.snapshot.anchors[1]?.visibleText, 'Data końcowa');
  const edited = await hub.executeMcpTool('propose_edit', {
    docId: opened.docId, anchorId: 'p_002', oldText: 'końcowa', newText: 'finalna', reason: 'Zmiana',
  }) as { status: string };
  assert.equal(edited.status, 'applied');
  const xml = await (await JSZip.loadAsync(fs.readFileSync(opened.model.workingPath))).file('word/document.xml')!.async('string');
  assert.equal(xml.includes(sdt), true);
  assert.equal(xml.includes('finalna'), true);
});

testOnOoxml('J3 an edit inside an insertion that contains a link or a field is rejected and an adjacent edit keeps the markup', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const lawyer = 'r.pr. Jan Kowalski';
  const hub = new LexDocxHubService(dir, lawyer, pinnedEngine());
  const hyperlink = '<w:hyperlink w:anchor="cel"><w:r><w:t>Łącze</w:t></w:r></w:hyperlink>';
  const ownInsertion =
    `<w:p><w:r><w:t>Wstęp </w:t></w:r><w:ins w:id="1" w:author="${lawyer}"><w:r><w:t>Zobacz </w:t></w:r>${hyperlink}</w:ins></w:p>`;
  await writeSyntheticDocument(dir, 'J3-link.docx', ownInsertion);
  const opened = await hub.openDocument('J3-link.docx');
  const manual = await hub.applyManualEdit(opened.docId, 'p_001', 'Patrz Łącze');
  assert.deepEqual(manual.result, {
    status: 'rejected',
    reason: 'nie zastosowano: zakres edycji obejmuje hiperłącze/pole programu Word.',
  });
  const adjacent = await hub.applyManualEdit(opened.docId, 'p_001', 'Wprowadzenie Zobacz Łącze');
  assert.equal(adjacent.result.status, 'applied');
  const afterManual = await (await JSZip.loadAsync(fs.readFileSync(opened.model.workingPath))).file('word/document.xml')!.async('string');
  assert.equal(afterManual.includes(hyperlink), true);

  const fieldInsertion =
    '<w:p><w:ins w:id="1" w:author="Asystent"><w:r><w:t>Strona </w:t></w:r>' +
    '<w:fldSimple w:instr="PAGE"><w:r><w:t>7</w:t></w:r></w:fldSimple></w:ins></w:p>';
  await writeSyntheticDocument(dir, 'J3-field.docx', fieldInsertion);
  const fieldDoc = await hub.openDocument('J3-field.docx');
  const fieldXml = '<w:fldSimple w:instr="PAGE"><w:r><w:t>7</w:t></w:r></w:fldSimple>';
  const proposal = await hub.executeMcpTool('propose_edit', {
    docId: fieldDoc.docId, anchorId: 'p_001', oldText: 'Strona', newText: 'Karta', reason: 'Próba',
  }) as { status: string; reason?: string };
  assert.deepEqual(proposal, {
    status: 'rejected',
    reason: 'nie zastosowano: zakres edycji obejmuje hiperłącze/pole programu Word.',
  });
  const beside = await hub.executeMcpTool('propose_insert_paragraph', {
    docId: fieldDoc.docId, afterAnchorId: 'p_001', text: 'Dopisek.', reason: 'Uzupełnienie',
  }) as { status: string };
  assert.equal(beside.status, 'applied');
  const afterField = await (await JSZip.loadAsync(fs.readFileSync(fieldDoc.model.workingPath))).file('word/document.xml')!.async('string');
  assert.equal(afterField.includes(fieldXml), true);
});

test('J4 rejectAllChanges leaves the content control and can still reject the insertion inside it', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const body =
    `<w:customXmlInsRangeStart w:id="1" w:author="${f19Author}"/>` +
    '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent>' +
    `<w:p><w:r><w:t>Tytuł </w:t></w:r><w:ins w:id="2" w:author="${f19Author}"><w:r><w:t>dodany</w:t></w:r></w:ins></w:p>` +
    '</w:sdtContent></w:sdt><w:customXmlInsRangeEnd w:id="1"/>' +
    '<w:p><w:r><w:t>Zapis główny.</w:t></w:r></w:p>';
  await writeSyntheticDocument(dir, 'J4.docx', body);
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J4.docx');
  const result = await hub.rejectAllChanges(opened.docId, f19Author);
  assert.equal(result.rejectedCount, 1, result.decisionMessage);
  assert.equal(result.listedCount, 2);
  assert.equal(result.unresolved.length, 1);
  const xml = await (await JSZip.loadAsync(fs.readFileSync(opened.model.workingPath))).file('word/document.xml')!.async('string');
  assert.equal(xml.includes('customXmlInsRange'), true);
  assert.equal(xml.includes('<w:sdt'), true);
  assert.equal(xml.includes('dodany'), false);
  assert.match(xml, /Zapis główny\./);
  await jWellFormed(opened.model.workingPath);
});

testOnOoxml('J5 a newly written gpt-4 author is blocked after the original text token was removed', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'J5a.docx',
    '<w:p><w:r><w:t>Model GPT-4 użyty w fazie testów.</w:t></w:r></w:p>' +
    '<w:p><w:ins w:id="1" w:author="Asystent"><w:r><w:t>Dodany zapis</w:t></w:r></w:ins></w:p>');
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J5a.docx', 'draft');
  const edited = await hub.applyManualEdit(opened.docId, 'p_001', 'System użyty w fazie testów.');
  assert.equal(edited.result.status, 'applied');
  await hub.setWorkMode(opened.docId, 'review');
  await assert.rejects(() => hub.exportForClient(opened.docId, 'redline', 'gpt-4'), {
    message: 'Anulowano eksport. word/document.xml — identyfikator modelu „gpt-4” w danych autora zmiany, twórcy pliku albo autora ostatniej zmiany pliku, liczba wystąpień w eksporcie: 1, liczba wystąpień w otwartym oryginale: 0.',
  });
});

test('J5 a redline edit may keep GPT-4 and Asystent that the original paragraph already contained', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const original = 'Usługa GPT-4 za kwotę 1000 zł oraz Asystent prawny za 500 zł.';
  await writeSyntheticDocument(dir, 'J5b.docx', `<w:p><w:r><w:t>${original}</w:t></w:r></w:p>`);
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J5b.docx');
  const edited = await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: 'p_001',
    oldText: original,
    newText: 'Usługa GPT-4 za kwotę 2000 zł oraz Asystent prawny za 600 zł.',
    reason: 'Zmiana wynagrodzenia',
  }) as { status: string };
  assert.equal(edited.status, 'applied');
  const output = await hub.exportForClient(opened.docId, 'redline');
  assert.equal(output.leakAudit.passed, true);
});

test('J5 an unrelated edit does not treat a split-run original GPT-4 as a new model token', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'J5c.docx',
    '<w:p><w:r><w:t>Model GPT</w:t></w:r><w:r><w:t>-4</w:t></w:r><w:r><w:t> za 1000 zł.</w:t></w:r></w:p>');
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J5c.docx');
  const edited = await hub.executeMcpTool('propose_edit', {
    docId: opened.docId, anchorId: 'p_001', oldText: '1000', newText: '2000', reason: 'Zmiana kwoty',
  }) as { status: string };
  assert.equal(edited.status, 'applied');
  const output = await hub.exportForClient(opened.docId, 'redline');
  assert.equal(output.leakAudit.passed, true);
});

test('J6 rejecting one inserted content-control range removes nothing else', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const footer =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${f19Namespace}>` +
    `<w:customXmlInsRangeStart w:id="31" w:author="${f19Author}" w:date="2017-02-09T19:48:00Z"/>` +
    '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:customXmlInsRangeEnd w:id="31"/>' +
    `<w:p><w:ins w:id="33" w:author="${f19Author}">${f19Character('begin')}${f19Instruction()}${f19Character('separate')}</w:ins>` +
    `${f19TextRun('12')}<w:ins w:id="34" w:author="${f19Author}">${f19Character('end')}</w:ins></w:p>` +
    `<w:customXmlInsRangeStart w:id="35" w:author="${f19Author}"/></w:sdtContent></w:sdt>` +
    '<w:customXmlInsRangeEnd w:id="35"/><w:p/></w:ftr>';
  await writeSyntheticDocument(dir, 'J6.docx', '<w:p/>', { 'word/footer1.xml': footer });
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J6.docx');
  const start = opened.snapshot.trackedChanges.find((change) => change.changeId.endsWith(':w:customXmlInsRangeStart:31'));
  assert.ok(start);
  const before = opened.snapshot.trackedChanges.map((change) => change.changeId).sort();
  const single = await hub.resolveChange(opened.docId, start.changeId, 'reject');
  assert.equal(single.result.status, 'rejected');
  assert.equal(single.decision, undefined);
  assert.deepEqual(single.snapshot.trackedChanges.map((change) => change.changeId).sort(), before);
  const xml = await (await JSZip.loadAsync(fs.readFileSync(opened.model.originalPath))).file('word/footer1.xml')!.async('string');
  assert.match(xml, /<w:sdt>/);
  assert.match(xml, /customXmlInsRange/);
});

test('J8 one unresolved place or package part uses the singular label', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'J8-miejsce.docx', '<w:p/>', {
    'word/footer1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${f19Namespace}><w:p><w:ins w:id="1" w:author="${f19Author}">${f19Character('begin')}</w:ins><w:ins w:id="2" w:author="Inny Autor">${f19Character('end')}</w:ins></w:p></w:ftr>`,
  });
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J8-miejsce.docx');
  const rejected = await hub.rejectAllChanges(opened.docId, f19Author);
  assert.equal(rejected.decisionMessage, 'Liczba odrzuconych zmian: 0 z 1. Liczba nierozstrzygniętych zmian: 1. Miejsce: Stopka 1.');
  await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), (error: unknown) => {
    const message = error instanceof Error ? error.message : String(error);
    assert.equal(message.includes('Miejsca:'), false);
    assert.match(message, /Stopka 1/);
    return true;
  });

  const part = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:customXmlInsRangeStart w:id="1" w:author="Anna Nowak"/></w:settings>';
  await writeSyntheticDocument(dir, 'J8-czesc.docx', '<w:p><w:r><w:t>Umowa</w:t></w:r></w:p>', { 'word/settings.xml': part });
  const onePart = await hub.openDocument('J8-czesc.docx');
  await assert.rejects(() => hub.exportForClient(onePart.docId, 'clean'), {
    message: 'Eksport czysty (.final.docx) jest zablokowany. Liczba części pakietu z nierozstrzygniętą zmianą kontrolki treści: 1. Część: word/settings.xml. TropWord nie potrafi bezpiecznie rozstrzygnąć tej zmiany w tej części — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.',
  });
  await writeSyntheticDocument(dir, 'J8-czesci.docx', '<w:p><w:r><w:t>Umowa</w:t></w:r></w:p>', {
    'word/settings.xml': part,
    // Both the opening and the closing tag are renamed: since R4d a part that is not well-formed XML is refused first.
    'word/webSettings.xml': part.split('w:settings').join('w:webSettings'),
  });
  const twoParts = await hub.openDocument('J8-czesci.docx');
  await assert.rejects(() => hub.exportForClient(twoParts.docId, 'clean'), {
    message: 'Eksport czysty (.final.docx) jest zablokowany. Liczba części pakietu z nierozstrzygniętą zmianą kontrolki treści: 2. Części: word/settings.xml, word/webSettings.xml. TropWord nie potrafi bezpiecznie rozstrzygnąć tych zmian w tych częściach — otwórz plik w Wordzie, przyjmij lub odrzuć te zmiany i wczytaj plik ponownie.',
  });
});

test('J9 a custom XML move range stays in the footer when rejection is requested', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  for (const kind of ['MoveFrom', 'MoveTo'] as const) {
    const footer =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${f19Namespace}>` +
      `<w:customXml${kind}RangeStart w:id="5" w:author="${f19Author}"/>` +
      '<w:sdt><w:sdtContent><w:p><w:r><w:t>Tekst</w:t></w:r></w:p></w:sdtContent></w:sdt>' +
      `<w:customXml${kind}RangeEnd w:id="5"/></w:ftr>`;
    await writeSyntheticDocument(dir, `J9-${kind}.docx`, '<w:p/>', { 'word/footer1.xml': footer });
    const opened = await hub.openDocument(`J9-${kind}.docx`);
    const [change] = opened.snapshot.trackedChanges;
    assert.match(change.resolutionMessage ?? '', /przeniesiona kontrolka treści/, kind);
    const rejected = await hub.resolveChange(opened.docId, change.changeId, 'reject');
    assert.equal(rejected.result.status, 'rejected', kind);
    const xml = await (await JSZip.loadAsync(fs.readFileSync(opened.model.originalPath))).file('word/footer1.xml')!.async('string');
    assert.equal(xml.includes(`customXml${kind}Range`), true, kind);
    assert.match(xml, /Tekst/, kind);
  }
});

testOnOoxml('J10 result text left after rejecting a split field can be edited', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'J10.docx',
    `<w:p><w:ins w:id="3" w:author="${f19Author}">${f19Character('begin')}</w:ins>${f19Instruction()}${f19Character('separate')}${f19TextRun('8')}${f19Character('end')}</w:p>`);
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J10.docx');
  const [change] = opened.snapshot.trackedChanges;
  const rejected = await hub.resolveChange(opened.docId, change.changeId, 'reject');
  assert.equal(rejected.result.status, 'applied');
  const edited = await hub.executeMcpTool('propose_edit', {
    docId: opened.docId, anchorId: 'p_001', oldText: '8', newText: '9', reason: 'Korekta liczby',
  }) as { status: string; reason?: string };
  assert.equal(edited.status, 'applied', edited.reason);
  const xml = await (await JSZip.loadAsync(fs.readFileSync(opened.model.workingPath))).file('word/document.xml')!.async('string');
  assert.match(xml, /<w:t[^>]*>9<\/w:t>/);
  assert.equal(xml.includes('fldChar'), false);
});

test('J11 a paragraph inside a content control in a table cell gets an anchor', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const body =
    '<w:tbl><w:tr><w:tc><w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent>' +
    '<w:p><w:r><w:t>W komórce sdt</w:t></w:r></w:p>' +
    '</w:sdtContent></w:sdt></w:tc></w:tr></w:tbl>';
  await writeSyntheticDocument(dir, 'J11.docx', body);
  const { snapshot } = await new LexDocxHubService(dir, undefined, pinnedEngine()).openDocument('J11.docx');
  assert.equal(snapshot.anchors.length, 1);
  assert.equal(snapshot.anchors[0]?.visibleText, 'W komórce sdt');
  assert.equal(snapshot.anchors[0]?.anchorId, 'tbl_0.r_0.c_0.p_0');
});

testOnOoxml('J12 a manual edit rejects a line break with the same guidance as propose_edit', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'J12.docx', '<w:p><w:r><w:t>Akapit jeden.</w:t></w:r></w:p>');
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('J12.docx');
  const reason = 'nie zastosowano: zabroniony podział akapitu znakiem nowej linii. Nowy akapit wstaw osobno.';
  for (const text of ['Akapit\njeden.', 'Akapit\rjeden.', 'Akapit\r\njeden.']) {
    const result = await hub.applyManualEdit(opened.docId, 'p_001', text);
    assert.deepEqual(result.result, { status: 'rejected', reason }, JSON.stringify(text));
  }
  const xml = await (await JSZip.loadAsync(fs.readFileSync(opened.model.originalPath))).file('word/document.xml')!.async('string');
  assert.equal(xml.includes('\n'), false);
  assert.equal((await hub.openDocument('J12.docx')).snapshot.anchors[0]?.visibleText, 'Akapit jeden.');
});

test('J13 redline export keeps another author’s move-range rsid byte for byte', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const moveFrom = '<w:moveFromRangeStart w:id="40" w:name="m1" w:author="Anna Nowak" w:rsidR="00112233"/>' +
    '<w:moveFrom w:id="41" w:author="Anna Nowak"><w:r w:rsidDel="12345678"><w:delText>Przeniesiono</w:delText></w:r></w:moveFrom>' +
    '<w:moveFromRangeEnd w:id="40"/>';
  const moveTo = '<w:moveToRangeStart w:id="42" w:name="m1" w:author="Anna Nowak" w:rsidR="00445566"/>' +
    '<w:moveTo w:id="43" w:author="Anna Nowak"><w:r w:rsidR="87654321"><w:t>Przeniesiono</w:t></w:r></w:moveTo>' +
    '<w:moveToRangeEnd w:id="42"/>';
  const body = `<w:p><w:r><w:t>A </w:t></w:r>${moveFrom}<w:r><w:t> B</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>C </w:t></w:r>${moveTo}<w:r><w:t> D</w:t></w:r></w:p>`;
  await writeSyntheticDocument(dir, 'J13.docx', body);
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const { docId } = await hub.openDocument('J13.docx');
  const redline = await hub.exportForClient(docId, 'redline');
  const xml = await (await JSZip.loadAsync(fs.readFileSync(redline.outputPath))).file('word/document.xml')!.async('string');
  assert.equal(xml.includes('w:rsidR="00112233"'), true);
  assert.equal(xml.includes('w:rsidR="00445566"'), true);
  assert.equal(xml.includes('w:rsidDel="12345678"'), true);
  assert.equal(xml.includes('w:rsidR="87654321"'), true);
  await jWellFormed(redline.outputPath);
});

test('K1 a paired content-control move stays blocked and keeps both copies', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const clause = 'Przeniesiona klauzula';
  const control = (id: number) =>
    `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>${clause}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
  const pair =
    `<w:customXmlMoveFromRangeStart w:id="10" w:author="${f19Author}"/>${control(10)}<w:customXmlMoveFromRangeEnd w:id="10"/>` +
    '<w:p><w:r><w:t>Środek</w:t></w:r></w:p>' +
    `<w:customXmlMoveToRangeStart w:id="11" w:author="${f19Author}"/>${control(11)}<w:customXmlMoveToRangeEnd w:id="11"/>`;
  const places = [
    { name: 'treść', file: 'K1-tresc.docx', part: 'word/document.xml', body: pair, parts: {} },
    {
      name: 'stopka',
      file: 'K1-stopka.docx',
      part: 'word/footer1.xml',
      body: '<w:p><w:r><w:t>Umowa</w:t></w:r></w:p>',
      parts: { 'word/footer1.xml': `<w:ftr ${f19Namespace}>${pair}</w:ftr>` },
    },
  ];
  for (const place of places) {
    for (const action of ['accept', 'reject'] as const) {
      const fileName = place.file.replace('.docx', `-${action}.docx`);
      await writeSyntheticDocument(dir, fileName, place.body, place.parts as Record<string, string>);
      const opened = await hub.openDocument(fileName);
      const result = action === 'accept'
        ? await hub.acceptAllChanges(opened.docId, f19Author)
        : await hub.rejectAllChanges(opened.docId, f19Author);
      assert.equal(result.unresolved.length, 2, `${place.name} ${action}`);
      const xml = await f19cPartXml(opened.model.originalPath, place.part);
      assert.equal(xml.split(clause).length - 1, 2, `${place.name} ${action}`);
      assert.match(xml, /customXmlMoveFromRange/, `${place.name} ${action}`);
      assert.match(xml, /customXmlMoveToRange/, `${place.name} ${action}`);
      assert.equal(xml.indexOf(clause) < xml.indexOf('Środek'), true, `${place.name} ${action}`);
    }
  }
});

test('K2 clean export blocks a content control deleted by the lawyer or the assistant', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const deleted = 'Usunięta przez prawnika';
  const control = (id: number, text: string) =>
    `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
  const range = (kind: 'Del' | 'MoveFrom', id: number, author: string, text: string) =>
    `<w:customXml${kind}RangeStart w:id="${id}" w:author="${author}"/>${control(id, text)}<w:customXml${kind}RangeEnd w:id="${id}"/>`;
  const cases = [
    { file: 'K2-prawnik.docx', author: 'Autor Testowy', kind: 'Del' as const, lawyer: 'Autor Testowy' },
    { file: 'K2-asystent.docx', author: 'Asystent', kind: 'MoveFrom' as const, lawyer: 'r.pr. Jan Kowalski' },
  ];
  for (const item of cases) {
    await writeSyntheticDocument(dir, item.file,
      `${range(item.kind, 20, item.author, deleted)}<w:p><w:r><w:t>Zostaje</w:t></w:r></w:p>`);
    const hub = new LexDocxHubService(dir, item.lawyer, pinnedEngine());
    const opened = await hub.openDocument(item.file);
    const label = item.kind === 'Del' ? 'usunięta kontrolka treści' : 'przeniesiona kontrolka treści';
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), new RegExp(label));
    assert.equal(fs.existsSync(path.join(dir, item.file.replace('.docx', '.final.docx'))), false, item.file);
    const xml = await f19cPartXml(opened.model.originalPath, 'word/document.xml');
    assert.match(xml, new RegExp(deleted), item.file);
    assert.match(xml, /Zostaje/, item.file);
    assert.match(xml, /customXml(?:Del|MoveFrom)Range/, item.file);
  }
});

test('K3 a deleted content control that fills a container stays blocked, and a partial range stays blocked', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const only = (id: number) =>
    `<w:customXmlDelRangeStart w:id="${id}" w:author="${f19Author}"/>` +
    `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Jedyna</w:t></w:r></w:p></w:sdtContent></w:sdt>` +
    `<w:customXmlDelRangeEnd w:id="${id}"/>`;
  const cell = `<w:tbl><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr>${only(30)}</w:tc></w:tr></w:tbl><w:p><w:r><w:t>Dalej</w:t></w:r></w:p>`;
  const places = [
    { name: 'komórka', file: 'K3-komorka.docx', part: 'word/document.xml', body: cell, parts: {}, pattern: /<w:tcPr><w:shd w:val="clear" w:fill="FF0000"\/><\/w:tcPr>\s*<w:p[\s>/]/ },
    { name: 'treść', file: 'K3-tresc.docx', part: 'word/document.xml', body: only(31), parts: {}, pattern: /<w:body>\s*<w:p[\s>/]/ },
    { name: 'nagłówek', file: 'K3-naglowek.docx', part: 'word/header1.xml', body: '<w:p/>', parts: { 'word/header1.xml': `<w:hdr ${f19Namespace}>${only(32)}</w:hdr>` }, pattern: /<w:hdr\b[^>]*>\s*<w:p[\s>/]/ },
    { name: 'stopka', file: 'K3-stopka.docx', part: 'word/footer1.xml', body: '<w:p/>', parts: { 'word/footer1.xml': `<w:ftr ${f19Namespace}>${only(33)}</w:ftr>` }, pattern: /<w:ftr\b[^>]*>\s*<w:p[\s>/]/ },
    { name: 'przypis', file: 'K3-przypis.docx', part: 'word/footnotes.xml', body: '<w:p/>', parts: { 'word/footnotes.xml': `<w:footnotes ${f19Namespace}><w:footnote w:id="2">${only(34)}</w:footnote></w:footnotes>` }, pattern: /<w:footnote\b[^>]*>\s*<w:p[\s>/]/ },
    { name: 'przypis końcowy', file: 'K3-koncowy.docx', part: 'word/endnotes.xml', body: '<w:p/>', parts: { 'word/endnotes.xml': `<w:endnotes ${f19Namespace}><w:endnote w:id="2">${only(35)}</w:endnote></w:endnotes>` }, pattern: /<w:endnote\b[^>]*>\s*<w:p[\s>/]/ },
  ];
  for (const place of places) {
    await writeSyntheticDocument(dir, place.file, place.body, place.parts as Record<string, string>);
    const opened = await hub.openDocument(place.file);
    const accepted = await hub.acceptAllChanges(opened.docId, f19Author);
    assert.equal(accepted.acceptedCount, 0, place.name);
    assert.ok(accepted.unresolved.length >= 1, place.name);
    const xml = await f19cPartXml(opened.model.originalPath, place.part);
    assert.match(xml, /Jedyna/, place.name);
    assert.match(xml, /customXmlDelRange/, place.name);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), /usunięta kontrolka treści/);
  }

  const partial =
    `<w:customXmlDelRangeStart w:id="43" w:author="${f19Author}"/>` +
    '<w:sdt><w:sdtPr><w:id w:val="43"/></w:sdtPr><w:sdtContent>' +
    '<w:p><w:r><w:t>Akapit 1</w:t></w:r><w:customXmlDelRangeEnd w:id="43"/></w:p>' +
    '<w:p><w:r><w:t>Akapit 2 poza zakresem</w:t></w:r></w:p>' +
    '</w:sdtContent></w:sdt><w:p><w:r><w:t>Zostaje</w:t></w:r></w:p>';
  await writeSyntheticDocument(dir, 'K3-czesciowy.docx', partial);
  const opened = await hub.openDocument('K3-czesciowy.docx');
  const change = opened.snapshot.trackedChanges.find((item) => item.changeId.includes('customXmlDelRange'));
  assert.ok(change?.resolutionMessage);
  assert.match(change.resolutionMessage, new RegExp(change.locationLabel));
  assert.match(change.resolutionMessage, /kontrolka treści/);
  const result = await hub.acceptAllChanges(opened.docId, f19Author);
  assert.ok(result.unresolved.length >= 1);
  assert.equal(fs.existsSync(opened.model.workingPath), false);
  const xml = await f19cPartXml(opened.model.originalPath, 'word/document.xml');
  assert.match(xml, /Akapit 2 poza zakresem/);
  assert.match(xml, /Akapit 1/);

  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const document = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body>${body}</w:body></w:document>`;
  const packed = async (parts: Record<string, string>) => {
    const zip = new JSZip();
    for (const [name, contents] of Object.entries(parts)) zip.file(name, contents);
    return (await withPackageSkeleton(zip)).generateAsync({ type: 'uint8array' });
  };
  const emptyCell = await packed({
    'word/document.xml': document('<w:tbl><w:tr><w:tc><w:tcPr><w:shd w:val="clear"/></w:tcPr></w:tc></w:tr></w:tbl><w:p/>'),
  });
  await assert.rejects(() => assertWellFormedDocxXml(emptyCell), /komórka tabeli nie zawiera akapitu/i);
  const tableOnly = await packed({
    'word/document.xml': document('<w:tbl><w:tr><w:tc><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl><w:p/>'),
  });
  await assert.rejects(() => assertWellFormedDocxXml(tableOnly), /tabelą nie ma akapitu/i);
  const withParagraph = await packed({
    'word/document.xml': document('<w:tbl><w:tr><w:tc><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl><w:p/>'),
  });
  await assertWellFormedDocxXml(withParagraph);
  for (const [part, xml] of [
    ['word/footnotes.xml', `<w:footnotes ${ns}><w:footnote w:id="1"><w:p/></w:footnote><w:footnote w:id="2"></w:footnote></w:footnotes>`],
    ['word/endnotes.xml', `<w:endnotes ${ns}><w:endnote w:id="2"></w:endnote></w:endnotes>`],
    ['word/header1.xml', `<w:hdr ${ns}></w:hdr>`],
    ['word/footer1.xml', `<w:ftr ${ns}></w:ftr>`],
  ] as const) {
    const buffer = await packed({ 'word/document.xml': document('<w:p/>'), [part]: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${xml}` });
    await assertWellFormedDocxXml(buffer);
  }
});

test('K4 a redline edit of 1000 does not block a model name split across runs', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const cases = [
    ['K4-gpt.docx', '<w:p><w:r><w:t>Model GPT</w:t></w:r><w:r><w:t>-4</w:t></w:r><w:r><w:t> za 1000 zł.</w:t></w:r></w:p>'],
    ['K4-asystent.docx', '<w:p><w:r><w:t>Asys</w:t></w:r><w:r><w:t>tent</w:t></w:r><w:r><w:t> prawny za 1000 zł.</w:t></w:r></w:p>'],
  ] as const;
  for (const [file, body] of cases) {
    await writeSyntheticDocument(dir, file, body);
    const opened = await hub.openDocument(file);
    const edited = await hub.executeMcpTool('propose_edit', {
      docId: opened.docId, anchorId: 'p_001', oldText: '1000', newText: '2000', reason: 'Zmiana kwoty',
    }) as { status: string; reason?: string };
    assert.equal(edited.status, 'applied', edited.reason);
    const output = await hub.exportForClient(opened.docId, 'redline');
    assert.equal(output.leakAudit.passed, true, file);
  }
});

test('K5 export keeps a title, subject and keywords that say Asystent', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const core = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    '<dc:title>Asystent</dc:title><dc:subject>Asystent</dc:subject><cp:keywords>Asystent</cp:keywords>' +
    '<dc:creator>Jan Kowalski</dc:creator><cp:lastModifiedBy>Jan Kowalski</cp:lastModifiedBy></cp:coreProperties>';
  await writeSyntheticDocument(dir, 'K5.docx', '<w:p><w:r><w:t>Treść</w:t></w:r></w:p>', { 'docProps/core.xml': core });
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const { docId } = await hub.openDocument('K5.docx');
  const output = await hub.exportForClient(docId, 'redline', 'Autor Testowy');
  const exported = await (await JSZip.loadAsync(fs.readFileSync(output.outputPath))).file('docProps/core.xml')!.async('string');
  assert.match(exported, /<dc:title>Asystent<\/dc:title>/);
  assert.match(exported, /<dc:subject>Asystent<\/dc:subject>/);
  assert.match(exported, /<cp:keywords>Asystent<\/cp:keywords>/);
  assert.match(exported, /<dc:creator>Jan Kowalski<\/dc:creator>/);
  assert.match(exported, /<cp:lastModifiedBy>Jan Kowalski<\/cp:lastModifiedBy>/);
});

test('K6 redline export keeps another author move bytes and strips other rsids', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const moveFrom = '<w:moveFromRangeStart w:id="40" w:name="przeniesienie" w:author="Anna Nowak" w:rsidR="00112233"/>' +
    '<w:moveFrom w:id="41" w:author="Anna Nowak"><w:r w:rsidDel="12345678"><w:delText>Przeniesiono</w:delText></w:r></w:moveFrom>' +
    '<w:moveFromRangeEnd w:id="40"/>';
  const moveTo = '<w:moveToRangeStart w:id="42" w:name="przeniesienie" w:author="Anna Nowak" w:rsidR="00445566"/>' +
    '<w:moveTo w:id="43" w:author="Anna Nowak"><w:r w:rsidR="87654321"><w:t>Przeniesiono</w:t></w:r></w:moveTo>' +
    '<w:moveToRangeEnd w:id="42"/>';
  const plain = '<w:r w:rsidR="ABCDEF01"><w:t>Zwykły</w:t></w:r>';
  await writeSyntheticDocument(dir, 'K6.docx', `<w:p>${plain}${moveFrom}</w:p><w:p>${moveTo}${plain}</w:p>`, {
    'word/settings.xml': `<w:settings ${f19Namespace}><w:rsids><w:rsid w:val="00ABCDEF"/></w:rsids></w:settings>`,
  });
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const { docId } = await hub.openDocument('K6.docx');
  const redline = await hub.exportForClient(docId, 'redline');
  const zip = await JSZip.loadAsync(fs.readFileSync(redline.outputPath));
  const xml = await zip.file('word/document.xml')!.async('string');
  assert.equal(xml.includes(moveFrom), true);
  assert.equal(xml.includes(moveTo), true);
  assert.equal(xml.includes('w:rsidR="ABCDEF01"'), false);
  assert.equal(/w:rsid/i.test(await zip.file('word/settings.xml')!.async('string')), false);
  const adr = fs.readFileSync(new URL('../../docs/ADR-002-rsid.md', import.meta.url), 'utf8');
  assert.match(adr, /G2 preserves foreign moves[\s\S]*nie wykonuje eksportu/);
  assert.match(adr, /K6 redline export keeps another author move bytes and strips other rsids/);
  assert.doesNotMatch(adr, /gdy eksport nie zachowuje cudzej rewizji/);
});

testOnOoxml('K7 a blocked content control is explained once, in plain Polish, and a deletion shows the old text', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const sentence = 'Zmiana w miejscu Nagłówek 1 (usunięta kontrolka treści) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.';
  const header = `<w:hdr ${f19Namespace}><w:customXmlDelRangeStart w:id="1" w:author="${f19Author}"/><w:p><w:r><w:t>Nagłówek</w:t></w:r></w:p><w:customXmlDelRangeEnd w:id="1"/></w:hdr>`;
  await writeSyntheticDocument(dir, 'K7-naglowek.docx', '<w:p><w:r><w:t>Umowa</w:t></w:r></w:p>', { 'word/header1.xml': header });
  const opened = await hub.openDocument('K7-naglowek.docx');
  const change = opened.snapshot.trackedChanges.find((item) => item.changeId.includes('customXmlDelRange'));
  assert.equal(change?.resolutionMessage, sentence);
  assert.doesNotMatch(change?.resolutionMessage ?? '', /w:[A-Za-z]/);
  const resolved = await hub.resolveChange(opened.docId, change!.changeId, 'accept');
  assert.equal(resolved.decisionMessage, sentence);
  assert.equal(resolved.decisionMessage.includes('Miejsce zmiany'), false);

  const control = (kind: 'Del' | 'MoveFrom') =>
    `<w:customXml${kind}RangeStart w:id="8" w:author="${f19Author}"/>` +
    '<w:sdt><w:sdtContent><w:p><w:r><w:t>Usuwana klauzula</w:t></w:r></w:p></w:sdtContent></w:sdt>' +
    `<w:customXml${kind}RangeEnd w:id="8"/>`;
  for (const kind of ['Del', 'MoveFrom'] as const) {
    await writeSyntheticDocument(dir, `K7-${kind}.docx`, `${control(kind)}<w:p><w:r><w:t>Zostaje</w:t></w:r></w:p>`);
    const doc = await hub.openDocument(`K7-${kind}.docx`);
    const summary = doc.snapshot.trackedChanges.find((item) => item.changeId.includes(`customXml${kind}Range`));
    assert.equal(summary?.oldText, 'Usuwana klauzula', kind);
    assert.equal(summary?.newText, '', kind);
  }

  const glossary = `<w:glossaryDocument ${f19Namespace}><w:docParts><w:docPart><w:docPartBody><w:customXmlDelRangeStart w:id="70" w:author="${f19Author}"/><w:p/><w:customXmlDelRangeEnd w:id="70"/></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`;
  await writeSyntheticDocument(dir, 'K7-glosariusz.docx', '<w:p><w:r><w:t>Umowa</w:t></w:r></w:p>', {
    'word/glossary/document.xml': glossary,
  });
  const glossaryDoc = await hub.openDocument('K7-glosariusz.docx');
  await assert.rejects(() => hub.exportForClient(glossaryDoc.docId, 'clean'), {
    message: 'Eksport czysty (.final.docx) jest zablokowany. Liczba części pakietu z nierozstrzygniętą zmianą kontrolki treści: 1. Część: word/glossary/document.xml. TropWord nie potrafi bezpiecznie rozstrzygnąć tej zmiany w tej części — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.',
  });
});

function l1Blocked(location: string, kind: string) {
  return `Zmiana w miejscu ${location} (${kind}) blokuje plik .final.docx, bo TropWord nie rozstrzyga takich zmian — otwórz plik w Wordzie, przyjmij lub odrzuć tę zmianę i wczytaj plik ponownie.`;
}

function l1Sdt(id: number, inner: string) {
  return `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
}

function l1Paragraph(text: string) {
  return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

function l1Range(kind: string, id: number, inner: string, author?: string) {
  const authorAttr = author === undefined ? '' : ` w:author="${author}"`;
  return `<w:customXml${kind}RangeStart w:id="${id}"${authorAttr}/>${inner}<w:customXml${kind}RangeEnd w:id="${id}"/>`;
}

function l1EffectiveBytes(originalPath: string, workingPath: string) {
  return fs.readFileSync(fs.existsSync(workingPath) ? workingPath : originalPath);
}

testOnOoxml('L1 accepts every change in the real footer content-control pattern', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'Stopka.docx', '<w:p/>', {
    'word/footer1.xml': `<w:ftr ${f19Namespace}>${f19cInsertedControl}</w:ftr>`,
  });
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const opened = await hub.openDocument('Stopka.docx');
  assert.equal(opened.snapshot.trackedChanges.length, 5);
  const accepted = await hub.acceptAllChanges(opened.docId, f19Author);
  assert.equal(accepted.acceptedCount, 5);
  assert.equal(accepted.listedCount, 5);
  assert.deepEqual(accepted.unresolved, []);
  const output = await hub.exportForClient(opened.docId, 'clean');
  await f19cAssertWellFormed(output.outputPath);
  const xml = await f19cPartXml(output.outputPath, 'word/footer1.xml');
  assert.match(xml, /<w:sdt>/);
  assert.match(xml, /<w:t>12<\/w:t>/);
  assert.doesNotMatch(xml, /customXmlInsRange|<w:ins\b/);
  assert.deepEqual([...xml.matchAll(/w:fldCharType="([^"]+)"/g)].map((match) => match[1]), ['begin', 'separate', 'end']);
});

testOnOoxml('L1 accepting an inserted control keeps anchors and sibling paragraph bytes', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const cellControl = l1Range('Ins', 1, l1Sdt(1, l1Paragraph('Komórka A')), f19Author);
  const cell = `<w:tbl><w:tr><w:tc>${cellControl}${l1Paragraph('Komórka B')}</w:tc></w:tr></w:tbl>${l1Paragraph('Po tabeli')}`;
  await writeSyntheticDocument(dir, 'Komorka.docx', cell);
  const cellDoc = await hub.openDocument('Komorka.docx');
  const cellChange = cellDoc.snapshot.trackedChanges.find((change) => change.changeId.includes('customXmlInsRange'));
  assert.ok(cellChange);
  assert.deepEqual((cellChange as { unsupportedActions?: string[] }).unsupportedActions, ['reject']);
  const cellAccepted = await hub.resolveChange(cellDoc.docId, cellChange.changeId, 'accept');
  assert.equal(cellAccepted.result.status, 'applied');
  const cellFresh = await new LexDocxHubService(dir, undefined, pinnedEngine()).openDocument('Komorka.docx');
  assert.deepEqual(
    cellFresh.snapshot.anchors.map((anchor) => [anchor.anchorId, anchor.visibleText]),
    cellAccepted.snapshot.anchors.map((anchor) => [anchor.anchorId, anchor.visibleText]),
  );
  const cellBefore = await f19cPartXml(cellDoc.model.workingPath, 'word/document.xml');
  const cellEdit = await hub.executeMcpTool('propose_edit', {
    docId: cellDoc.docId, anchorId: 'tbl_0.r_0.c_0.p_1', oldText: 'Komórka B', newText: 'Komórka Z', reason: 'Korekta',
  }) as { status: string; reason?: string };
  assert.equal(cellEdit.status, 'applied', cellEdit.reason);
  const cellAfter = await f19cPartXml(cellDoc.model.workingPath, 'word/document.xml');
  const withoutCell = (xml: string, text: string) => xml.replace(
    new RegExp(`<w:p\\b[^>]*>(?:(?!<w:p\\b)[\\s\\S])*${text}(?:(?!</w:p>)[\\s\\S])*</w:p>`),
    '',
  );
  assert.equal(withoutCell(cellAfter, 'Komórka Z'), withoutCell(cellBefore, 'Komórka B'));
  assert.match(cellAfter, /<w:t[^>]*>Komórka Z<\/w:t>/);
  assert.doesNotMatch(cellAfter, /customXmlInsRange/);
  assert.equal(cellAfter.includes('<w:t>Komórka A</w:t>'), true);

  const inline = l1Sdt(2, '<w:r><w:t>Data</w:t></w:r>');
  const paragraph =
    `<w:p><w:r><w:t>Przed </w:t></w:r>${l1Range('Ins', 2, inline, f19Author)}<w:r><w:t> oraz </w:t></w:r>${inline}<w:r><w:t> koniec</w:t></w:r></w:p>` +
    l1Paragraph('Sąsiedni');
  await writeSyntheticDocument(dir, 'Akapit.docx', paragraph);
  const paragraphDoc = await hub.openDocument('Akapit.docx');
  const paragraphChange = paragraphDoc.snapshot.trackedChanges[0];
  const paragraphAccepted = await hub.resolveChange(paragraphDoc.docId, paragraphChange.changeId, 'accept');
  assert.equal(paragraphAccepted.result.status, 'applied');
  const paragraphFresh = await new LexDocxHubService(dir, undefined, pinnedEngine()).openDocument('Akapit.docx');
  assert.deepEqual(
    paragraphFresh.snapshot.anchors.map((anchor) => [anchor.anchorId, anchor.visibleText]),
    paragraphAccepted.snapshot.anchors.map((anchor) => [anchor.anchorId, anchor.visibleText]),
  );
  const paragraphBefore = await f19cPartXml(paragraphDoc.model.workingPath, 'word/document.xml');
  const paragraphEdit = await hub.executeMcpTool('propose_edit', {
    docId: paragraphDoc.docId, anchorId: 'p_002', oldText: 'Sąsiedni', newText: 'Zmieniony', reason: 'Korekta',
  }) as { status: string; reason?: string };
  assert.equal(paragraphEdit.status, 'applied', paragraphEdit.reason);
  const paragraphAfter = await f19cPartXml(paragraphDoc.model.workingPath, 'word/document.xml');
  const withoutSibling = (xml: string, text: string) => xml.replace(
    new RegExp(`<w:p\\b[^>]*>(?:(?!<w:p\\b)[\\s\\S])*${text}(?:(?!</w:p>)[\\s\\S])*</w:p>`),
    '',
  );
  assert.equal(withoutSibling(paragraphAfter, 'Zmieniony'), withoutSibling(paragraphBefore, 'Sąsiedni'));
  assert.match(paragraphAfter, /Zmieniony/);
  assert.equal(paragraphAfter.split(inline).length - 1, 2);
});

test('L1 blocks deletion, move and rejection of a content control', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const control = (id: number, text: string) => l1Sdt(id, l1Paragraph(text));
  const cases = [
    ['Del', 'accept', 'usunięta kontrolka treści', 'Autor Testowy', 'Del-wlasna.docx'],
    ['Del', 'reject', 'usunięta kontrolka treści', 'Asystent', 'Del-asystent.docx'],
    ['MoveFrom', 'accept', 'przeniesiona kontrolka treści', f19Author, 'Move-zrodlo.docx'],
    ['MoveTo', 'reject', 'przeniesiona kontrolka treści', f19Author, 'Move-cel.docx'],
    ['Ins', 'reject', '', f19Author, 'Ins-odrzucenie.docx'],
  ] as const;
  for (const [kind, action, label, author, fileName] of cases) {
    const body = `${l1Range(kind, 4, control(4, 'Klauzula'), author)}${l1Paragraph('Zostaje')}`;
    await writeSyntheticDocument(dir, fileName, body);
    const opened = await hub.openDocument(fileName);
    const change = opened.snapshot.trackedChanges.find((item) => item.changeId.includes(`customXml${kind}Range`));
    assert.ok(change, fileName);
    const before = l1EffectiveBytes(opened.model.originalPath, opened.model.workingPath);
    if (kind === 'Ins') {
      assert.equal(change.resolutionMessage, undefined, fileName);
      assert.deepEqual((change as { unsupportedActions?: string[] }).unsupportedActions, ['reject'], fileName);
    } else {
      assert.equal(change.resolutionMessage, l1Blocked(change.locationLabel, label), fileName);
    }
    const result = await hub.resolveChange(opened.docId, change.changeId, action);
    assert.equal(result.result.status, 'rejected', fileName);
    assert.deepEqual(l1EffectiveBytes(opened.model.originalPath, opened.model.workingPath), before, fileName);
    const xml = await f19cPartXml(opened.model.originalPath, 'word/document.xml');
    assert.match(xml, /Klauzula/, fileName);
    assert.match(xml, /<w:sdt>/, fileName);
    await assert.rejects(() => hub.exportForClient(opened.docId, 'clean'), (error: unknown) => {
      const message = error instanceof Error ? error.message : String(error);
      if (kind === 'Ins') {
        assert.match(message, /otwarte zmiany innych autorów/, fileName);
      } else {
        assert.equal(message, humanizeLawyerMessage(change.resolutionMessage ?? '', opened.snapshot.anchors.map((anchor) => anchor.anchorId)), fileName);
      }
      return true;
    });
    assert.equal(fs.existsSync(path.join(dir, fileName.replace('.docx', '.final.docx'))), false, fileName);
    const afterExport = await f19cPartXml(opened.model.originalPath, 'word/document.xml');
    assert.match(afterExport, /Klauzula/, fileName);
    assert.match(afterExport, new RegExp(`customXml${kind}Range`), fileName);
  }

  const pair =
    `${l1Range('MoveFrom', 10, control(10, 'Przeniesiona'), f19Author)}${l1Paragraph('Środek')}` +
    l1Range('MoveTo', 11, control(11, 'Przeniesiona'), f19Author);
  await writeSyntheticDocument(dir, 'Para.docx', pair);
  const paired = await hub.openDocument('Para.docx');
  const pairedBefore = l1EffectiveBytes(paired.model.originalPath, paired.model.workingPath);
  const pairedResult = await hub.acceptAllChanges(paired.docId, f19Author);
  assert.equal(pairedResult.acceptedCount, 0);
  assert.equal(pairedResult.unresolved.length, 2);
  assert.deepEqual(l1EffectiveBytes(paired.model.originalPath, paired.model.workingPath), pairedBefore);
  assert.equal((await f19cPartXml(paired.model.originalPath, 'word/document.xml')).split('Przeniesiona').length - 1, 2);

  const unpaired =
    `${l1Range('MoveFrom', 12, control(12, 'JedynaKopia'), f19Author)}${l1Paragraph('Reszta')}`;
  await writeSyntheticDocument(dir, 'Bez-pary.docx', unpaired);
  const loose = await hub.openDocument('Bez-pary.docx');
  assert.equal(
    loose.snapshot.trackedChanges[0]?.resolutionMessage,
    l1Blocked(loose.snapshot.trackedChanges[0]?.locationLabel ?? '', 'przeniesiona kontrolka treści'),
  );
  const looseResult = await hub.acceptAllChanges(loose.docId, f19Author);
  assert.equal(looseResult.acceptedCount, 0);
  assert.match(await f19cPartXml(loose.model.originalPath, 'word/document.xml'), /JedynaKopia/);

  await writeSyntheticDocument(dir, 'Bez-autora.docx', `${l1Range('Del', 13, control(13, 'AuthorlessDel'))}${l1Paragraph('Keep')}`);
  const missing = await hub.openDocument('Bez-autora.docx');
  assert.equal(missing.snapshot.trackedChanges[0]?.author, 'Nieznany');
  assert.equal(
    missing.snapshot.trackedChanges[0]?.resolutionMessage,
    l1Blocked(missing.snapshot.trackedChanges[0]?.locationLabel ?? '', 'usunięta kontrolka treści'),
  );
  await assert.rejects(() => hub.exportForClient(missing.docId, 'clean'), {
    message: humanizeLawyerMessage(missing.snapshot.trackedChanges[0]?.resolutionMessage ?? '', missing.snapshot.anchors.map((anchor) => anchor.anchorId)),
  });
  assert.match(await f19cPartXml(missing.model.originalPath, 'word/document.xml'), /AuthorlessDel/);
});

test('L1 adversarial content-control inputs stay blocked or keep every copy', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const ghost =
    '<w:tbl><w:tr><w:tc>' +
    l1Range('Del', 1, l1Sdt(10, l1Paragraph('Usunięty w komórce')), f19Author) +
    l1Paragraph('Pozostaje w komórce') +
    '</w:tc></w:tr></w:tbl>';
  await writeSyntheticDocument(dir, 'Duch.docx', ghost);
  const ghostDoc = await hub.openDocument('Duch.docx');
  const ghostBefore = l1EffectiveBytes(ghostDoc.model.originalPath, ghostDoc.model.workingPath);
  const ghostResult = await hub.acceptAllChanges(ghostDoc.docId, f19Author);
  assert.equal(ghostResult.acceptedCount, 0);
  assert.deepEqual(l1EffectiveBytes(ghostDoc.model.originalPath, ghostDoc.model.workingPath), ghostBefore);
  const ghostEdit = await hub.executeMcpTool('propose_edit', {
    docId: ghostDoc.docId, anchorId: 'tbl_0.r_0.c_0.p_1', oldText: 'Pozostaje', newText: 'ZMIENIONE', reason: 'Korekta',
  }) as { status: string; reason?: string };
  assert.equal(ghostEdit.status, 'applied', ghostEdit.reason);
  const ghostXml = await f19cPartXml(ghostDoc.model.workingPath, 'word/document.xml');
  assert.match(ghostXml, /Usunięty w komórce/);
  assert.match(ghostXml, /ZMIENIONE/);
  assert.match(ghostXml, /customXmlDelRange/);

  const same = l1Sdt(2, '<w:r><w:t>Data</w:t></w:r>');
  const sameBody =
    `<w:p>${l1Range('Ins', 1, same, f19Author)}<w:r><w:t> oraz </w:t></w:r>${same}<w:r><w:t> koniec</w:t></w:r></w:p>`;
  await writeSyntheticDocument(dir, 'Ta-sama.docx', sameBody);
  const sameDoc = await hub.openDocument('Ta-sama.docx');
  const sameBefore = l1EffectiveBytes(sameDoc.model.originalPath, sameDoc.model.workingPath);
  const sameRejected = await hub.resolveChange(sameDoc.docId, sameDoc.snapshot.trackedChanges[0].changeId, 'reject');
  assert.equal(sameRejected.result.status, 'rejected');
  assert.deepEqual(l1EffectiveBytes(sameDoc.model.originalPath, sameDoc.model.workingPath), sameBefore);
  assert.equal((await f19cPartXml(sameDoc.model.originalPath, 'word/document.xml')).split(same).length - 1, 2);

  const mixed =
    '<w:customXmlInsRangeStart w:id="31" w:author="Anna Nowak"/>' +
    '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:customXmlInsRangeEnd w:id="31"/>' +
    l1Paragraph('Kontrolka mieszana') +
    '<w:customXmlInsRangeStart w:id="35" w:author="Ewa Lis"/></w:sdtContent></w:sdt>' +
    `<w:customXmlInsRangeEnd w:id="35"/>${l1Paragraph('Zostaje')}`;
  await writeSyntheticDocument(dir, 'Mieszana.docx', mixed);
  const mixedDoc = await hub.openDocument('Mieszana.docx');
  const mixedAccepted = await hub.acceptAllChanges(mixedDoc.docId, f19Author);
  const mixedPath = fs.existsSync(mixedDoc.model.workingPath) ? mixedDoc.model.workingPath : mixedDoc.model.originalPath;
  const mixedXml = await f19cPartXml(mixedPath, 'word/document.xml');
  assert.equal(mixedAccepted.snapshot.trackedChanges.some((change) => change.author === 'Ewa Lis'), true);
  assert.match(mixedXml, /Ewa Lis/);
  assert.match(mixedXml, /Kontrolka mieszana/);
  assert.match(mixedXml, /<w:sdt>/);
});

function l2OfficePackage(
  body: string,
  extras: Array<{ part: string; xml: string; contentType: string; relType: string; relId: string; target: string; reference?: string }>,
) {
  const references = extras.flatMap((extra) => extra.reference ? [extra.reference] : []).join('');
  const document = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<w:body>${body}<w:sectPr>${references}</w:sectPr></w:body></w:document>`;
  const overrides = extras.map((extra) =>
    `<Override PartName="/${extra.part}" ContentType="${extra.contentType}"/>`).join('');
  const relationships = extras.map((extra) =>
    `<Relationship Id="${extra.relId}" Type="${extra.relType}" Target="${extra.target}"/>`).join('');
  const parts: Record<string, string> = {
    'word/document.xml': document,
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      `${overrides}</Types>`,
    '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
    'word/_rels/document.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`,
  };
  for (const extra of extras) parts[extra.part] = extra.xml;
  return parts;
}

testOnOoxml('L2 valid headers, notes and alternate-content cells open, save and export', { timeout: 900_000 }, async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const body = '<w:p><w:r><w:t>Treść</w:t></w:r></w:p>';
  const table = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Tabela</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const alternateCell =
    '<w:tbl><w:tr><w:tc><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    '<mc:Choice Requires="wps"><w:p><w:r><w:t>Nowy</w:t></w:r></w:p></mc:Choice>' +
    '<mc:Fallback><w:p><w:r><w:t>Stary</w:t></w:r></w:p></mc:Fallback>' +
    '</mc:AlternateContent></w:tc></w:tr></w:tbl>';
  const headerType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
  const footerType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
  const footnoteType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml';
  const endnoteType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml';
  const headerRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
  const footerRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';
  const footnoteRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes';
  const endnoteRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes';
  const cases = [
    ['pusty-naglowek', body, [
      { part: 'word/header1.xml', xml: `<w:hdr ${ns}/>`, contentType: headerType, relType: headerRel, relId: 'rIdHeader', target: 'header1.xml', reference: '<w:headerReference w:type="default" r:id="rIdHeader"/>' },
      { part: 'word/footer1.xml', xml: `<w:ftr ${ns}/>`, contentType: footerType, relType: footerRel, relId: 'rIdFooter', target: 'footer1.xml', reference: '<w:footerReference w:type="default" r:id="rIdFooter"/>' },
    ], true],
    ['pusta-kontrolka', body, [
      { part: 'word/header1.xml', xml: `<w:hdr ${ns}><w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent/></w:sdt></w:hdr>`, contentType: headerType, relType: headerRel, relId: 'rIdHeader', target: 'header1.xml', reference: '<w:headerReference w:type="default" r:id="rIdHeader"/>' },
    ], true],
    ['tabela-w-naglowku', body, [
      { part: 'word/header1.xml', xml: `<w:hdr ${ns}>${table}</w:hdr>`, contentType: headerType, relType: headerRel, relId: 'rIdHeader', target: 'header1.xml', reference: '<w:headerReference w:type="default" r:id="rIdHeader"/>' },
    ], true],
    ['tabela-w-przypisie', body, [
      { part: 'word/footnotes.xml', xml: `<w:footnotes ${ns}><w:footnote w:id="1">${table}</w:footnote></w:footnotes>`, contentType: footnoteType, relType: footnoteRel, relId: 'rIdNotes', target: 'footnotes.xml' },
    ], true],
    ['pusty-przypis-koncowy', body, [
      { part: 'word/endnotes.xml', xml: `<w:endnotes ${ns}><w:endnote w:id="1"></w:endnote></w:endnotes>`, contentType: endnoteType, relType: endnoteRel, relId: 'rIdEndnotes', target: 'endnotes.xml' },
    ], true],
    ['akapit-w-alternatywie', alternateCell, [], true],
    ['nietknieta-pusta-komorka', body, [
      { part: 'word/header1.xml', xml: `<w:hdr ${ns}><w:tbl><w:tr><w:tc></w:tc></w:tr></w:tbl></w:hdr>`, contentType: headerType, relType: headerRel, relId: 'rIdHeader', target: 'header1.xml', reference: '<w:headerReference w:type="default" r:id="rIdHeader"/>' },
    ], false],
  ] as const;
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const out = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-lo-'));
  t.after(() => fs.rmSync(out, { recursive: true, force: true }));
  for (const [name, documentBody, parts, validOnOpen] of cases) {
    const fileName = `L2-${name}.docx`;
    await writeSyntheticDocument(dir, fileName, '<w:p/>', l2OfficePackage(documentBody, [...parts]));
    const bytes = new Uint8Array(fs.readFileSync(path.join(dir, fileName)));
    if (validOnOpen) await assertWellFormedDocxXml(bytes);
    const opened = await hub.openDocument(fileName);
    const anchorId = name === 'akapit-w-alternatywie' ? 'tbl_0.r_0.c_0.p_0' : 'p_001';
    const oldText = name === 'akapit-w-alternatywie' ? 'Nowy' : 'Treść';
    const edited = await hub.executeMcpTool('propose_edit', {
      docId: opened.docId, anchorId, oldText, newText: 'Zapis', reason: 'Korekta',
    }) as { status: string; reason?: string };
    assert.equal(edited.status, 'applied', `${name}: ${edited.reason}`);
    await hub.saveWorkingCopy(opened.docId);
    const output = await hub.exportForClient(opened.docId, 'clean');
    if (validOnOpen) await assertWellFormedDocxXml(new Uint8Array(fs.readFileSync(output.outputPath)));
    const converted = convertToPdf(output.outputPath, out);
    assert.equal(converted.status, 0, `${name}: ${converted.stderr}`);
  }
});

testOnOoxml('L3 a field group does not delete a nested revision or orphan a field marker', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'Autor Testowy', pinnedEngine());
  const nested =
    `<w:p>${f19TextRun('Przed ')}` +
    `<w:ins w:id="1" w:author="${f19Author}">${f19Character('begin')}${f19Instruction()}${f19Character('separate')}</w:ins>` +
    f19TextRun('12') +
    `<w:ins w:id="2" w:author="${f19Author}"><w:del w:id="3" w:author="Ewa Lis"><w:r><w:delText>Zagnieżdżona</w:delText></w:r></w:del>${f19Character('end')}</w:ins></w:p>`;
  await writeSyntheticDocument(dir, 'Zagniezdzenie.docx', '<w:p/>', {
    'word/footer1.xml': `<w:ftr ${f19Namespace}>${nested}</w:ftr>`,
  });
  const nestedDoc = await hub.openDocument('Zagniezdzenie.docx');
  const nestedBefore = l1EffectiveBytes(nestedDoc.model.originalPath, nestedDoc.model.workingPath);
  const nestedResult = await hub.rejectAllChanges(nestedDoc.docId, f19Author);
  assert.ok(nestedResult.unresolved.length >= 1, nestedResult.decisionMessage);
  assert.deepEqual(l1EffectiveBytes(nestedDoc.model.originalPath, nestedDoc.model.workingPath), nestedBefore);
  assert.match(await f19cPartXml(nestedDoc.model.originalPath, 'word/footer1.xml'), /Zagnieżdżona/);

  const mixed =
    `<w:p><w:del w:id="1" w:author="${f19Author}">${f19Character('begin')}${f19Instruction('delInstrText')}${f19Character('separate')}</w:del>` +
    `${f19TextRun('12')}<w:ins w:id="2" w:author="${f19Author}">${f19Character('end')}</w:ins></w:p>`;
  await writeSyntheticDocument(dir, 'Mieszane.docx', mixed);
  const mixedDoc = await hub.openDocument('Mieszane.docx');
  const mixedBefore = l1EffectiveBytes(mixedDoc.model.originalPath, mixedDoc.model.workingPath);
  const mixedResult = await hub.acceptAllChanges(mixedDoc.docId, f19Author);
  assert.ok(mixedResult.unresolved.length >= 1, mixedResult.decisionMessage);
  assert.deepEqual(l1EffectiveBytes(mixedDoc.model.originalPath, mixedDoc.model.workingPath), mixedBefore);
  const mixedXml = await f19cPartXml(mixedDoc.model.originalPath, 'word/document.xml');
  assert.deepEqual([...mixedXml.matchAll(/w:fldCharType="([^"]+)"/g)].map((match) => match[1]), ['begin', 'separate', 'end']);
});

testOnOoxml('L5 an edit inside the lawyer’s insertion keeps bookmarks, comments and content controls', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const lawyer = 'r.pr. Jan Kowalski';
  const hub = new LexDocxHubService(dir, lawyer, pinnedEngine());
  const cases = [
    ['zakładka', '<w:bookmarkStart w:id="1" w:name="cel"/><w:r><w:t>Zapis</w:t></w:r><w:bookmarkEnd w:id="1"/>', 'bookmarkStart'],
    ['komentarz', '<w:commentRangeStart w:id="2"/><w:r><w:t>Zapis</w:t></w:r><w:commentRangeEnd w:id="2"/>', 'commentRangeStart'],
    ['kontrolka', '<w:sdt><w:sdtContent><w:r><w:t>Zapis</w:t></w:r></w:sdtContent></w:sdt>', '<w:sdt>'],
  ] as const;
  const body = cases.map(([, inner]) =>
    `<w:p><w:ins w:id="1" w:author="${lawyer}">${inner}</w:ins></w:p>`).join('');
  await writeSyntheticDocument(dir, 'L5.docx', body);
  const opened = await hub.openDocument('L5.docx');
  for (const [index, [name, , marker]] of cases.entries()) {
    const anchorId = `p_${String(index + 1).padStart(3, '0')}`;
    const result = await hub.applyManualEdit(opened.docId, anchorId, 'Inny');
    assert.equal(result.result.status, 'rejected', name);
    assert.match(result.result.reason ?? '', /zakładkę|komentarz|kontrolkę/, name);
    assert.doesNotMatch(result.result.reason ?? '', /w:[A-Za-z]/, name);
  }
  const xml = await f19cPartXml(opened.model.originalPath, 'word/document.xml');
  for (const [, , marker] of cases) assert.match(xml, new RegExp(marker));
  assert.equal(fs.existsSync(opened.model.workingPath), false);
});

testOnOoxml('L8 lawyer-facing sentences use the genitive and do not name markup or tools', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  await writeSyntheticDocument(dir, 'L8.docx', '<w:p><w:r><w:t>Akapit jeden.</w:t></w:r></w:p>');
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('L8.docx');
  const manual = await hub.applyManualEdit(opened.docId, 'p_001', 'Akapit\njeden.');
  assert.equal(manual.result.status, 'rejected');
  assert.match(manual.result.reason ?? '', /nowej linii/);
  assert.doesNotMatch(manual.result.reason ?? '', /propose_|narzędzi/);
  const part = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:customXmlInsRangeStart w:id="1" w:author="Anna Nowak"/></w:settings>';
  await writeSyntheticDocument(dir, 'L8-czesc.docx', '<w:p><w:r><w:t>Umowa</w:t></w:r></w:p>', { 'word/settings.xml': part });
  const blocked = await hub.openDocument('L8-czesc.docx');
  await assert.rejects(() => hub.exportForClient(blocked.docId, 'clean'), (error: unknown) => {
    const message = error instanceof Error ? error.message : String(error);
    assert.match(message, /nie potrafi bezpiecznie rozstrzygnąć tej zmiany/);
    assert.doesNotMatch(message, /tę zmianę w tej części/);
    return true;
  });
});

testOnOoxml('M1 rejecting a split field does not delete a peer insertion that holds another author’s markup', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opening = `<w:ins w:id="1" w:author="${f19Author}">${f19Character('begin')}${f19Instruction()}${f19Character('separate')}</w:ins>`;
  const control =
    `<w:customXmlDelRangeStart w:id="9" w:author="Ewa Lis"/>` +
    '<w:sdt><w:sdtPr><w:id w:val="99"/></w:sdtPr><w:sdtContent><w:r><w:t>CudzaKontrolka</w:t></w:r></w:sdtContent></w:sdt>' +
    `<w:customXmlDelRangeEnd w:id="9"/>${f19Character('end')}`;
  const moved =
    '<w:moveFromRangeStart w:id="8" w:name="m1" w:author="Ewa Lis"/>' +
    '<w:r><w:rPr><w:rPrChange w:id="10" w:author="Ewa Lis"><w:rPr/></w:rPrChange></w:rPr>' +
    '<w:fldChar w:fldCharType="end"/></w:r>';
  const paragraph = (peer: string) =>
    `<w:p>${opening}${f19TextRun('12')}<w:ins w:id="2" w:author="${f19Author}">${peer}</w:ins></w:p>`;
  const cases = [
    ['treść', 'kontrolka', 'word/document.xml', paragraph(control), {}, 'CudzaKontrolka'],
    ['stopka', 'kontrolka', 'word/footer1.xml', '<w:p/>', {
      'word/footer1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${f19Namespace}>${paragraph(control)}</w:ftr>`,
    }, 'CudzaKontrolka'],
    ['treść', 'przeniesienie', 'word/document.xml', paragraph(moved), {}, 'moveFromRangeStart'],
    ['stopka', 'przeniesienie', 'word/footer1.xml', '<w:p/>', {
      'word/footer1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${f19Namespace}>${paragraph(moved)}</w:ftr>`,
    }, 'moveFromRangeStart'],
  ] as const;
  for (const [place, kind, part, body, parts, marker] of cases) {
    const fileName = `M1-${place}-${kind}.docx`;
    await writeSyntheticDocument(dir, fileName, body, parts);
    const opened = await hub.openDocument(fileName);
    const change = opened.snapshot.trackedChanges.find((item) =>
      item.changeId === 'chg_1' || item.changeId.endsWith(':w:ins:1'));
    assert.ok(change, `${place} ${kind}`);
    const before = l1EffectiveBytes(opened.model.originalPath, opened.model.workingPath);
    const rejected = await hub.resolveChange(opened.docId, change.changeId, 'reject');
    assert.equal(rejected.result.status, 'rejected', `${place} ${kind}`);
    assert.equal(rejected.result.reason, 'TropWord nie może rozstrzygnąć tej zmiany.', `${place} ${kind}`);
    assert.doesNotMatch(rejected.result.reason, /w:[A-Za-z]|customXml|sdt/, `${place} ${kind}`);
    assert.deepEqual(l1EffectiveBytes(opened.model.originalPath, opened.model.workingPath), before, `${place} ${kind}`);
    assert.match(await f19cPartXml(opened.model.originalPath, part), new RegExp(marker), `${place} ${kind}`);
  }
});

testOnOoxml('M2 an edit inside the lawyer’s or assistant’s insertion does not flatten another author’s nested markup', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const lawyer = 'r.pr. Jan Kowalski';
  const hub = new LexDocxHubService(dir, lawyer, pinnedEngine());
  const own = (author: string, inner: string) =>
    `<w:p><w:r><w:t>Wstęp </w:t></w:r><w:ins w:id="1" w:author="${author}">${inner}</w:ins></w:p>`;
  const cases = [
    ['ręczne usunięcie', own(lawyer, `<w:r><w:t>Tekst prawnika </w:t></w:r><w:del w:id="2" w:author="${f19Author}"><w:r><w:delText>CudzeUsuniecie</w:delText></w:r></w:del>`), 'Wstęp inny zapis', '', 'CudzeUsuniecie', /zmianę innego autora/],
    ['propozycja wstawienia', own('Asystent', `<w:r><w:t>Propozycja </w:t></w:r><w:ins w:id="2" w:author="${f19Author}"><w:r><w:t>cudza</w:t></w:r></w:ins>`), '', 'Propozycja', 'cudza', /zmianę innego autora/],
    ['przeniesienie źródła', own(lawyer, `<w:r><w:t>Tekst </w:t></w:r><w:moveFrom w:id="4" w:author="${f19Author}"><w:r><w:t>Przeniesione</w:t></w:r></w:moveFrom>`), 'Wstęp inny', '', 'Przeniesione', /zmianę innego autora/],
    ['przeniesienie celu', own(lawyer, `<w:r><w:t>Tekst </w:t></w:r><w:moveTo w:id="5" w:author="${f19Author}"><w:r><w:t>Cel</w:t></w:r></w:moveTo>`), 'Wstęp inny', '', 'Cel', /zmianę innego autora/],
    ['zmiana formatu', own('Asystent', `<w:r><w:rPr><w:rPrChange w:id="3" w:author="${f19Author}"><w:b/></w:rPrChange></w:rPr><w:t>Zapis</w:t></w:r>`), '', 'Zapis', 'rPrChange', /zmianę innego autora/],
    ['rysunek', own(lawyer, '<w:r><w:drawing><w:t>Rysunek</w:t></w:drawing></w:r><w:r><w:t>Podpis</w:t></w:r>'), 'Wstęp RysunekInny', '', '<w:drawing>', /rysunek albo pole tekstowe/],
    ['pole tekstowe', own(lawyer, '<w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>W polu</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r><w:r><w:t>Obok</w:t></w:r>'), 'Wstęp Inny', '', 'txbxContent', /rysunek albo pole tekstowe/],
  ] as const;
  for (const [label, body, manualText, proposalOld, marker, sentence] of cases) {
    const fileName = `M2-${label.replace(/\s+/g, '-')}.docx`;
    await writeSyntheticDocument(dir, fileName, body);
    const opened = await hub.openDocument(fileName);
    const before = l1EffectiveBytes(opened.model.originalPath, opened.model.workingPath);
    const result = manualText
      ? (await hub.applyManualEdit(opened.docId, 'p_001', manualText)).result
      : await hub.executeMcpTool('propose_edit', {
        docId: opened.docId, anchorId: 'p_001', oldText: proposalOld, newText: 'Zmieniony', reason: 'Korekta',
      }) as { status: string; reason?: string };
    assert.equal(result.status, 'rejected', label);
    assert.match(result.reason ?? '', /^nie zastosowano: /, label);
    assert.match(result.reason ?? '', sentence, label);
    assert.doesNotMatch(result.reason ?? '', /w:[A-Za-z]|propose_/, label);
    assert.deepEqual(l1EffectiveBytes(opened.model.originalPath, opened.model.workingPath), before, label);
    assert.match(await f19cPartXml(opened.model.originalPath, 'word/document.xml'), new RegExp(marker), label);
  }
});

test('M3 a content-control bracket stays blocked when the pairs differ in kind or author', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const bracket = (endKind: string, endAuthor: string, text: string) =>
    `<w:customXmlInsRangeStart w:id="31" w:author="${f19Author}"/>` +
    '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:customXmlInsRangeEnd w:id="31"/>' +
    `${l1Paragraph(text)}<w:customXml${endKind}RangeStart w:id="35" w:author="${endAuthor}"/></w:sdtContent></w:sdt>` +
    `<w:customXml${endKind}RangeEnd w:id="35"/>${l1Paragraph('Zostaje')}`;
  const mixedName = 'M3-mieszane.docx';
  await writeSyntheticDocument(dir, mixedName, bracket('Del', f19Author, 'Kontrolka mieszana'));
  const mixed = await hub.openDocument(mixedName);
  const mixedChange = mixed.snapshot.trackedChanges.find((change) => change.changeId.endsWith(':31'));
  assert.ok(mixedChange);
  assert.ok(mixedChange.resolutionMessage);
  assert.doesNotMatch(mixedChange.resolutionMessage, /w:[A-Za-z]/);
  const mixedBefore = l1EffectiveBytes(mixed.model.originalPath, mixed.model.workingPath);
  const mixedAccepted = await hub.resolveChange(mixed.docId, mixedChange.changeId, 'accept');
  assert.equal(mixedAccepted.result.status, 'rejected');
  assert.deepEqual(l1EffectiveBytes(mixed.model.originalPath, mixed.model.workingPath), mixedBefore);

  const crossName = 'M3-autorzy.docx';
  await writeSyntheticDocument(dir, crossName, bracket('Ins', 'Ewa Lis', 'Kontrolka dwóch autorów'));
  const cross = await hub.openDocument(crossName);
  assert.equal(cross.snapshot.trackedChanges.length >= 2, true);
  assert.ok(cross.snapshot.trackedChanges.every((change) => change.resolutionMessage));
  const crossBefore = l1EffectiveBytes(cross.model.originalPath, cross.model.workingPath);
  const anna = await hub.acceptAllChanges(cross.docId, f19Author);
  assert.equal(anna.acceptedCount, 0);
  assert.deepEqual(l1EffectiveBytes(cross.model.originalPath, cross.model.workingPath), crossBefore);
  const ewa = await hub.acceptAllChanges(cross.docId, 'Ewa Lis');
  assert.equal(ewa.acceptedCount, 0);
  assert.ok(ewa.snapshot.trackedChanges.every((change) => change.resolutionMessage));
  assert.deepEqual(l1EffectiveBytes(cross.model.originalPath, cross.model.workingPath), crossBefore);
});

test('M5 a pre-existing empty table cell does not block export after its revision identifier changes', async (t) => {
  const dir = makeTempWorkspace();
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const header = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${f19Namespace} w:rsidR="00112233"><w:tbl><w:tr><w:tc/></w:tr></w:tbl></w:hdr>`;
  await writeSyntheticDocument(dir, 'M5-naglowek.docx', '<w:p><w:r><w:t>Umowa</w:t></w:r></w:p>', {
    'word/header1.xml': header,
  });
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski', pinnedEngine());
  const opened = await hub.openDocument('M5-naglowek.docx');
  const edited = await hub.executeMcpTool('propose_edit', {
    docId: opened.docId, anchorId: 'p_001', oldText: 'Umowa', newText: 'Umowa zmieniona', reason: 'Korekta',
  }) as { status: string; reason?: string };
  assert.equal(edited.status, 'applied', edited.reason);
  const output = await hub.exportForClient(opened.docId, 'redline');
  assert.match(output.outputFileName, /\.klient\.docx$/);

  await writeSyntheticDocument(dir, 'M5-oryginal.docx', '<w:p><w:r><w:t>Umowa</w:t></w:r></w:p>');
  await writeSyntheticDocument(dir, 'M5-nowa-komorka.docx', '<w:tbl><w:tr><w:tc/></w:tr></w:tbl><w:p><w:r><w:t>Umowa</w:t></w:r></w:p>');
  const read = (name: string) => new Uint8Array(fs.readFileSync(path.join(dir, name)));
  await assert.rejects(
    () => assertWellFormedDocxXml(read('M5-nowa-komorka.docx'), read('M5-oryginal.docx')),
    { message: 'Część word/document.xml: Komórka tabeli nie zawiera akapitu.' },
  );
});
