import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { derivedArtifactEnding, isDerivedArtifactName } from './file-names';
import { LexDocxHubService } from './hub-service';

const FIXTURES_DIR = path.resolve(process.cwd(), 'tests/fixtures/edytor');
const readFixture = (name: string) => fs.readFile(path.join(FIXTURES_DIR, name));
const sha256 = (buf: Uint8Array | Buffer) => crypto.createHash('sha256').update(buf).digest('hex');

async function editDocumentXml(bytes: Uint8Array | Buffer, transform: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const file = zip.file('word/document.xml');
  assert.ok(file, 'word/document.xml missing');
  const before = await file.async('string');
  const after = transform(before);
  assert.notEqual(after, before, 'transform must modify word/document.xml');
  zip.file('word/document.xml', after);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

async function setupWorkspace(t: TestContext, files: Record<string, Uint8Array | Buffer>, author = 'Prawnik') {
  const workspace = await fs.mkdtemp(path.join(os.tmpdir(), 'lexdocx-r6b-hub-'));
  t.after(() => fs.rm(workspace, { recursive: true, force: true }));
  for (const [name, content] of Object.entries(files)) {
    const target = path.join(workspace, name);
    await fs.mkdir(path.dirname(target), { recursive: true });
    await fs.writeFile(target, content);
  }
  return { workspace, hub: new LexDocxHubService(workspace, author) };
}

async function scanZipForAssistant(bytes: Uint8Array | Buffer): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes);
  const hits: string[] = [];
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir || !/\.(xml|rels)$/i.test(name)) continue;
    const text = await entry.async('string');
    if (/asystent|assistant/i.test(text)) hits.push(name);
  }
  return hits;
}

test('R6b-01 .redline.docx is a derived artifact with role „porównanie wersji (redline)” and never listed or opened as original', async (t: TestContext) => {
  assert.equal(isDerivedArtifactName('Umowa.redline.docx'), true);
  assert.equal(isDerivedArtifactName('Umowa.REDLINE.DOCX'), true);
  assert.deepEqual(derivedArtifactEnding('Umowa.redline.docx'), {
    actual: '.redline.docx',
    stem: 'Umowa',
    role: 'porównanie wersji (redline)',
  });
  assert.deepEqual(derivedArtifactEnding('Umowa.REDLINE.DOCX'), {
    actual: '.REDLINE.DOCX',
    stem: 'Umowa',
    role: 'porównanie wersji (redline)',
  });

  // Additive: existing derived endings stay unchanged.
  assert.deepEqual(derivedArtifactEnding('Umowa.asystent.docx')?.role, 'kopię roboczą edytora');
  assert.deepEqual(derivedArtifactEnding('Umowa.klient.docx')?.role, 'wersję ze śledzonymi zmianami dla drugiej strony');
  assert.deepEqual(derivedArtifactEnding('Umowa.final.docx')?.role, 'wersję czystą do podpisu');

  const umowa = await readFixture('umowa-lo.docx');
  const { workspace, hub } = await setupWorkspace(t, {
    'Umowa.docx': umowa,
    'Umowa.redline.docx': umowa,
    'Sama.REDLINE.DOCX': umowa,
  });

  assert.deepEqual(
    hub.listWorkspaceFiles().map((f) => f.fileName),
    ['Umowa.docx'],
    '.redline.docx must never be listed as an original document',
  );

  await assert.rejects(
    hub.openDocument('Umowa.redline.docx'),
    {
      message:
        'nie zastosowano: nazwa pliku „Umowa.redline.docx” kończy się na „.redline.docx” ' +
        '(sprawdzono wyłącznie końcówkę nazwy, bez względu na wielkość liter; zawartości pliku nie otwierano). ' +
        'TropWord zapisuje takie pliki jako porównanie wersji (redline), więc to nie jest oryginał. ' +
        'Oryginał „Umowa.docx” leży w tym samym katalogu; otwórz go.',
    },
  );
  await assert.rejects(
    hub.executeMcpTool('open_document', { filePath: 'Umowa.redline.docx' }),
    {
      message: /porównanie wersji \(redline\), więc to nie jest oryginał/,
    },
  );
  await assert.rejects(
    hub.openDocument('Sama.REDLINE.DOCX'),
    {
      message:
        'nie zastosowano: nazwa pliku „Sama.REDLINE.DOCX” kończy się na „.REDLINE.DOCX” ' +
        '(sprawdzono wyłącznie końcówkę nazwy, bez względu na wielkość liter; zawartości pliku nie otwierano). ' +
        'TropWord zapisuje takie pliki jako porównanie wersji (redline), więc to nie jest oryginał. ' +
        'W tym samym katalogu nie ma pliku „Sama.docx”, który byłby oryginałem; wskaż oryginał.',
    },
  );
  await assert.rejects(
    hub.saveUploadedDocx('Umowa.redline.docx', umowa),
    {
      message:
        'nie zapisano: nazwa pliku „Umowa.redline.docx” kończy się na „.redline.docx” ' +
        '(sprawdzono wyłącznie końcówkę nazwy, bez względu na wielkość liter). ' +
        'TropWord zapisuje takie pliki jako porównanie wersji (redline), więc wgranie pod tą nazwą mogłoby ją zastąpić; ' +
        'plik nie został zapisany. Zmień nazwę wgrywanego pliku.',
    },
  );
  assert.deepEqual((await fs.readdir(workspace)).sort(), ['Sama.REDLINE.DOCX', 'Umowa.docx', 'Umowa.redline.docx']);
});

test('R6b-02 compareWorkspaceDocuments refuses when no lawyer name is configured or author is Asystent', async (t: TestContext) => {
  const umowa = await readFixture('umowa-lo.docx');
  const v2 = await editDocumentXml(umowa, (xml) => xml.replace('dwóch', 'trzech'));

  for (const emptyAuthor of ['', '   ']) {
    const { workspace, hub } = await setupWorkspace(t, { 'v1.docx': umowa, 'v2.docx': v2 }, emptyAuthor);
    const res = await hub.compareWorkspaceDocuments({ left: 'v1.docx', right: 'v2.docx' });
    assert.equal(res.ok, false);
    assert.equal(res.code, 'invalid_author');
    assert.equal(
      res.reason,
      'Brak skonfigurowanego nazwiska prawnika w Hubie. Uruchom Hub z nazwiskiem prawnika (--author).',
    );
    assert.deepEqual((await fs.readdir(workspace)).sort(), ['v1.docx', 'v2.docx']);
  }

  const { workspace, hub } = await setupWorkspace(t, { 'v1.docx': umowa, 'v2.docx': v2 }, 'Asystent');
  const asystentRes = await hub.compareWorkspaceDocuments({ left: 'v1.docx', right: 'v2.docx' });
  assert.equal(asystentRes.ok, false);
  assert.equal(asystentRes.code, 'invalid_author');
  assert.equal(
    asystentRes.reason,
    'Nie można utworzyć porównania pod nazwą „Asystent” ani „Assistant” (ani ich odmianą). Podaj własne nazwisko autora.',
  );
  assert.deepEqual((await fs.readdir(workspace)).sort(), ['v1.docx', 'v2.docx']);
});

test('R6b-03 compareWorkspaceDocuments refuses same file, derived files, missing files, invalid selection, and non-docx', async (t: TestContext) => {
  const umowa = await readFixture('umowa-lo.docx');
  const { workspace, hub } = await setupWorkspace(t, {
    'v1.docx': umowa,
    'v2.docx': umowa,
    'v1.asystent.docx': umowa,
    'v1.klient.docx': umowa,
    'v1.final.docx': umowa,
    'v1.redline.docx': umowa,
    'notatka.txt': Buffer.from('tekst'),
  });

  const missingSelection = await hub.compareWorkspaceDocuments({ left: '', right: 'v2.docx' });
  assert.equal(missingSelection.ok, false);
  assert.equal(missingSelection.code, 'invalid_selection');
  assert.equal(missingSelection.reason, 'Wybierz dwa dokumenty .docx do porównania (Wersję A i Wersję B).');

  const badPolicy = await hub.compareWorkspaceDocuments({
    left: 'v1.docx',
    right: 'v2.docx',
    openChanges: 'silent' as never,
  });
  assert.equal(badPolicy.ok, false);
  assert.equal(badPolicy.code, 'invalid_selection');
  assert.equal(
    badPolicy.reason,
    'Nieprawidłowy tryb obsługi otwartych zmian. Dozwolone wartości: refuse, accept, reject, preserve.',
  );

  const same = await hub.compareWorkspaceDocuments({ left: 'v1.docx', right: 'v1.docx' });
  assert.equal(same.ok, false);
  assert.equal(same.code, 'same_file');
  assert.equal(
    same.reason,
    'Wersja A i Wersja B wskazują ten sam plik („v1.docx”). Wybierz dwie różne wersje dokumentu.',
  );

  for (const [derivedName, ending, role] of [
    ['v1.asystent.docx', '.asystent.docx', 'kopię roboczą edytora'],
    ['v1.klient.docx', '.klient.docx', 'wersję ze śledzonymi zmianami dla drugiej strony'],
    ['v1.final.docx', '.final.docx', 'wersję czystą do podpisu'],
    ['v1.redline.docx', '.redline.docx', 'porównanie wersji (redline)'],
  ] as const) {
    const leftDerived = await hub.compareWorkspaceDocuments({ left: derivedName, right: 'v2.docx' });
    // QA R4 F4: what the lawyer sent (.final / .klient) may be Wersja A (procedure, variant C).
    if (ending === '.final.docx' || ending === '.klient.docx') {
      assert.notEqual(leftDerived.ok === false ? leftDerived.code : undefined, 'derived_file');
      await fs.rm(path.join(workspace, 'v2.redline.docx'), { force: true }); // an allowed comparison writes its result
    } else {
      assert.equal(leftDerived.ok, false);
      assert.equal(leftDerived.code, 'derived_file');
      assert.equal(
        leftDerived.reason,
        `Wersja A („${derivedName}”) kończy się na „${ending}” (${role}). Do porównania wybierz wyłącznie oryginalny plik .docx.`,
      );
    }

    const rightDerived = await hub.compareWorkspaceDocuments({ left: 'v1.docx', right: derivedName });
    assert.equal(rightDerived.ok, false);
    assert.equal(rightDerived.code, 'derived_file');
    assert.equal(
      rightDerived.reason,
      `Wersja B („${derivedName}”) kończy się na „${ending}” (${role}). Do porównania wybierz wyłącznie oryginalny plik .docx.`,
    );
  }

  const nonDocx = await hub.compareWorkspaceDocuments({ left: 'notatka.txt', right: 'v2.docx' });
  assert.equal(nonDocx.ok, false);
  assert.equal(nonDocx.code, 'invalid_selection');
  assert.equal(
    nonDocx.reason,
    'Wersja A („notatka.txt”) nie jest plikiem .docx. Można porównywać wyłącznie pliki .docx.',
  );

  const missingFile = await hub.compareWorkspaceDocuments({ left: 'brak.docx', right: 'v2.docx' });
  assert.equal(missingFile.ok, false);
  assert.equal(missingFile.code, 'file_not_found');
  assert.match(missingFile.reason, /Plik nie istnieje w katalogu roboczym: brak\.docx/);

  const traversal = await hub.compareWorkspaceDocuments({ left: '../etc/passwd', right: 'v2.docx' });
  assert.equal(traversal.ok, false);
  assert.equal(traversal.code, 'file_not_found');
  assert.match(traversal.reason, /Odmowa dostępu|Plik nie istnieje/);

  assert.equal(
    (await fs.readdir(workspace)).includes('v2.redline.docx'),
    false,
    'refusals must never write a redline file',
  );
});

test('R6b-04 open changes refusal returns exact core sentence, then explicit choice writes X.redline.docx with originals and working copies byte-identical and zero Asystent traces', async (t: TestContext) => {
  const v1 = await readFixture('recenzja-lo.docx');
  const v2 = await editDocumentXml(v1, (xml) => xml.replace('dwóch', 'trzech'));

  const { workspace, hub } = await setupWorkspace(
    t,
    { 'umowa-v1.docx': v1, 'umowa-v2.docx': v2 },
    'Prawnik',
  );

  // Also open umowa-v2.docx and save its working copy (.asystent.docx) so we prove working copies stay byte-identical.
  const opened = await hub.openDocument('umowa-v2.docx', 'review');
  await hub.saveWorkingCopy(opened.docId);

  const v1Path = path.join(workspace, 'umowa-v1.docx');
  const v2Path = path.join(workspace, 'umowa-v2.docx');
  const workingPath = path.join(workspace, 'umowa-v2.asystent.docx');
  const v1HashBefore = sha256(await fs.readFile(v1Path));
  const v2HashBefore = sha256(await fs.readFile(v2Path));
  const workingHashBefore = sha256(await fs.readFile(workingPath));

  // 1. Default policy ('refuse'): refuses with exact core sentence and writes NO file.
  const refused = await hub.compareWorkspaceDocuments({ left: 'umowa-v1.docx', right: 'umowa-v2.docx' });
  assert.equal(refused.ok, false);
  assert.equal(refused.code, 'open_changes_refused');
  assert.equal(
    refused.reason,
    'Wersja A ma 3 otwarte zmiany (Jan Kowalski). Wersja B ma 3 otwarte zmiany (Jan Kowalski). Wybierz: przyjąć je, odrzucić je albo zachować.',
  );
  assert.equal(refused.leftOpenChanges?.length, 3);
  assert.equal(refused.rightOpenChanges?.length, 3);
  assert.equal((await fs.readdir(workspace)).includes('umowa-v2.redline.docx'), false);

  // 2. Explicit choice: accept on both sides -> writes umowa-v2.redline.docx with core report sentences unchanged.
  const accepted = await hub.compareWorkspaceDocuments({
    left: 'umowa-v1.docx',
    right: 'umowa-v2.docx',
    openChanges: { left: 'accept', right: 'accept' },
  });
  assert.equal(accepted.ok, true, accepted.ok ? '' : accepted.reason);
  assert.equal(accepted.outputFileName, 'umowa-v2.redline.docx');
  assert.equal(accepted.leftFileName, 'umowa-v1.docx');
  assert.equal(accepted.rightFileName, 'umowa-v2.docx');
  assert.ok(accepted.downloadUrl.startsWith('/api/compare/'));
  assert.ok(accepted.sizeBytes > 0);
  assert.deepEqual(accepted.report.summary, [
    'Wersja A: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.',
    'Wersja B: przyjęto do porównania: 3 zmiany autora: Jan Kowalski.',
    'Wygenerowano 2 zmiany autora: Prawnik.',
  ]);

  const redlinePath = path.join(workspace, 'umowa-v2.redline.docx');
  const redlineBytes = await fs.readFile(redlinePath);
  assert.equal(redlineBytes.byteLength, accepted.sizeBytes);

  // Zero "Asystent" / "Assistant" in the redline ZIP.
  assert.deepEqual(await scanZipForAssistant(redlineBytes), [], 'redline must not contain Asystent/Assistant');

  // Originals and working copy stay byte-identical.
  assert.equal(sha256(await fs.readFile(v1Path)), v1HashBefore, 'Wersja A original must stay byte-identical');
  assert.equal(sha256(await fs.readFile(v2Path)), v2HashBefore, 'Wersja B original must stay byte-identical');
  assert.equal(sha256(await fs.readFile(workingPath)), workingHashBefore, 'working copy must stay byte-identical');

  // Generated .redline.docx is not listed as original and cannot be opened as one.
  assert.deepEqual(
    hub.listWorkspaceFiles().map((f) => f.fileName),
    ['umowa-v1.docx', 'umowa-v2.docx'],
  );
  await assert.rejects(hub.openDocument('umowa-v2.redline.docx'), {
    message: /porównanie wersji \(redline\), więc to nie jest oryginał/,
  });
});

test('R6b-05 name collision refuses without overwrite and succeeds with overwrite: true', async (t: TestContext) => {
  const umowa = await readFixture('umowa-lo.docx');
  const v2 = await editDocumentXml(umowa, (xml) => xml.replace('dwóch', 'trzech'));

  const { workspace, hub } = await setupWorkspace(
    t,
    { 'umowa-v1.docx': umowa, 'umowa-v2.docx': v2 },
    'Prawnik',
  );

  const first = await hub.compareWorkspaceDocuments({ left: 'umowa-v1.docx', right: 'umowa-v2.docx' });
  assert.equal(first.ok, true, first.ok ? '' : first.reason);

  const redlinePath = path.join(workspace, 'umowa-v2.redline.docx');
  const sentinel = Buffer.from('SENTINEL-EXISTING-REDLINE');
  await fs.writeFile(redlinePath, sentinel);

  const collision = await hub.compareWorkspaceDocuments({ left: 'umowa-v1.docx', right: 'umowa-v2.docx' });
  assert.equal(collision.ok, false);
  assert.equal(collision.code, 'output_exists');
  assert.equal(collision.outputFileName, 'umowa-v2.redline.docx');
  assert.equal(
    collision.reason,
    'Plik „umowa-v2.redline.docx” już istnieje w katalogu roboczym; nie nadpisano go. Potwierdź nadpisanie, aby zapisać nowe porównanie.',
  );
  assert.deepEqual(await fs.readFile(redlinePath), sentinel, 'existing .redline.docx must never be overwritten silently');

  const overwritten = await hub.compareWorkspaceDocuments({
    left: 'umowa-v1.docx',
    right: 'umowa-v2.docx',
    overwrite: true,
  });
  assert.equal(overwritten.ok, true, overwritten.ok ? '' : overwritten.reason);
  const after = await fs.readFile(redlinePath);
  assert.notEqual(sha256(after), sha256(sentinel));
  assert.equal(after.byteLength, overwritten.sizeBytes);
});

test('R6b-06 Trop contract D14/D18: stdio MCP server registers the 9 MCP tools (8 original + additive propose_batch; no compare MCP tool)', async () => {
  const stdioSource = await fs.readFile(path.resolve(process.cwd(), 'src/mcp/stdio-server.ts'), 'utf8');
  const toolMatches = [...stdioSource.matchAll(/server\.registerTool\(\s*'([^']+)'/g)].map((m) => m[1]);
  assert.deepEqual(toolMatches, [
    'open_document',
    'inspect_document',
    'propose_edit',
    'propose_insert_paragraph',
    'propose_comment',
    'propose_batch',
    'run_legal_audit',
    'apply_typography',
    'save_working_copy',
  ]);
});

test('R6b-07 reject/preserve policies, directory-named .docx refusal, deleted download refusal, and lazy docxodus import', async (t: TestContext) => {
  const v1 = await readFixture('recenzja-lo.docx');
  const v2 = await editDocumentXml(v1, (xml) => xml.replace('dwóch', 'trzech'));
  const { workspace, hub } = await setupWorkspace(
    t,
    { 'umowa-v1.docx': v1, 'umowa-v2.docx': v2 },
    'Prawnik',
  );

  // Directory named *.docx is refused as not a regular file.
  await fs.mkdir(path.join(workspace, 'katalog.docx'));
  const dirRefusal = await hub.compareWorkspaceDocuments({ left: 'katalog.docx', right: 'umowa-v2.docx' });
  assert.equal(dirRefusal.ok, false);
  assert.equal(dirRefusal.code, 'file_not_found');
  assert.equal(dirRefusal.reason, 'Wersja A („katalog.docx”) nie jest zwykłym plikiem w katalogu roboczym.');

  // Invalid openChanges object shape is refused.
  const badObj = await hub.compareWorkspaceDocuments({
    left: 'umowa-v1.docx',
    right: 'umowa-v2.docx',
    openChanges: { left: 'bogus' as never },
  });
  assert.equal(badObj.ok, false);
  assert.equal(badObj.code, 'invalid_selection');
  assert.equal(
    badObj.reason,
    'Nieprawidłowy tryb obsługi otwartych zmian. Dozwolone wartości: refuse, accept, reject, preserve.',
  );

  // Reject policy returns core sentences verbatim.
  const rejected = await hub.compareWorkspaceDocuments({
    left: 'umowa-v1.docx',
    right: 'umowa-v2.docx',
    openChanges: { left: 'reject', right: 'reject' },
  });
  assert.equal(rejected.ok, true, rejected.ok ? '' : rejected.reason);
  assert.deepEqual(rejected.report.summary, [
    'Wersja A: odrzucono do porównania: 3 zmiany autora: Jan Kowalski.',
    'Wersja B: odrzucono do porównania: 3 zmiany autora: Jan Kowalski.',
    'Wygenerowano 2 zmiany autora: Prawnik.',
  ]);

  // Preserve policy returns core sentences verbatim.
  const preserved = await hub.compareWorkspaceDocuments({
    left: 'umowa-v1.docx',
    right: 'umowa-v2.docx',
    openChanges: { left: 'preserve', right: 'preserve' },
    overwrite: true,
  });
  assert.equal(preserved.ok, true, preserved.ok ? '' : preserved.reason);
  assert.deepEqual(preserved.report.summary, [
    'Wersja A: zachowano w porównaniu: 3 zmiany autora: Jan Kowalski.',
    'Wersja B: zachowano w porównaniu: 3 zmiany autora: Jan Kowalski.',
    'Wygenerowano 2 zmiany autora: Prawnik.',
  ]);

  // Deleting the generated redline file makes compareFileFor refuse with the missing-file sentence.
  await fs.rm(preserved.outputPath);
  assert.throws(
    () => hub.compareFileFor(preserved.compareId),
    {
      message: 'Plik porównania „umowa-v2.redline.docx” nie istnieje już w katalogu roboczym. Uruchom porównanie ponownie.',
    },
  );

  // Lazy loading check: hub-service.ts, its extracted leaf modules and server.ts must never statically import docxodus or compare-versions.
  const hubDir = path.resolve(process.cwd(), 'src/hub');
  const hubFiles = ['hub-service.ts', ...(await fs.readdir(hubDir)).filter((name) => /^(hub-.*|export-messages)\.ts$/.test(name) && !name.endsWith('.test.ts'))];
  for (const leaf of ['hub-errors.ts', 'hub-types.ts', 'hub-files.ts', 'export-messages.ts']) assert.ok(hubFiles.includes(leaf), `${leaf} missing from the lazy-loading check`);
  for (const name of new Set(hubFiles)) {
    const hubSrc = await fs.readFile(path.join(hubDir, name), 'utf8');
    assert.doesNotMatch(hubSrc, /from ['"]docxodus/, name);
    assert.doesNotMatch(hubSrc, /from ['"]\.\.\/core\/compare-versions/, name);
  }
  // PR10: the hub's collaborators in src/hub/service/ are loaded with the hub, so the same rule applies to every one of them.
  const serviceDir = path.join(hubDir, 'service');
  const serviceFiles = (await fs.readdir(serviceDir)).filter((name) => name.endsWith('.ts') && !name.endsWith('.test.ts'));
  for (const collaborator of ['hub-host.ts', 'external-watch.ts', 'compare-service.ts']) {
    assert.ok(serviceFiles.includes(collaborator), `service/${collaborator} missing from the lazy-loading check`);
  }
  for (const name of serviceFiles) {
    const serviceSrc = await fs.readFile(path.join(serviceDir, name), 'utf8');
    assert.doesNotMatch(serviceSrc, /(?:from|import\s*)\s*['"]docxodus/, `service/${name}`);
    assert.doesNotMatch(serviceSrc, /(?:from|import\s*)\s*['"](?:\.\.\/)+core\/compare-versions/, `service/${name}`);
  }
  // PR12: the HTTP layer extracted from server.ts (src/server/ and src/server/routes/) follows the same rule.
  const serverDir = path.resolve(process.cwd(), 'src/server');
  const scannedServerFiles: string[] = [];
  for (const dir of [serverDir, path.join(serverDir, 'routes')]) {
    for (const name of (await fs.readdir(dir)).filter((n) => n.endsWith('.ts') && !n.endsWith('.test.ts'))) {
      scannedServerFiles.push(path.relative(serverDir, path.join(dir, name)));
      const extractedSrc = await fs.readFile(path.join(dir, name), 'utf8');
      assert.doesNotMatch(extractedSrc, /(?:from|import\s*\()\s*['"]docxodus/, `server/${name}`);
      assert.doesNotMatch(extractedSrc, /(?:from|import\s*\()\s*['"](?:\.\.\/|\.\/)+(?:src\/)?core\/compare-versions/, `server/${name}`);
    }
  }
  for (const extracted of ['cli-args.ts', 'http-guards.ts', 'browser-sessions.ts', 'live-sync.ts', path.join('routes', 'compare.ts'), path.join('routes', 'route-context.ts')]) {
    assert.ok(scannedServerFiles.includes(extracted), `server/${extracted} missing from the lazy-loading check`);
  }
  const serverSrc = await fs.readFile(path.resolve(process.cwd(), 'server.ts'), 'utf8');
  assert.doesNotMatch(serverSrc, /from ['"]docxodus/);
  assert.doesNotMatch(serverSrc, /from ['"]\.\/src\/core\/compare-versions/);
});
