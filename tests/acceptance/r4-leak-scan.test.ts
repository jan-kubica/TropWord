/**
 * T-24 (WYC-04, A5, decyzja wlasciciela 5): skan wyciekow blokuje tylko tozsamosc (autor, inicjaly, userId) i metadane.
 * Tresc umowy ("Asystent Zarzadu", "gpt-4") i nazwa folderu sprawy ("Umowy", "Kowalski") nie daja blokady bez wyjscia.
 * Tozsamosc Asystenta w atrybucie nadal blokuje, a skan nazywa to zdaniem z liczba.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { ENGINES, LAWYER, call, fixtureBytes, inspect, occurrenceOf } from './helpers';
import { LexDocxHubService } from '../../src/hub/hub-service';
import type { EngineKind } from '../helpers/engines';
import { scanDocxZipForLeaks } from '../../src/core/export-layer';

async function caseIn(engine: EngineKind, folder: string, fixture = 'umowa-lo') {
  const base = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-r4-leak-'));
  const dir = path.join(base, folder);
  fs.mkdirSync(dir);
  fs.writeFileSync(path.join(dir, `${fixture}.docx`), fixtureBytes(fixture));
  const hub = new LexDocxHubService(dir, LAWYER);
  const opened = await hub.openDocument(`${fixture}.docx`, 'review');
  const c = { hub, docId: opened.docId, dir, engine, fileName: `${fixture}.docx`, original: fixtureBytes(fixture), workingPath: opened.model.workingPath, cleanup: () => fs.rmSync(base, { recursive: true, force: true }) };
  return c;
}

const CONTRACT_TEXT = 'Asystent Zarządu zatwierdza wykaz; klauzula o modelu gpt-4 i o umowy ramowej Kowalski';

for (const engine of ENGINES) {
  for (const folder of ['Umowy', 'Kowalski']) {
    test(`[${engine}] T-24 text about "Asystent Zarządu" and gpt-4 does not block either export in a case folder called ${folder}`, async (t) => {
      const c = await caseIn(engine, folder);
      t.after(c.cleanup);
      const { anchors } = await inspect(c);
      const target = anchors.find((anchor) => /Strony/.test(anchor.visibleText))!;
      const edit = await call(c, 'propose_edit', {
        anchorId: target.anchorId, ...occurrenceOf(target.visibleText, target.visibleText.indexOf('Strony'), 6), newText: CONTRACT_TEXT, reason: 'Zmiana testowa.',
      });
      assert.equal(edit.status, 'applied', edit.reason);
      for (const mode of ['redline', 'clean'] as const) {
        const result = await c.hub.exportForClient(c.docId, mode, LAWYER);
        assert.equal(result.leakAudit.passed, true, `${mode}: ${JSON.stringify(result.leakAudit.leaks)}`);
        const document = await (await JSZip.loadAsync(fs.readFileSync(result.outputPath))).file('word/document.xml')!.async('string');
        assert.ok(document.includes('Asystent Zarządu zatwierdza wykaz'), `${mode}: the contract text is in the file`);
        const lists = await inspect(c) as unknown as { clientExportBlockers: string[]; cleanExportBlockers: string[] };
        assert.deepEqual(mode === 'redline' ? lists.clientExportBlockers : lists.cleanExportBlockers, []);
      }
    });
  }

  test(`[${engine}] T-24 the assistant identity in an attribute still blocks, and the refusal names the file and the count`, async (t) => {
    const c = await caseIn(engine, 'Umowy');
    t.after(c.cleanup);
    const zip = await JSZip.loadAsync(await JSZip.loadAsync(fixtureBytes('umowa-lo')).then((z) => z.generateAsync({ type: 'uint8array' })));
    zip.file('docProps/core.xml', (await zip.file('docProps/core.xml')!.async('string')).replace(/<dc:creator>[^<]*<\/dc:creator>/, '<dc:creator>Asystent</dc:creator>'));
    const audit = await scanDocxZipForLeaks(await zip.generateAsync({ type: 'uint8array' }), ['Asystent'], fixtureBytes('umowa-lo'));
    assert.equal(audit.passed, false);
    assert.ok(audit.leaks.some((leak) => leak.file === 'docProps/core.xml' && leak.positionClass === 'author'));
  });
}

test('T-24 the scan separates what blocks (identity, metadata) from what it only reports (text, style)', async () => {
  const zip = new JSZip();
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document ${ns}><w:body><w:p><w:r><w:t>Asystent Zarządu i gpt-4</w:t></w:r></w:p></w:body></w:document>`);
  const empty = new JSZip();
  empty.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document ${ns}><w:body><w:p><w:r><w:t>Zarząd</w:t></w:r></w:p></w:body></w:document>`);
  const audit = await scanDocxZipForLeaks(await zip.generateAsync({ type: 'uint8array' }), ['Asystent', 'gpt-4'], await empty.generateAsync({ type: 'uint8array' }));
  assert.equal(audit.passed, true, JSON.stringify(audit.leaks));
  assert.deepEqual(audit.leaks, []);
  assert.deepEqual(audit.reported?.map((entry) => [entry.pattern, entry.positionClass, entry.addedOccurrences]), [['Asystent', 'text', 1], ['gpt-4', 'text', 1]]);
});
