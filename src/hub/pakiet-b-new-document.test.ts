import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { LexDocxHubService } from './hub-service';
import { validateNewDocumentFileName } from '../components/NewDocumentModal';

const lawyer = 'r.pr. Jan Kowalski';

test('P1-7c: "Nowy dokument" refusals ask to rename the new document; uploads keep the upload wording', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-new-doc-msg-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, lawyer, 'folio');
  t.after(() => hub.close());

  await hub.createDocumentFromTemplate({ fileName: 'Umowa_nowa', template: 'blank', fontPreset: 'calibri' });

  const duplicate = await hub
    .createDocumentFromTemplate({ fileName: 'Umowa_nowa.docx', template: 'blank', fontPreset: 'calibri' })
    .then(() => '', (error: Error) => error.message);
  assert.match(duplicate, /już istnieje w katalogu roboczym/);
  assert.match(duplicate, /Zmień nazwę nowego dokumentu\.$/);
  assert.doesNotMatch(duplicate, /wgrywanego/);

  for (const ending of ['.asystent', '.klient', '.final', '.redline']) {
    const reserved = await hub
      .createDocumentFromTemplate({ fileName: `Test${ending}.docx`, template: 'blank', fontPreset: 'calibri' })
      .then(() => '', (error: Error) => error.message);
    assert.match(reserved, /kończy się na/, ending);
    assert.match(reserved, /Zmień nazwę nowego dokumentu\.$/, ending);
    assert.doesNotMatch(reserved, /wgrywanego|wgranie/, ending);
  }

  // Upload path is byte-for-byte what it was.
  const bytes = fs.readFileSync(path.join(dir, 'Umowa_nowa.docx'));
  const uploadDuplicate = await hub
    .saveUploadedDocx('Umowa_nowa.docx', bytes, { overwrite: false })
    .then(() => '', (error: Error) => error.message);
  assert.match(uploadDuplicate, /nie nadpisano go\. Zmień nazwę wgrywanego pliku\.$/);
  const uploadReserved = await hub
    .saveUploadedDocx('Test.final.docx', bytes)
    .then(() => '', (error: Error) => error.message);
  assert.match(uploadReserved, /więc wgranie pod tą nazwą mogłoby ją zastąpić; plik nie został zapisany\. Zmień nazwę wgrywanego pliku\.$/);
});

test('QA R2 P2-12: "Nowy dokument" refuses path separators and forbidden characters instead of silently sanitizing to c_.docx', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-new-doc-badname-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, lawyer, 'folio');
  t.after(() => hub.close());

  for (const bad of ['a/b\\c?.docx', 'folder/umowa.docx', 'umowa?test.docx', 'a:b.docx', '.docx', '...']) {
    assert.ok(validateNewDocumentFileName(bad) !== null, `UI validator must reject ${bad}`);
    await assert.rejects(
      () => hub.createDocumentFromTemplate({ fileName: bad, template: 'blank', fontPreset: 'calibri' }),
      /nie może zawierać|niedozwolone znaki|właściwą nazwę/,
      `hub must reject ${bad}`,
    );
  }
  assert.equal(validateNewDocumentFileName('Łódź_Umowa-2026.docx'), null);
  assert.equal(fs.readdirSync(dir).length, 0, 'no silently sanitized file like c_.docx was created');
});
