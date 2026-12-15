/**
 * Break-it round 1, item 2: deleting the whole text of the LAST paragraph of a multi-paragraph document was always
 * refused ("zapis zmieniłby akapit spoza zakresu operacji") while the first, a middle and the only paragraph worked.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import { buildDeterministicDocx } from '../../tests/helpers/r-tc-fixtures';

const LAWYER = 'r.pr. Testowa Prawniczka';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function threeParagraphs(plain: string[]): Promise<Buffer> {
  const body = plain.map((text, i) => `<w:p w14:paraId="1000000${i + 1}" w14:textId="77777777"><w:r><w:t>${text}</w:t></w:r></w:p>`).join('');
  return buildDeterministicDocx({
    parts: {
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
    },
  });
}

async function documentXml(file: string): Promise<string> {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  return zip.file('word/document.xml')!.async('string');
}

const texts = ['Pierwszy akapit umowy.', 'Drugi akapit umowy.', 'Trzeci ostatni akapit umowy.'];

for (const which of [1, 2, 3]) {
  test(`break-it 1.2: deleting the whole text of paragraph ${which} of 3 is applied, tracked, and can be accepted or rejected`, async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-bi2-'));
    try {
      fs.writeFileSync(path.join(dir, 'umowa.docx'), await threeParagraphs(texts));
      const hub = new LexDocxHubService(dir, LAWYER);
      const opened = await hub.openDocument('umowa.docx', 'review');
      const anchorId = `p_00${which}`;
      const text = texts[which - 1]!;
      const out = await hub.executeMcpTool('propose_edit', {
        docId: opened.docId, anchorId, oldText: text, newText: '', reason: 'Usunięcie akapitu.', legalBasis: [],
      }) as { status: string; changeId?: string; reason?: string };
      assert.equal(out.status, 'applied', out.reason);

      // the text is tracked as deleted in the working copy, the other paragraphs are untouched
      const xml = await documentXml(opened.model.workingPath);
      assert.match(xml, new RegExp(`<w:del\\b[^>]*>(?:(?!</w:del>).)*${text}`, 's'));
      // the other paragraphs keep their text (a paragraph mark next to the deleted text may be tracked as deleted: that is how Word joins them)
      for (const other of texts.filter((_, i) => i !== which - 1)) assert.doesNotMatch(xml, new RegExp(`<w:delText[^>]*>${other}`));

      // reopen from disk: the deletion is still there
      const hub2 = new LexDocxHubService(dir, LAWYER);
      const reopened = await hub2.openDocument('umowa.docx', 'review');
      const inspected = await hub2.executeMcpTool('inspect_document', { docId: reopened.docId }) as { trackedChanges: Array<{ changeId: string; kind: string; oldText?: string; author: string }> };
      const deletion = inspected.trackedChanges.find((change) => change.author === 'Asystent' && (change.oldText ?? '').includes(text.slice(0, 12)));
      assert.ok(deletion, 'the deletion is listed after reopening');

      const rejected = await hub2.resolveChange(reopened.docId, deletion.changeId, 'reject');
      assert.equal(rejected.result.status, 'applied', JSON.stringify(rejected.result));
      const afterReject = await documentXml(reopened.model.workingPath);
      assert.doesNotMatch(afterReject, /<w:del\b/);
      for (const t of texts) assert.match(afterReject, new RegExp(t));
      assert.equal((afterReject.match(/<w:p\b/g) ?? []).length, 3);

      // delete again and accept: the paragraph is gone, the rest stays
      const again = await hub2.executeMcpTool('propose_edit', {
        docId: reopened.docId, anchorId, oldText: text, newText: '', reason: 'Usunięcie akapitu.', legalBasis: [],
      }) as { status: string; changeId?: string; reason?: string };
      assert.equal(again.status, 'applied', again.reason);
      const inspected2 = await hub2.executeMcpTool('inspect_document', { docId: reopened.docId }) as { trackedChanges: Array<{ changeId: string; oldText?: string; author: string }> };
      const ids = inspected2.trackedChanges.filter((change) => change.author === 'Asystent').map((change) => change.changeId);
      assert.ok(ids.length > 0);
      for (const id of ids) {
        const accepted = await hub2.resolveChange(reopened.docId, id, 'accept');
        assert.ok(['applied', 'rejected'].includes(accepted.result.status));
      }
      const afterAccept = await documentXml(reopened.model.workingPath);
      assert.doesNotMatch(afterAccept, /<w:del\b/);
      assert.doesNotMatch(afterAccept, new RegExp(text));
      for (const other of texts.filter((_, i) => i !== which - 1)) assert.match(afterAccept, new RegExp(other));
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
}
