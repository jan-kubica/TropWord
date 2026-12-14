import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const author = 'Anna Nowak';
const lawyer = 'r.pr. Jan Kowalski';

async function writePackage(dir: string, fileName: string, body: string, extras: Record<string, string> = {}): Promise<void> {
  const zip = new JSZip();
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body>${body}</w:body></w:document>`);
  for (const [name, xml] of Object.entries(extras)) zip.file(name, xml);
  fs.writeFileSync(path.join(dir, fileName), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
}

function packageBytes(dir: string, fileName: string): Buffer {
  const working = path.join(dir, fileName.replace(/\.docx$/i, '.asystent.docx'));
  return fs.readFileSync(fs.existsSync(working) ? working : path.join(dir, fileName));
}

async function part(bytes: Buffer, name: string): Promise<string> {
  const zip = await JSZip.loadAsync(bytes);
  return (await zip.file(name)?.async('string')) ?? '';
}

test('N1 merge-gate inputs keep foreign markup byte-identical or refuse without writing', async () => {
  const failures: string[] = [];
  const nestedDel =
    `<w:p><w:r><w:t>Wstęp </w:t></w:r>` +
    `<w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z">` +
    `<w:r><w:t>Tekst </w:t></w:r>` +
    `<w:del w:id="2" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:r><w:delText>CudzeUsuniecie</w:delText></w:r></w:del>` +
    `</w:ins></w:p>`;
  const foreignDel = `<w:del w:id="2" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:r><w:delText>CudzeUsuniecie</w:delText></w:r></w:del>`;

  async function check(
    id: string,
    fileName: string,
    body: string,
    extras: Record<string, string>,
    run: (hub: LexDocxHubService, docId: string) => Promise<unknown>,
    foreignOk: (xmlByPart: Map<string, string>, result: unknown) => boolean,
    watched: string[],
  ): Promise<void> {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-n1-'));
    try {
      await writePackage(dir, fileName, body, extras);
      const hub = new LexDocxHubService(dir, lawyer);
      const opened = await hub.openDocument(fileName);
      const before = packageBytes(dir, fileName);
      const beforeExport = fs.readdirSync(dir);
      let refused = false;
      let result: unknown;
      try {
        result = await run(hub, opened.docId);
        const status = result && typeof result === 'object' && 'status' in result ? String(result.status) : '';
        const accepted = result && typeof result === 'object' && 'acceptedCount' in result ? Number(result.acceptedCount) : undefined;
        if (status === 'rejected' || accepted === 0) refused = true;
      } catch {
        refused = true;
      }
      const after = packageBytes(dir, fileName);
      const wroteExport = fs.readdirSync(dir).some((name) => !beforeExport.includes(name) && name.endsWith('.docx'));
      if (refused) {
        if (!before.equals(after) || wroteExport) failures.push(`${id}: odmowa zmieniła bajty`);
        return;
      }
      const xmlByPart = new Map<string, string>();
      for (const name of watched) xmlByPart.set(name, await part(after, name));
      if (!foreignOk(xmlByPart, result)) failures.push(`${id}: cudzy zapis nie jest identyczny`);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }

  await check('MG1-accept', 'mg1-accept.docx', nestedDel, {}, async (hub, docId) => {
    const res = await hub.resolveChange(docId, 'chg_1', 'accept');
    return res.result;
  }, (parts) => parts.get('word/document.xml')!.includes(foreignDel), ['word/document.xml']);

  await check('MG1-reject', 'mg1-reject.docx', nestedDel, {}, async (hub, docId) => {
    const res = await hub.resolveChange(docId, 'chg_1', 'reject');
    return res.result;
  }, (parts) => parts.get('word/document.xml')!.includes(foreignDel), ['word/document.xml']);

  await check('MG1-bulk-accept', 'mg1-bulk.docx', nestedDel, {}, async (hub, docId) => hub.acceptAllChanges(docId, 'Asystent'), (parts) => parts.get('word/document.xml')!.includes(foreignDel), ['word/document.xml']);

  const nestedRpr =
    `<w:p><w:r><w:t>Wstęp </w:t></w:r>` +
    `<w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z">` +
    `<w:r><w:rPr><w:b/><w:rPrChange w:id="3" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>Zapis</w:t></w:r>` +
    `</w:ins></w:p>`;
  const foreignRpr = `<w:rPrChange w:id="3" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:rPr/></w:rPrChange>`;
  await check('MG1-reject-rpr', 'mg1-rpr.docx', nestedRpr, {}, async (hub, docId) => {
    const res = await hub.resolveChange(docId, 'chg_1', 'reject');
    return res.result;
  }, (parts) => parts.get('word/document.xml')!.includes(foreignRpr), ['word/document.xml']);

  const nestedInDel =
    `<w:p><w:r><w:t>Zostaje </w:t></w:r>` +
    `<w:del w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z">` +
    `<w:ins w:id="2" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:r><w:delText>CudzeWstawienie</w:delText></w:r></w:ins>` +
    `</w:del></w:p>`;
  const foreignIns = `<w:ins w:id="2" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:r><w:delText>CudzeWstawienie</w:delText></w:r></w:ins>`;
  await check('MG2-clean', 'mg2.docx', nestedInDel, {}, async (hub, docId) => {
    const out = await hub.exportForClient(docId, 'clean');
    return { output: await part(fs.readFileSync(out.outputPath), 'word/document.xml') };
  }, (_parts, result) => {
    const output = result && typeof result === 'object' && 'output' in result ? String(result.output) : '';
    return output.includes(foreignIns);
  }, ['word/document.xml']);

  const comments = (text: string, who = author) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${ns}><w:comment w:id="7" w:author="${who}" w:date="2026-01-01T11:00:00Z" w:initials="AN"><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:comment></w:comments>`;

  const bookmarkBody =
    `<w:p><w:r><w:t>A </w:t></w:r>` +
    `<w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z">` +
    `<w:bookmarkStart w:id="0" w:name="b1"/>` +
    `<w:r><w:rPr><w:rPrChange w:id="3" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>Zapis</w:t></w:r>` +
    `<w:bookmarkEnd w:id="0"/></w:ins></w:p>`;
  await check('MG3a', 'mg3a.docx', bookmarkBody, {}, async (hub, docId) => {
    const res = await hub.resolveChange(docId, 'chg_1', 'reject');
    return res.result;
  }, (parts) => parts.get('word/document.xml')!.includes(foreignRpr), ['word/document.xml']);

  const partial =
    `<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>A </w:t></w:r>` +
    `<w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z">` +
    `<w:r><w:t>Tekst</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>` +
    `</w:ins></w:p>`;
  await check('MG3b-body', 'mg3b.docx', partial, { 'word/comments.xml': comments('Uwaga cudza') }, async (hub, docId) => {
    const res = await hub.resolveChange(docId, 'chg_1', 'reject');
    return res.result;
  }, (parts) => {
    const xml = parts.get('word/document.xml')!;
    return xml.includes('<w:commentRangeStart w:id="7"/>') && xml.includes('<w:commentRangeEnd w:id="7"/>') && xml.includes('<w:commentReference w:id="7"/>');
  }, ['word/document.xml']);

  const footer =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${ns}><w:p><w:r><w:t>Stopka </w:t></w:r>` +
    `<w:ins w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z">` +
    `<w:commentRangeStart w:id="7"/><w:r><w:t>Tekst</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>` +
    `</w:ins></w:p></w:ftr>`;
  await check('MG3b-footer', 'mg3b-f.docx', '<w:p><w:r><w:t>Treść</w:t></w:r></w:p>', {
    'word/comments.xml': comments('Uwaga w stopce'),
    'word/footer1.xml': footer,
  }, async (hub, docId) => {
    const snapshot = (await hub.executeMcpTool('inspect_document', { docId })) as { trackedChanges: Array<{ changeId: string; partName?: string }> };
    const found = snapshot.trackedChanges.find((item) => item.partName === 'word/footer1.xml');
    if (!found) return { status: 'rejected' };
    const res = await hub.resolveChange(docId, found.changeId, 'reject');
    return res.result;
  }, (parts) => {
    const xml = parts.get('word/footer1.xml')!;
    return xml.includes('<w:commentRangeStart w:id="7"/>') && xml.includes('<w:commentReference w:id="7"/>');
  }, ['word/footer1.xml']);

  const splitFooter =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${ns}><w:p>` +
    `<w:ins w:id="1" w:author="${author}"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:ins>` +
    `<w:r><w:t>12</w:t></w:r>` +
    `<w:ins w:id="2" w:author="${author}"><w:commentRangeStart w:id="7"/><w:r><w:t>Komentowany</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins></w:p></w:ftr>`;
  await check('MG3c', 'mg3c.docx', '<w:p><w:r><w:t>Treść</w:t></w:r></w:p>', {
    'word/comments.xml': comments('Komentarz Ewy', 'Ewa Lis'),
    'word/footer1.xml': splitFooter,
  }, async (hub, docId) => {
    const snapshot = (await hub.executeMcpTool('inspect_document', { docId })) as { trackedChanges: Array<{ changeId: string }> };
    const found = snapshot.trackedChanges.find((item) => item.changeId.endsWith(':w:ins:1'));
    if (!found) return { status: 'rejected' };
    const res = await hub.resolveChange(docId, found.changeId, 'reject');
    return res.result;
  }, (parts) => {
    const xml = parts.get('word/footer1.xml')!;
    return xml.includes('<w:commentRangeStart w:id="7"/>') && xml.includes('<w:commentReference w:id="7"/>');
  }, ['word/footer1.xml']);

  const editRun =
    `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Wstęp </w:t></w:r>` +
    `<w:r><w:rPr><w:b/><w:rPrChange w:id="5" w:author="${author}" w:date="2026-01-01T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>klauzula</w:t></w:r></w:p>`;
  const keptRpr = `<w:rPrChange w:id="5" w:author="${author}" w:date="2026-01-01T10:00:00Z"><w:rPr/></w:rPrChange>`;
  await check('MG4a', 'mg4a.docx', editRun, {}, async (hub, docId) => hub.executeMcpTool('propose_edit', {
    docId, anchorId: 'p_001', oldText: 'Wstęp', newText: 'Wprowadzenie', reason: 'Korekta',
  }), (parts) => parts.get('word/document.xml')!.includes(keptRpr), ['word/document.xml']);

  const editOther =
    `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="5" w:author="${author}" w:date="2026-01-01T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>Wstęp </w:t></w:r>` +
    `<w:r><w:t>klauzula</w:t></w:r></w:p>`;
  await check('MG4b', 'mg4b.docx', editOther, {}, async (hub, docId) => hub.executeMcpTool('propose_edit', {
    docId, anchorId: 'p_001', oldText: 'klauzula', newText: 'postanowienie', reason: 'Korekta',
  }), (parts) => (parts.get('word/document.xml')!.match(/<w:rPrChange\b/g) ?? []).length === 1, ['word/document.xml']);

  const paraMark =
    `<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="Asystent" w:date="2026-01-01T10:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Akapit 1</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:pPrChange w:id="2" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Akapit 2</w:t></w:r></w:p>`;
  const foreignPpr = `<w:pPrChange w:id="2" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange>`;
  await check('MG5', 'mg5.docx', paraMark, {}, async (hub, docId) => {
    const snapshot = (await hub.executeMcpTool('inspect_document', { docId })) as { trackedChanges: Array<{ changeId: string; author: string }> };
    const change = snapshot.trackedChanges.find((item) => item.author === 'Asystent');
    if (!change) return { status: 'rejected' };
    const res = await hub.resolveChange(docId, change.changeId, 'accept');
    return res.result;
  }, (parts) => parts.get('word/document.xml')!.includes(foreignPpr), ['word/document.xml']);

  const redlineBody =
    `<w:p><w:pPr><w:pPrChange w:id="2" w:author="${author}" w:date="2026-01-01T11:00:00Z"><w:pPr w:rsidR="00AA11BB"><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr>` +
    `<w:customXmlInsRangeStart w:id="3" w:author="${author}" w:rsidR="00CC22DD"/>` +
    `<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:r><w:t>Kontrolka</w:t></w:r></w:sdtContent></w:sdt>` +
    `<w:customXmlInsRangeEnd w:id="3"/>` +
    `<w:r><w:t> tekst</w:t></w:r></w:p>`;
  await check('MG6', 'mg6.docx', redlineBody, {}, async (hub, docId) => {
    const out = await hub.exportForClient(docId, 'redline');
    return { xml: await part(fs.readFileSync(out.outputPath), 'word/document.xml') };
  }, (_parts, result) => {
    const xml = result && typeof result === 'object' && 'xml' in result ? String(result.xml) : '';
    return xml.includes('w:rsidR="00AA11BB"') && xml.includes('w:rsidR="00CC22DD"');
  }, ['word/document.xml']);

  assert.deepEqual(failures, []);
});
