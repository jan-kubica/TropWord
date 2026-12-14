import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test, { type TestContext } from 'node:test';
import JSZip from 'jszip';
import { unescapeXml } from '../core/xml-text';
import { indexXmlElements, type XmlElementSpan } from '../core/xml-spans';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const auditParagraph = '<w:p><w:r><w:t xml:space="preserve">Strony ustalają, że </w:t></w:r>' +
  '<w:r><w:rPr><w:b/></w:rPr><w:t>Wykonawca</w:t></w:r>' +
  '<w:r><w:t xml:space="preserve"> zapłaci karę</w:t></w:r>' +
  '<w:r><w:footnoteReference w:id="2"/></w:r>' +
  '<w:r><w:tab/><w:t xml:space="preserve">w wysokości 10% wynagrodzenia.</w:t></w:r></w:p>';

async function synthetic(paragraph: string) {
  const zip = new JSZip();
  zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml">' +
    '<w:body>' + paragraph + '</w:body></w:document>');
  return (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' });
}

async function open(t: TestContext, bytes: Buffer, mode: 'review' | 'draft' = 'review') {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-inline-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, 'Próba.docx'), bytes);
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy');
  const doc = await hub.openDocument('Próba.docx', mode);
  return { hub, doc };
}

async function mcp(hub: LexDocxHubService, tool: string, args: Record<string, unknown>) {
  return await hub.executeMcpTool(tool, args) as { status: string; reason?: string };
}

async function part(bytes: Buffer | string, name = 'word/document.xml') {
  const zip = await JSZip.loadAsync(typeof bytes === 'string' ? await fs.readFile(bytes) : bytes);
  return zip.file(name)?.async('string');
}

function paragraphContent(xml: string, view: 'before' | 'after' = 'after') {
  const paragraph = indexXmlElements(xml)[0].children.find((el) => el.name === 'w:body')!.children[0];
  const raw = (el: XmlElementSpan) => xml.slice(el.start, el.end);
  const content: Array<{ format?: string; text?: string; xml?: string }> = [];
  function visit(el: XmlElementSpan) {
    if (el.name === 'w:ins' || el.name === 'w:del') {
      if ((el.name === 'w:ins') === (view === 'after')) el.children.forEach(visit);
    } else if (el.name === 'w:r') {
      const properties = el.children.find((child) => child.name === 'w:rPr');
      const format = xml.slice(el.start, el.openEnd).replace(/\s+w:rsid\w*="[^"]*"/g, '') +
        (properties ? raw(properties) : '');
      for (const child of el.children) {
        if (child.name === 'w:rPr' || child.name === 'w:commentReference') continue;
        if (child.name === 'w:t' || child.name === 'w:delText') {
          const text = unescapeXml(xml.slice(child.openEnd, child.closeStart));
          const last = content.at(-1);
          // Word can split a run into adjacent runs with the same properties.
          if (last?.text !== undefined && last.format === format) last.text += text;
          else content.push({ format, text });
        } else {
          content.push({ format, xml: raw(child) });
        }
      }
    } else if (!/^w:commentRange(?:Start|End)$/.test(el.name)) {
      content.push({ xml: raw(el) });
    }
  }
  paragraph.children.forEach(visit);
  return content;
}

test('Y1 zmiana przecinająca przypis jest odrzucana, a zmiany kończące się przy nim są dozwolone', async (t) => {
  // A footnote has no characters in the visible text used to locate oldText.
  const bytes = await synthetic(auditParagraph.replace('<w:tab/>', ''));
  const { hub, doc } = await open(t, bytes);
  const propose = (oldText: string, newText: string) => mcp(hub, 'propose_edit', {
    docId: doc.docId, anchorId: 'p_001', oldText, newText, reason: 'Próba syntetyczna',
  });
  const result = await propose('karęw wysokości', 'opłatę');
  assert.equal(result.status, 'rejected');
  assert.equal(result.reason, 'Nie można zastosować edycji. Zakres przecina nietekstowy element OOXML w:footnoteReference.');
  assert.equal((await propose('karę', 'opłatę')).status, 'applied');
});

test('Y1 typografia widzi tekst po obu stronach granicy formatowania', async (t) => {
  const source = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>"Cena 10</w:t></w:r>' +
    '<w:r><w:t xml:space="preserve"> </w:t></w:r>' +
    '<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">  PLN"</w:t></w:r><w:r><w:tab/></w:r></w:p>';
  const bytes = await synthetic(source);
  const { hub, doc } = await open(t, bytes, 'draft');
  const result = await mcp(hub, 'apply_typography', { docId: doc.docId, scope: 'full_clean_no_track_changes' });
  assert.equal(result.status, 'applied', JSON.stringify(result));
  const expected = await synthetic(source.replace('"Cena', '„Cena').replace('> </w:t>', '>\u00a0</w:t>').replace('  PLN"', 'PLN”'));
  assert.deepEqual(paragraphContent((await part(doc.model.workingPath))!), paragraphContent((await part(expected))!));
});

test('Y1 strażnik wskazuje miejsce treści XML pominiętej przez indeks elementów', async (t) => {
  for (const [source, place] of [
    [auditParagraph.replace('<w:p>', '<w:p><!-- komentarz XML -->'), 'akapitu w:p'],
    [auditParagraph.replace('<w:r>', '<w:r><?synthetic test?>'), 'runu w:r'],
  ]) {
    const { hub, doc } = await open(t, await synthetic(source));
    const result = await mcp(hub, 'propose_edit', {
      docId: doc.docId, anchorId: 'p_001', oldText: '10%', newText: '20%', reason: 'Próba syntetyczna',
    });
    assert.equal(result.status, 'rejected');
    assert.equal(result.reason, `Nie można przepisać akapitu p_001. TropWord wykrył treść XML poza elementami ${place}.`);
  }
});
