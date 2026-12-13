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
import { testOnOoxml, pinnedEngine } from '../../tests/helpers/engine-pin';
import type { EngineKind } from '../core/engine-session';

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

async function open(t: TestContext, bytes: Buffer, mode: 'review' | 'draft' = 'review', engine: EngineKind | undefined = pinnedEngine()) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'lex-inline-'));
  t.after(() => fs.rm(dir, { recursive: true, force: true }));
  await fs.writeFile(path.join(dir, 'Próba.docx'), bytes);
  const hub = new LexDocxHubService(dir, 'Mecenas Testowy', engine);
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

testOnOoxml('Y1 przejścia przez kopię roboczą i eksport zachowują kolejność elementów i format fragmentów', async (t) => {
  const fixture = await fs.readFile(new URL('./fixtures/a1-libreoffice.docx', import.meta.url));
  const controls = '<w:endnoteReference w:id="3"/><w:br w:type="textWrapping"/><w:cr/>' +
    '<w:sym w:font="Symbol" w:char="F0A7"/><w:noBreakHyphen/><w:softHyphen/>' +
    '<w:drawing/><w:pict><v:rect/></w:pict>';
  const allInline = auditParagraph.replace('<w:tab/>', '<w:tab/>' + controls)
    .replace('</w:p>', '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>');
  const mixed = auditParagraph
    .replace('<w:t xml:space="preserve"> zapłaci karę</w:t>', '<w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> zapłaci karę</w:t>');
  const cases = [
    { name: 'sonda A1', bytes: await synthetic(auditParagraph), oldText: '10%', newText: '20%' },
    { name: 'elementy inline', bytes: await synthetic(allInline), oldText: '10%', newText: '20%' },
    { name: 'granica pogrubienia i kursywy', bytes: await synthetic(mixed), oldText: 'Wykonawca zapłaci', newText: 'Zamawiający pokryje' },
    { name: 'LibreOffice', bytes: fixture, oldText: '10%', newText: '20%' },
  ];
  for (const { name, bytes, oldText, newText } of cases) {
    const original = (await part(bytes))!;
    const expected = oldText.includes(' ')
      ? original.replace('Wykonawca', newText).replace(' zapłaci karę', ' karę')
      : original.replace(oldText, newText);
    const assertContent = async (file: string, xml: string, view?: 'before' | 'after') => {
      assert.deepEqual(paragraphContent((await part(file))!, view), paragraphContent(xml));
      for (const dependency of ['word/footnotes.xml', 'word/numbering.xml']) {
        assert.equal(await part(file, dependency), await part(bytes, dependency), dependency);
      }
    };
    for (const operation of ['reject', 'accept', 'comment', 'manual', 'export'] as const) {
      await t.test(name + ' / ' + operation, async (sub) => {
        const { hub, doc } = await open(sub, bytes, operation === 'manual' ? 'draft' : 'review');
        const args = { docId: doc.docId, anchorId: 'p_001' };
        if (operation === 'comment') {
          const result = await mcp(hub, 'propose_comment', { ...args, quote: oldText, body: 'Komentarz syntetyczny' });
          assert.equal(result.status, 'applied', JSON.stringify(result));
          const redline = await hub.exportForClient(doc.docId, 'redline', undefined, { assistantComments: 'include' });
          assert.match((await part(redline.outputPath))!, /<w:commentRangeStart\b/);
          await assertContent(redline.outputPath, original);
        } else if (operation === 'manual') {
          const text = doc.snapshot.anchors[0].visibleText;
          const { result } = await hub.applyManualEdit(doc.docId, args.anchorId, text.replace(oldText, newText));
          assert.equal(result.status, 'applied', JSON.stringify(result));
          const redline = await hub.exportForClient(doc.docId, 'redline');
          await assertContent(redline.outputPath, expected);
        } else {
          const result = await mcp(hub, 'propose_edit', { ...args, oldText, newText, reason: 'Próba syntetyczna' });
          assert.equal(result.status, 'applied', JSON.stringify(result));
          if (operation === 'export') {
            const redline = await hub.exportForClient(doc.docId, 'redline');
            assert.equal(redline.outputFileName, 'Próba.klient.docx');
            assert.match((await part(redline.outputPath))!, /<w:ins w:id="\d+" w:author="Mecenas Testowy"/);
            await assertContent(redline.outputPath, original, 'before');
            await assertContent(redline.outputPath, expected, 'after');
            const clean = await hub.exportForClient(doc.docId, 'clean');
            assert.equal(clean.outputFileName, 'Próba.final.docx');
            assert.doesNotMatch((await part(clean.outputPath))!, /<w:(?:ins|del)\b/);
            await assertContent(clean.outputPath, expected);
          } else {
            // Reopen the working copy so the test exercises revision parsing as well as rendering.
            const freshHub = new LexDocxHubService(path.dirname(doc.model.originalPath), 'Mecenas Testowy', pinnedEngine());
            const reopened = await freshHub.openDocument('Próba.docx');
            assert.equal(reopened.snapshot.trackedChanges.length, 1);
            const { result: decision } = await freshHub.resolveChange(reopened.docId, reopened.snapshot.trackedChanges[0].changeId, operation);
            assert.equal(decision.status, 'applied', JSON.stringify(decision));
            const redline = await freshHub.exportForClient(reopened.docId, 'redline');
            assert.doesNotMatch((await part(redline.outputPath))!, /<w:(?:ins|del)\b/);
            await assertContent(redline.outputPath, operation === 'accept' ? expected : original);
          }
        }
      });
    }
  }
});

testOnOoxml('Y1 strażnik wskazuje konkretny nieobsługiwany element i zostawia kopię roboczą bez zmian', async (t) => {
  const unsupported = '<w:ptab w:alignment="left" w:relativeTo="margin" w:leader="none"/>';
  const revision = '<w:ins w:id="55" w:author="Asystent"><w:r><w:t>Dopisek</w:t></w:r></w:ins>';
  const bytes = await synthetic(auditParagraph.replace('<w:tab/>', unsupported).replace('</w:p>', revision + '</w:p>'));
  const { hub, doc } = await open(t, bytes);
  await hub.saveWorkingCopy(doc.docId);
  const before = await part(doc.model.workingPath);
  assert.match(before!, /<w:ptab\b/);
  const args = { docId: doc.docId, anchorId: 'p_001' };
  const expected = 'Nie można przepisać akapitu p_001. TropWord wykrył nieobsługiwany element OOXML w:ptab.';
  const edit = await mcp(hub, 'propose_edit', { ...args, oldText: '10%', newText: '20%', reason: 'Próba syntetyczna' });
  assert.equal(edit.status, 'rejected');
  assert.equal(edit.reason, expected);
  const comment = await mcp(hub, 'propose_comment', { ...args, quote: '10%', body: 'Próba syntetyczna' });
  assert.equal(comment.status, 'rejected');
  assert.equal(comment.reason, expected);
  const manual = await hub.applyManualEdit(doc.docId, args.anchorId, doc.snapshot.anchors[0].visibleText.replace('10%', '20%'));
  assert.equal(manual.result.status, 'rejected');
  assert.equal(manual.result.reason, expected.replace('p_001', 'akapit 1'));
  for (const action of ['accept', 'reject'] as const) {
    const { result } = await hub.resolveChange(doc.docId, doc.snapshot.trackedChanges[0].changeId, action);
    assert.equal(result.status, 'rejected');
    assert.equal(result.reason, expected);
  }
  assert.equal(await part(doc.model.workingPath), before);
  const clean = await hub.exportForClient(doc.docId, 'clean');
  assert.equal((await part(clean.outputPath))!.includes(unsupported), true);
});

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

testOnOoxml('Y1 odrzucenie po ponownym otwarciu przywraca tekst po obu stronach zakładki', async (t) => {
  const bookmark = '<w:bookmarkStart w:id="40" w:name="próba"/><w:bookmarkEnd w:id="40"/>';
  const bytes = await synthetic('<w:p><w:r><w:t>Przed</w:t></w:r>' + bookmark +
    '<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> i po</w:t></w:r></w:p>');
  const { hub, doc } = await open(t, bytes);
  const proposed = await mcp(hub, 'propose_edit', {
    docId: doc.docId, anchorId: 'p_001', oldText: 'Przed i po', newText: 'Zastąpiono', reason: 'Próba syntetyczna',
  });
  assert.equal(proposed.status, 'applied', JSON.stringify(proposed));
  const freshHub = new LexDocxHubService(path.dirname(doc.model.originalPath), 'Mecenas Testowy', pinnedEngine());
  const reopened = await freshHub.openDocument('Próba.docx');
  assert.equal(reopened.snapshot.trackedChanges.length, 1);
  assert.equal(reopened.snapshot.trackedChanges[0].oldText, 'Przed i po');
  const { result } = await freshHub.resolveChange(reopened.docId, reopened.snapshot.trackedChanges[0].changeId, 'reject');
  assert.equal(result.status, 'applied', JSON.stringify(result));
  assert.equal(await part(reopened.model.workingPath), await part(bytes));
});

// R5b-1: typography exists on folio too, so this test runs on both engines.
testOnOoxml('Y1 typografia widzi tekst po obu stronach granicy formatowania', (t) => typographyAcrossFormatting(t, pinnedEngine()));
test('[folio] Y1 typografia widzi tekst po obu stronach granicy formatowania', (t) => typographyAcrossFormatting(t, 'folio'));

async function typographyAcrossFormatting(t: TestContext, engine: EngineKind | undefined) {
  const source = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>"Cena 10</w:t></w:r>' +
    '<w:r><w:t xml:space="preserve"> </w:t></w:r>' +
    '<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">  PLN"</w:t></w:r><w:r><w:tab/></w:r></w:p>';
  const bytes = await synthetic(source);
  const { hub, doc } = await open(t, bytes, 'draft', engine);
  const result = await mcp(hub, 'apply_typography', { docId: doc.docId, scope: 'full_clean_no_track_changes' });
  assert.equal(result.status, 'applied', JSON.stringify(result));
  const expected = await synthetic(source.replace('"Cena', '„Cena').replace('> </w:t>', '>\u00a0</w:t>').replace('  PLN"', 'PLN”'));
  assert.deepEqual(paragraphContent((await part(doc.model.workingPath))!), paragraphContent((await part(expected))!));
}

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
