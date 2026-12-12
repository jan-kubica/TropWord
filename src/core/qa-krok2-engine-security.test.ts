/**
 * QA Round 2 Krok 2 regression tests:
 * - P0-2 footnote: propose_insert_paragraph with style "ListParagraph" on LibreOffice templates (umowa-lo.docx)
 *   injects ListParagraph into word/styles.xml cleanly instead of failing with missingStyle (review + draft, middle + tail).
 * - P1-5: paragraphs with hidden runs (<w:vanish/>, <w:specVanish/>, <w:webHidden/>) stay addressable for visible-text
 *   propose_edit / propose_comment while preserving hidden XML untouched, and editing/commenting on hidden text itself
 *   is refused with an honest Polish message (never misleading "unpaired").
 * - P2-8: bidi override/embedding/isolate characters (U+202A-U+202E, U+2066-U+2069) are rejected in MCP edits/inserts/comments
 *   (while LRM/RLM U+200E/U+200F stay allowed) and flagged as pre_send warnings in runLegalAudit.
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { LexDocxHubService } from '../hub/hub-service';
import { assertWellFormedDocxXml } from '../hub/docx-validation';
import { validateInsertParagraph, validateProposeComment, validateProposeEdit } from './anchor-validator';
import { parseDocxBuffer } from './ooxml-engine';
import { runLegalAudit } from './legal-audit';
import { findHiddenText } from './hidden-text';
import type { ApplyResult, DocumentSnapshot } from './types';

const LAWYER = 'r.pr. Jan Kowalski';
const FIXTURE = path.resolve(import.meta.dirname, '..', '..', 'tests', 'fixtures', 'edytor', 'umowa-lo.docx');
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

async function docxFromBody(bodyXml: string): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  );
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
  );
  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${W_NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_NS}><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

function paragraphStyles(xml: string): Array<{ style: string; text: string }> {
  const out: Array<{ style: string; text: string }> = [];
  for (const m of xml.matchAll(/<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g)) {
    const body = m[1];
    const style = /<w:pStyle\s+w:val="([^"]+)"/.exec(body)?.[1] ?? '(none)';
    const text = [...body.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)].map((t) => t[1]).join('');
    out.push({ style, text });
  }
  return out;
}

function setupHub(t: TestContext, engine?: 'folio' | 'ooxml') {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-krok2-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hub = new LexDocxHubService(dir, LAWYER, engine);
  t.after(() => hub.close());
  return { dir, hub };
}

for (const mode of ['review', 'draft'] as const) {
  test(`QA R2 ListParagraph on umowa-lo (${mode}): middle and tail chain Heading1 -> ListParagraph -> Normal`, async (t) => {
    const { dir, hub } = setupHub(t, 'folio');
    fs.copyFileSync(FIXTURE, path.join(dir, 'umowa-lo.docx'));
    const opened = await hub.openDocument('umowa-lo.docx', mode);

    const rMid = (await hub.executeMcpTool('propose_insert_paragraph', {
      docId: opened.docId,
      afterAnchorId: 'p_003',
      text: 'Punkt listy w środku.',
      style: 'ListParagraph',
      reason: 'test ListParagraph middle',
    })) as ApplyResult;
    assert.equal(rMid.status, 'applied', rMid.reason);

    const snap = (await hub.executeMcpTool('inspect_document', { docId: opened.docId })) as DocumentSnapshot;
    let after = snap.anchors.filter((a) => a.kind === 'paragraph').at(-1)!.anchorId;

    const steps: Array<{ style: 'Heading1' | 'ListParagraph' | 'Normal'; text: string }> = [
      { style: 'Heading1', text: 'LP_TAIL_H1' },
      { style: 'ListParagraph', text: 'LP_TAIL_ITEM' },
      { style: 'Normal', text: 'LP_TAIL_NORMAL' },
    ];
    for (const step of steps) {
      const res = (await hub.executeMcpTool('propose_insert_paragraph', {
        docId: opened.docId,
        afterAnchorId: after,
        text: step.text,
        style: step.style,
        reason: `test ${step.style}`,
      })) as ApplyResult;
      assert.equal(res.status, 'applied', `${step.style}: ${res.reason}`);
      after = res.anchorId!;
    }

    const workingBytes = new Uint8Array(fs.readFileSync(path.join(dir, 'umowa-lo.asystent.docx')));
    await assertWellFormedDocxXml(workingBytes);
    const zip = await JSZip.loadAsync(workingBytes);
    if (hub.engine === 'folio') {
      const stylesXml = await zip.file('word/styles.xml')!.async('string');
      assert.match(stylesXml, /w:styleId="ListParagraph"/);
    }
    const docXml = await zip.file('word/document.xml')!.async('string');
    const paras = paragraphStyles(docXml);
    const midP = paras.find((p) => p.text.includes('Punkt listy w środku.'));
    assert.equal(midP?.style, 'ListParagraph');
    const tail = paras.filter((p) => p.text.startsWith('LP_TAIL_'));
    assert.deepEqual(
      tail.map((p) => [p.style, p.text]),
      [
        ['Heading1', 'LP_TAIL_H1'],
        ['ListParagraph', 'LP_TAIL_ITEM'],
        ['Normal', 'LP_TAIL_NORMAL'],
      ],
    );
  });
}

test('QA R2 P1-5: paragraph with w:vanish allows editing/commenting visible text, refuses hidden range, preserves vanish XML', async (t) => {
  const { dir, hub } = setupHub(t);
  const bytes = await docxFromBody(
    '<w:p>' +
      '<w:r><w:t xml:space="preserve">Umowę sporządzono w dwóch egzemplarzach.</w:t></w:r>' +
      '<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve"> TAJNY_UKRYTY</w:t></w:r>' +
      '<w:r><w:t xml:space="preserve"> Strony podpisują.</w:t></w:r>' +
    '</w:p>' +
    '<w:p>' +
      '<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Widoczny mimo vanish=0.</w:t></w:r>' +
    '</w:p>'
  );
  fs.writeFileSync(path.join(dir, 'vanish.docx'), bytes);
  const opened = await hub.openDocument('vanish.docx', 'review');

  assert.equal(opened.snapshot.anchors[0]!.hasHiddenText, true, 'anchor carrying w:vanish sets additive hasHiddenText');
  assert.equal(opened.snapshot.anchors[1]!.hasHiddenText, undefined, 'w:vanish w:val="0" is not hidden');

  // 1. Editing visible text BEFORE hidden run succeeds
  const rBefore = (await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: 'p_001',
    oldText: 'dwóch egzemplarzach',
    newText: 'trzech egzemplarzach',
    reason: 'zmiana liczby egzemplarzy',
  })) as ApplyResult;
  assert.equal(rBefore.status, 'applied', rBefore.reason);

  // 2. Editing visible text AFTER hidden run succeeds (offsets skip hidden run cleanly)
  const rAfter = (await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: 'p_001',
    oldText: 'Strony podpisują',
    newText: 'Strony zgodnie podpisują',
    reason: 'doprecyzowanie podpisu',
  })) as ApplyResult;
  assert.equal(rAfter.status, 'applied', rAfter.reason);

  // 3. Editing hidden text itself is refused with an honest Polish message (NOT unpaired!)
  const rHidden = (await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: 'p_001',
    oldText: 'TAJNY_UKRYTY',
    newText: 'JAWNY',
    reason: 'próba edycji ukrytego',
  })) as ApplyResult;
  assert.equal(rHidden.status, 'rejected');
  assert.match(rHidden.reason ?? '', /tekst ukryty/i);
  assert.doesNotMatch(rHidden.reason ?? '', /nie powiązano/i);

  // 4. Commenting on visible text works; commenting on hidden text is refused honestly
  const rComVis = (await hub.executeMcpTool('propose_comment', {
    docId: opened.docId,
    anchorId: 'p_001',
    quote: 'Umowę sporządzono',
    body: 'Komentarz do widocznego fragmentu.',
  })) as ApplyResult;
  assert.equal(rComVis.status, 'applied', rComVis.reason);

  const rComHid = (await hub.executeMcpTool('propose_comment', {
    docId: opened.docId,
    anchorId: 'p_001',
    quote: 'TAJNY_UKRYTY',
    body: 'Komentarz do ukrytego.',
  })) as ApplyResult;
  assert.equal(rComHid.status, 'rejected');
  assert.match(rComHid.reason ?? '', /tekst ukryty/i);

  // 5. Paragraph with w:vanish w:val="0" is editable normally
  const rOff = (await hub.executeMcpTool('propose_edit', {
    docId: opened.docId,
    anchorId: 'p_002',
    oldText: 'Widoczny',
    newText: 'W pełni widoczny',
    reason: 'test vanish=0',
  })) as ApplyResult;
  assert.equal(rOff.status, 'applied', rOff.reason);

  // 6. Hidden text run is still present and detected by R4g hidden-text guard
  const workingBytes = new Uint8Array(fs.readFileSync(path.join(dir, 'vanish.asystent.docx')));
  await assertWellFormedDocxXml(workingBytes);
  const hiddenFindings = await findHiddenText(workingBytes);
  assert.equal(hiddenFindings.length, 1);
  assert.ok(hiddenFindings[0]!.texts.some((txt) => txt.includes('TAJNY_UKRYTY')));
});

test('QA R2 P2-8: bidi Trojan-Source control chars rejected in MCP inputs, LRM/RLM allowed, pre_send audit flags existing docs', async () => {
  const bytes = await docxFromBody(
    '<w:p><w:r><w:t>Kwota wynagrodzenia wynosi 1000 zł.</w:t></w:r></w:p>' +
    `<w:p><w:r><w:t>Podejrzany fragment \u202Eodwrócony w umowie.</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t>Poprawny znak LRM \u200E oraz RLM \u200F.</w:t></w:r></w:p>`
  );
  const model = await parseDocxBuffer(new Uint8Array(bytes), { docId: 'bidi_doc', fileName: 'bidi.docx' });

  for (const ch of ['\u202E', '\u202A', '\u2066', '\u2069']) {
    const editRes = validateProposeEdit(model, {
      docId: 'bidi_doc', anchorId: 'p_001', oldText: '1000 zł', newText: `2000${ch} zł`, reason: 'test',
    });
    assert.equal(editRes.ok, false, `edit should reject U+${ch.charCodeAt(0).toString(16)}`);
    assert.match(editRes.reason, /Trojan-Source|kierunkiem tekstu/i);

    const insRes = validateInsertParagraph(model, {
      docId: 'bidi_doc', afterAnchorId: 'p_001', text: `Nowy akapit ${ch} test`, reason: 'test',
    });
    assert.equal(insRes.ok, false, `insert should reject U+${ch.charCodeAt(0).toString(16)}`);

    const comRes = validateProposeComment(model, {
      docId: 'bidi_doc', anchorId: 'p_001', quote: '1000 zł', body: `Uwaga ${ch} ukryta`,
    });
    assert.equal(comRes.ok, false, `comment should reject U+${ch.charCodeAt(0).toString(16)}`);
  }

  const okLrm = validateProposeEdit(model, {
    docId: 'bidi_doc', anchorId: 'p_001', oldText: '1000 zł', newText: '1000\u200E zł', reason: 'LRM ok',
  });
  assert.equal(okLrm.ok, true);

  const report = runLegalAudit(model, ['pre_send']);
  const bidiFindings = report.findings.filter((f) => f.ruleId === 'bidi_control');
  assert.equal(bidiFindings.length, 1);
  assert.equal(bidiFindings[0]!.anchorId, 'p_002');
  assert.equal(bidiFindings[0]!.severity, 'warning');
  assert.match(bidiFindings[0]!.title, /U\+202E/);
});
