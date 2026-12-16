import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import JSZip from 'jszip';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import {
  DOCUMENT_FONT_PRESETS,
  DOCUMENT_TEMPLATES,
  generateTemplateDocxBuffer,
} from './document-templates';
import { detectMissingPdfFonts } from './pdf-fonts';
import { LexDocxHubService } from '../hub/hub-service';
import { NewDocumentModal } from '../components/NewDocumentModal';

const lawyer = 'r.pr. Jan Kowalski';

test('Legal Design v0: all 4 templates × 3 font presets generate valid OOXML with zero missing PDF fonts and proper styles', async () => {
  for (const tpl of DOCUMENT_TEMPLATES) {
    for (const font of DOCUMENT_FONT_PRESETS) {
      const bytes = await generateTemplateDocxBuffer({
        template: tpl.id,
        fontPreset: font.id,
        author: lawyer,
      });

      // Zero PDF font substitution warnings
      const missing = await detectMissingPdfFonts(bytes);
      assert.deepEqual(
        missing,
        [],
        `template=${tpl.id} font=${font.id} must have zero missing PDF fonts, got: ${JSON.stringify(missing)}`,
      );

      // Standard OOXML ContentTypes (people.xml must use openxmlformats-officedocument)
      const zip = await JSZip.loadAsync(bytes);
      const contentTypes = await zip.file('[Content_Types].xml')!.async('string');
      assert.ok(
        contentTypes.includes('application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml'),
        'expected standard OpenXML ContentType for /word/people.xml',
      );
      assert.equal(contentTypes.includes('vnd.ms-word.people+xml'), false);

      // Styles include Heading1 & Heading2 subtle #808080 bottom rules and chosen font
      const stylesXml = await zip.file('word/styles.xml')!.async('string');
      assert.ok(stylesXml.includes(`w:ascii="${font.wordFont}"`), `expected font ${font.wordFont} in styles.xml`);
      assert.ok(stylesXml.includes('w:color="808080"'), 'expected #808080 bottom border on headings');
      assert.ok(stylesXml.includes('w:styleId="Heading1"'));
      assert.ok(stylesXml.includes('w:styleId="Heading2"'));

      // Light Legal Design includes Kluczowe warunki table + light #CCCCCC borders + Explainer box
      const docXml = await zip.file('word/document.xml')!.async('string');
      if (tpl.id === 'contract_light') {
        assert.ok(docXml.includes('Kluczowe warunki'));
        assert.ok(docXml.includes('w:color="CCCCCC"'));
        assert.ok(docXml.includes('Wyjaśnienie (charakter informacyjny):'));
      }
    }
  }
});

test('Legal Design v0: LexDocxHubService.createDocumentFromTemplate creates, opens in draft mode, supports MCP edits, compares, and refuses overwrite/derived names', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tropword-legal-design-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));

  const hub = new LexDocxHubService(dir, lawyer);
  t.after(() => hub.close());

  // 1. Create Light Legal Design contract (auto-appends .docx)
  const created = await hub.createDocumentFromTemplate({
    fileName: 'Umowa_IT_V0',
    template: 'contract_light',
    fontPreset: 'calibri',
  });
  assert.equal(created.file.fileName, 'Umowa_IT_V0.docx');
  assert.equal(created.model.mode, 'draft', 'new template document must open in draft (Własny projekt) mode');
  assert.equal(created.snapshot.trackedChanges.length, 0);
  assert.ok(fs.existsSync(path.join(dir, 'Umowa_IT_V0.docx')));

  // 2. Clean export succeeds with zero leak issues
  const exported = await hub.exportForClient(created.docId, 'clean', lawyer);
  assert.equal(exported.leakAudit.passed, true);

  // 3. Refuses overwriting existing file
  await assert.rejects(
    () => hub.createDocumentFromTemplate({ fileName: 'Umowa_IT_V0.docx', template: 'blank', fontPreset: 'cambria' }),
    /już istnieje/i,
  );

  // 4. Refuses derived artifact suffixes (.asystent.docx / .final.docx / .klient.docx)
  await assert.rejects(
    () => hub.createDocumentFromTemplate({ fileName: 'Test.final.docx', template: 'blank', fontPreset: 'times' }),
    /kończy się na/i,
  );

  // 5. Create second version of the contract, edit a clause in draft mode, and compare via Porównaj wersje
  const v2 = await hub.createDocumentFromTemplate({
    fileName: 'Umowa_IT_V2.docx',
    template: 'contract_light',
    fontPreset: 'calibri',
  });
  assert.equal(v2.model.mode, 'draft');
  const targetAnchor = v2.snapshot.anchors.find((a) => a.visibleText.includes('5 dni roboczych'));
  assert.ok(targetAnchor, 'expected § 1 clause anchor in contract_light');
  const edited = (await hub.executeMcpTool('propose_edit', {
    docId: v2.docId,
    anchorId: targetAnchor.anchorId,
    oldText: '5 dni roboczych',
    newText: '10 dni roboczych',
    reason: 'Wydłużenie terminu zgłaszania uwag.',
  })) as { status: string; reason?: string };
  assert.equal(edited.status, 'applied', edited.reason);
  // Save working copy as standalone V2_edited.docx and compare V0 vs V2_edited
  const wc = await hub.getWorkingCopy(v2.docId);
  fs.writeFileSync(path.join(dir, 'Umowa_IT_V2_po_zmianie.docx'), wc.bytes);

  const cmp = await hub.compareWorkspaceDocuments({
    left: 'Umowa_IT_V0.docx',
    right: 'Umowa_IT_V2_po_zmianie.docx',
  });
  assert.equal(cmp.ok, true, cmp.ok ? '' : `compare failed: ${cmp.code}: ${cmp.reason}`);

  // 6. Letter template in Cambria opens cleanly in draft mode
  const letter = await hub.createDocumentFromTemplate({
    fileName: 'Wezwanie_V0.docx',
    template: 'letter',
    fontPreset: 'cambria',
  });
  assert.equal(letter.model.mode, 'draft');
});

test('Legal Design v0: NewDocumentModal renders all 4 templates, 3 font presets, and unique filename suggestion', () => {
  const html = renderToStaticMarkup(
    createElement(NewDocumentModal, {
      existingFileNames: ['Nowa_umowa_B2B.docx'],
      onClose: () => undefined,
      onCreate: () => Promise.resolve(),
    }),
  );
  assert.ok(html.includes('Nowy dokument (Legal Design v0)'));
  assert.ok(html.includes('Nowa_umowa_B2B_2.docx'), 'should auto-increment duplicate default filename');
  for (const tpl of DOCUMENT_TEMPLATES) {
    assert.ok(html.includes(tpl.label), `missing template label: ${tpl.label}`);
  }
  for (const font of DOCUMENT_FONT_PRESETS) {
    assert.ok(html.includes(font.label), `missing font preset: ${font.label}`);
  }
});

test('Legal Design v0: pre_send audit flags emojis in document body while allowing legal symbols (§, ©, ®, ™)', async () => {
  const { runLegalAudit } = await import('./legal-audit');
  const report = runLegalAudit({
    docId: 'doc_emoji',
    fileName: 'Test.docx',
    originalPath: '',
    workingPath: '',
    sessionPath: '',
    originalSha256: '',
    docRevision: 1,
    mode: 'draft',
    lastCheckpointAt: null,
    metadata: { title: 'Test', headerText: '', footerText: '', creator: lawyer, lastModifiedBy: lawyer },
    blocks: [
      {
        kind: 'paragraph',
        anchorId: 'p_001',
        style: 'Normal',
        segments: [{ id: 's1', type: 'text', text: '§ 1. Wszelkie prawa © 2026 ACME® oraz znak™ zastrzeżone — bez emoji.' }],
      },
      {
        kind: 'paragraph',
        anchorId: 'p_002',
        style: 'Normal',
        segments: [{ id: 's2', type: 'text', text: 'Ważne ustalenie ✅ przed uruchomieniem wdrożenia 🚀.' }],
      },
    ],
    comments: [],
  });

  const emojiFindings = report.findings.filter((f) => f.ruleId === 'emoji');
  assert.equal(emojiFindings.length, 1);
  assert.equal(emojiFindings[0]!.category, 'pre_send');
  assert.equal(emojiFindings[0]!.severity, 'warning');
  assert.equal(emojiFindings[0]!.anchorId, 'p_002');
});

test('QA-Grok P2-4: fresh Legal Design templates produce zero undefined-term, double-space, or underscore-line audit false alarms', async () => {
  const { parseDocxBuffer } = await import('./docx-model');
  const { runLegalAudit } = await import('./legal-audit');

  for (const tpl of DOCUMENT_TEMPLATES) {
    const bytes = await generateTemplateDocxBuffer({ template: tpl.id, fontPreset: 'calibri', author: lawyer });
    const model = await parseDocxBuffer(bytes, { fileName: `${tpl.id}.docx`, mode: 'draft' });
    const report = runLegalAudit(model);

    assert.equal(
      report.summary.definitions,
      0,
      `template=${tpl.id} should have 0 undefined-term findings, got: ${JSON.stringify(report.findings.filter((f) => f.category === 'definitions'))}`,
    );
    assert.equal(
      report.findings.filter((f) => f.ruleId === 'typography_double_space').length,
      0,
      `template=${tpl.id} should have 0 double-space findings`,
    );
    assert.equal(
      report.findings.filter((f) => f.ruleId === 'placeholder' && /_{3,}/.test(f.title)).length,
      0,
      `template=${tpl.id} should draw signature rules with paragraph borders instead of underscores`,
    );
  }
});
