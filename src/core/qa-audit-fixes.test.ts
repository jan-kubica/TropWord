import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { parseDocxBuffer } from './docx-model';
import { classifyCitationKind, detectLegalCitations, runLegalAudit } from './legal-audit';
import { buildSampleItContractModel } from './sample-contracts';
import type { DocumentModel, ParagraphBlock, TextSegment } from './types';

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

async function docxFromBody(bodyXml: string): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  );
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_NS}><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`
  );
  return zip.generateAsync({ type: 'uint8array' });
}

function modelFromTexts(texts: string[]): DocumentModel {
  const model = buildSampleItContractModel();
  model.comments = [];
  model.blocks = texts.map(
    (text, i) =>
      ({
        kind: 'paragraph',
        anchorId: `p_${String(i + 1).padStart(3, '0')}`,
        style: 'Normal',
        segments: [{ id: `s_${i}`, type: 'text', text } as TextSegment],
      }) as ParagraphBlock
  );
  return model;
}

test('P0-1: ReDoS — 50 000-character letter runs finish the whole audit in < 50 ms', () => {
  for (const ch of ['X', 'A']) {
    const model = modelFromTexts([`Umowa. Treść ${ch.repeat(50_000)} koniec.`]);
    runLegalAudit(model); // warm-up (JIT), small input
    const t0 = performance.now();
    runLegalAudit(model);
    const elapsed = performance.now() - t0;
    assert.ok(elapsed < 50, `${ch}×50000 took ${elapsed.toFixed(1)} ms`);
  }
});

test('P0-1: other pathological repeats stay linear (dashes, placeholders, company tokens)', () => {
  for (const chunk of ['1-2 ', 'XX-', 'Aa Bb ', '___ ', 'Aa S.A. ']) {
    const model = modelFromTexts([`Umowa. ${chunk.repeat(Math.ceil(50_000 / chunk.length))}`]);
    const t0 = performance.now();
    runLegalAudit(model);
    const elapsed = performance.now() - t0;
    assert.ok(elapsed < 250, `${JSON.stringify(chunk)} took ${elapsed.toFixed(1)} ms`);
  }
});

test('company names before a legal form are still masked from "undefined term" findings', () => {
  const model = modelFromTexts([
    '§ 1. Strony',
    'Umowa zawarta z firmą Alfa Beta S.A. w Warszawie oraz Gamma Delta Sp. z o.o. w Krakowie.',
  ]);
  const titles = runLegalAudit(model, ['definitions']).findings.map((f) => f.title).join('|');
  assert.ok(!titles.includes('Alfa'), titles);
  assert.ok(!titles.includes('Beta'), titles);
});

test('P1-6a: „zwaną dalej «Wykonawcą»” defines Wykonawca; no false "undefined term" for inflections', () => {
  const model = modelFromTexts([
    '§ 1. Strony',
    'Jan Kowalski, zwaną dalej „Wykonawcą”, oraz Spółka, zwanym dalej „Zamawiającym”.',
    'Wykonawca wykona prace. Zamawiający zapłaci. Z Wykonawcą skontaktuje się Zamawiający; Wykonawcy przysługuje prawo, a Zamawiającego obowiązuje termin. Strony ustalają, że Wykonawcą jest Jan.',
    'Zapłata Wynagrodzenia nastąpi po odbiorze, a po zakończeniu Etapu Wykonawca przekaże prace.',
  ]);
  const findings = runLegalAudit(model, ['definitions']).findings;
  const titles = findings.map((f) => f.title);
  assert.ok(!titles.some((t) => /Wykonawc|Zamawiaj/.test(t) && t.startsWith('Niezdefiniowany')), titles.join('\n'));
  assert.ok(!titles.some((t) => t.includes('Wynagrodzenia Wykonawca') || t.includes('Etapu Wykonawca')), titles.join('\n'));
});

test('P1-6b: "art. 483 § 1 k.c." is not a broken contract § reference', () => {
  const model = modelFromTexts([
    '§ 2. Kary',
    'Zastrzeżenie kary umownej następuje zgodnie z art. 483 § 1 k.c. oraz art. 484 § 2 i § 3 k.c.',
    'Zgodnie z § 7 umowy strony odpowiadają solidarnie.',
  ]);
  const report = runLegalAudit(model, ['cross_refs']);
  const titles = report.findings.map((f) => f.title);
  assert.ok(!titles.some((t) => /§ 1\b|§ 3\b/.test(t)), titles.join('\n'));
  assert.ok(titles.some((t) => t.includes('§ 7')), 'a real contract reference to a missing § 7 must still be flagged');
  assert.equal(report.crossRefSummary.brokenReferences, 1, 'only § 7 is broken');
});

test('P1-6c: RODO and NSA/WSA signatures are detected and flagged "do sprawdzenia"', () => {
  const text =
    'Podstawą jest art. 6 ust. 1 lit. b RODO oraz uchwała NSA z 3 lutego 2021 r., I FPS 1/20, a także wyrok WSA w Warszawie z 5 maja 2022 r., sygn. akt III SA/Wa 1234/21 i II FSK 100/19.';
  const cites = detectLegalCitations(text);
  assert.ok(cites.some((c) => c.startsWith('art. 6 ust. 1 lit. b RODO')), cites.join('|'));
  assert.ok(cites.some((c) => c.includes('I FPS 1/20')), cites.join('|'));
  assert.ok(cites.some((c) => c.includes('III SA/Wa 1234/21')), cites.join('|'));
  assert.ok(cites.some((c) => c.includes('II FSK 100/19')), cites.join('|'));
  assert.equal(classifyCitationKind('art. 6 ust. 1 lit. b RODO'), 'eu');
  assert.equal(classifyCitationKind('uchwała NSA z 3 lutego 2021 r., I FPS 1/20'), 'ruling');

  // Pre-existing body citations are detected with empty checks (info, "nie weryfikowano");
  // citations introduced in own/Assistant insertions carry open warning + needsVerification flags.
  const bodyReport = runLegalAudit(modelFromTexts(['§ 1. Test', text]), ['citations']);
  const bodyCites = bodyReport.findings.filter((f) => f.category === 'citations');
  assert.ok(bodyCites.length >= 4, `expected >= 4 detected citations, got ${bodyCites.length}`);
  assert.ok(bodyCites.every((f) => f.severity === 'info' && f.needsVerification === false && f.verification?.checks.length === 0));

  const insModel = modelFromTexts(['§ 1. Test']);
  insModel.blocks.push({
    kind: 'paragraph',
    anchorId: 'p_002',
    style: 'Normal',
    segments: [{ id: 's_ins', type: 'ins', author: 'Asystent', text }],
  });
  const insReport = runLegalAudit(insModel, ['citations']);
  const flagged = insReport.findings.filter((f) => f.category === 'citations' && f.needsVerification && f.severity === 'warning');
  assert.ok(flagged.length >= 4, `expected >= 4 open flags on Assistant insertion, got ${flagged.length}`);
});

test('P1-6d: tab and footnote marks between words do not glue them together in audit text', async () => {
  const body =
    '<w:p><w:r><w:t>Zapłaci karę</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>w wysokości 10 zł art. 483 § 1 k.c.</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>Zapłaci karę</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t>w wysokości 10 zł</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>Zapłaci karę.</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r><w:r><w:t> Następnie</w:t></w:r></w:p>';
  const model = await parseDocxBuffer(await docxFromBody(body), { docId: 'tabs', fileName: 'tabs.docx' });
  const report = runLegalAudit(model, ['citations']);
  const excerpts = report.findings.map((f) => f.excerpt ?? '').join('\n');
  assert.ok(!excerpts.includes('karęw'), excerpts);
  assert.ok(excerpts.includes('karę w wysokości'), excerpts);
});
