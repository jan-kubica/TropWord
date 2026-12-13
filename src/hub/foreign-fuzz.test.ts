import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { editorAdapter } from '../core/editor-adapter';
import {
  collectForeignElements,
  describeForeignInvariantViolation,
  readForeignPackageParts,
} from '../core/foreign-invariant';
import { normalizeDuplicateRevisions } from '../core/noop-revisions';
import { foreignChangeKeys, parseDocxBuffer } from '../core/ooxml-engine';
import type { ForeignChangeKey } from '../core/ooxml-engine';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';
import { ENGINES } from '../../tests/acceptance/helpers';

const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const lawyer = 'r.pr. Jan Kowalski';
const foreign = 'Anna Nowak';
const seeds = [11, 29, 47] as const;
const operationsPerSeed = 8;

function random(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    return state / 4294967296;
  };
}

function pick<T>(rng: () => number, items: readonly T[]): T {
  return items[Math.floor(rng() * items.length)]!;
}

function fragments(rng: () => number): string[] {
  const own = rng() < 0.5 ? 'Asystent' : lawyer;
  const pieces = [
    '<w:r><w:t>Zwykły tekst </w:t></w:r>',
    '<w:r><w:rPr><w:i/></w:rPr><w:t>Kursywa </w:t></w:r>',
    `<w:ins w:id="11" w:author="${own}" w:date="2026-01-01T10:00:00Z"><w:r><w:t>Własne </w:t></w:r></w:ins>`,
    `<w:del w:id="12" w:author="${own}" w:date="2026-01-01T10:00:00Z"><w:r><w:delText>Skreślone</w:delText></w:r></w:del>`,
    `<w:ins w:id="21" w:author="${foreign}" w:date="2026-01-02T10:00:00Z"><w:r><w:t>Cudze </w:t></w:r></w:ins>`,
    `<w:del w:id="22" w:author="${foreign}" w:date="2026-01-02T10:00:00Z"><w:r><w:delText>CudzeSkreślenie</w:delText></w:r></w:del>`,
    `<w:moveFrom w:id="23" w:author="${foreign}"><w:r><w:delText>Przeniesione</w:delText></w:r></w:moveFrom>`,
    `<w:moveTo w:id="24" w:author="${foreign}"><w:r><w:t>Przeniesione</w:t></w:r></w:moveTo>`,
    `<w:r><w:rPr><w:b/><w:rPrChange w:id="25" w:author="${foreign}" w:date="2026-01-02T11:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Format </w:t></w:r>`,
    '<w:bookmarkStart w:id="8" w:name="zakladka"/><w:r><w:t>Zakładka </w:t></w:r><w:bookmarkEnd w:id="8"/>',
    '<w:fldSimple w:instr=" DATE "><w:r><w:t>Data</w:t></w:r></w:fldSimple>',
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>',
    '<w:hyperlink w:anchor="zakladka"><w:r><w:t>Łącze</w:t></w:r></w:hyperlink>',
    '<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent><w:r><w:t>Kontrolka</w:t></w:r></w:sdtContent></w:sdt>',
    `<w:commentRangeStart w:id="7"/><w:r><w:t>Komentarz </w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>`,
    `<w:ins w:id="31" w:author="${own}"><w:r><w:t>Osłona </w:t></w:r><w:del w:id="32" w:author="${foreign}"><w:r><w:delText>WŚrodku</w:delText></w:r></w:del></w:ins>`,
    `<w:ins w:id="33" w:author="${foreign}"><w:del w:id="34" w:author="${own}"><w:r><w:delText>Nasze</w:delText></w:r></w:del><w:r><w:t>CudzaOsłona</w:t></w:r></w:ins>`,
  ];
  for (let index = pieces.length - 1; index > 0; index -= 1) {
    const swap = Math.floor(rng() * (index + 1));
    [pieces[index], pieces[swap]] = [pieces[swap]!, pieces[index]!];
  }
  return pieces;
}

function documentFor(seed: number): { body: string; footer: string; comments: string } {
  const rng = random(seed);
  const bodyPieces = fragments(rng);
  const cellPieces = fragments(rng).slice(0, 4);
  const footerPieces = fragments(rng).slice(0, 5);
  const properties = `<w:pPr><w:pPrChange w:id="40" w:author="${foreign}" w:date="2026-01-03T10:00:00Z"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr>`;
  const marked = `<w:p><w:pPr><w:rPr><w:del w:id="41" w:author="Asystent" w:date="2026-01-03T10:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Akapit ze znakiem</w:t></w:r></w:p>`;
  const body =
    `<w:p>${properties}${bodyPieces.join('')}</w:p>` +
    marked +
    `<w:tbl><w:tr><w:tc><w:p>${cellPieces.join('')}</w:p></w:tc></w:tr></w:tbl>`;
  const footer = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${ns}><w:p>${footerPieces.join('')}</w:p></w:ftr>`;
  const comments =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${ns}>` +
    `<w:comment w:id="7" w:author="${foreign}" w:date="2026-01-02T12:00:00Z" w:initials="AN"><w:p><w:r><w:t>Uwaga Anny</w:t></w:r></w:p></w:comment>` +
    `</w:comments>`;
  return { body, footer, comments };
}

function packageBytes(dir: string, fileName: string): Buffer {
  const working = path.join(dir, fileName.replace(/\.docx$/i, '.asystent.docx'));
  return fs.readFileSync(fs.existsSync(working) ? working : path.join(dir, fileName));
}

function assertWellFormed(xml: string, label: string): void {
  const parser = new SaxesParser({ xmlns: true });
  parser.write(xml).close();
  assert.ok(xml.length > 0, label);
}

for (const engine of ENGINES) test(`[${engine}] N2 fuzz seeds ${seeds.join(',')} × ${operationsPerSeed} operations keeps foreign markup, well-formed XML and anchors`, async () => {
  const own = new Set(['Asystent', lawyer]);
  for (const seed of seeds) {
    const rng = random(seed + 1000);
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-n2-'));
    const fileName = `fuzz-${seed}.docx`;
    try {
      const { body, footer, comments } = documentFor(seed);
      const zip = new JSZip();
      zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${ns}><w:body>${body}</w:body></w:document>`);
      zip.file('word/footer1.xml', footer);
      zip.file('word/comments.xml', comments);
      fs.writeFileSync(path.join(dir, fileName), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
      const hub = new LexDocxHubService(dir, lawyer, engine);
      const opened = await hub.openDocument(fileName);
      const names = ['edit', 'insert', 'comment', 'resolve', 'accept', 'reject', 'redline', 'clean'] as const;
      for (let step = 0; step < operationsPerSeed; step += 1) {
        const before = packageBytes(dir, fileName);
        const beforeExport = new Set(fs.readdirSync(dir));
        const snapshot = await editorAdapter.getStructuredSnapshot(opened.model);
        const operation = pick(rng, names);
        const anchor = snapshot.anchors.find((item) => item.visibleText.length > 3) ?? snapshot.anchors[0];
        let refused = false;
        let keys: ForeignChangeKey[] = [];
        let outputPath: string | undefined;
        try {
          if (operation === 'edit' && anchor) {
            const oldText = anchor.visibleText.trim().slice(0, 4);
            const result = await hub.executeMcpTool('propose_edit', {
              docId: opened.docId, anchorId: anchor.anchorId, oldText, newText: 'Zapis', reason: 'Próba',
            }) as { status?: string };
            refused = result.status === 'rejected';
          } else if (operation === 'insert' && anchor) {
            const result = await hub.executeMcpTool('propose_insert_paragraph', {
              docId: opened.docId, afterAnchorId: anchor.anchorId, text: 'Nowy akapit próbny', reason: 'Próba',
            }) as { status?: string };
            refused = result.status === 'rejected';
          } else if (operation === 'comment' && anchor) {
            const result = await hub.executeMcpTool('propose_comment', {
              docId: opened.docId, anchorId: anchor.anchorId, quote: anchor.visibleText.slice(0, 12), body: 'Pytanie', category: 'question',
            }) as { status?: string };
            refused = result.status === 'rejected';
          } else if (operation === 'resolve' && snapshot.trackedChanges[0]) {
            const change = snapshot.trackedChanges[Math.floor(rng() * snapshot.trackedChanges.length)]!;
            keys = foreignChangeKeys(opened.model, [change.changeId]);
            const result = await hub.resolveChange(opened.docId, change.changeId, rng() < 0.5 ? 'accept' : 'reject');
            refused = result.result.status === 'rejected';
          } else if (operation === 'accept' || operation === 'reject') {
            const author = rng() < 0.5 ? 'Asystent' : foreign;
            const ids = snapshot.trackedChanges.filter((change) => change.author === author).map((change) => change.changeId);
            keys = foreignChangeKeys(opened.model, ids);
            const result = operation === 'accept'
              ? await hub.acceptAllChanges(opened.docId, author)
              : await hub.rejectAllChanges(opened.docId, author);
            const count = 'acceptedCount' in result ? result.acceptedCount : result.rejectedCount;
            refused = count === 0;
          } else {
            outputPath = path.join(dir, fileName.replace(/\.docx$/i, operation === 'redline' ? '.klient.docx' : '.final.docx'));
            await hub.exportForClient(opened.docId, operation);
          }
        } catch {
          refused = true;
        }
        const after = packageBytes(dir, fileName);
        const wroteExport = fs.readdirSync(dir).some((name) => !beforeExport.has(name) && name.endsWith('.docx'));
        if (refused) {
          assert.ok(before.equals(after), `seed ${seed} step ${step} ${operation} zmienił bajty mimo odmowy`);
          assert.equal(wroteExport, false, `seed ${seed} step ${step} ${operation} zapisał plik mimo odmowy`);
          continue;
        }
        const compared = outputPath && fs.existsSync(outputPath) ? fs.readFileSync(outputPath) : after;
        const beforeParts = await readForeignPackageParts(await normalizeDuplicateRevisions(before));
        const afterParts = await readForeignPackageParts(compared);
        const violation = describeForeignInvariantViolation(
          collectForeignElements(beforeParts, own),
          collectForeignElements(afterParts, own),
          keys,
          { dropComments: operation === 'clean', allowAddedCopies: operation === 'redline', canonical: engine === 'folio' },
        );
        assert.equal(violation, null, `seed ${seed} step ${step} ${operation}: ${violation}`);
        for (const [name, xml] of afterParts) assertWellFormed(xml, `${seed} ${name}`);
        if (!outputPath) {
          const blockAnchors = opened.model.blocks.map((block) => block.kind === 'paragraph' ? block.anchorId : block.tableId);
          const parsed = await parseDocxBuffer(compared, { docId: opened.docId, fileName }, blockAnchors);
          const live = await editorAdapter.getStructuredSnapshot(opened.model);
          const reread = await editorAdapter.getStructuredSnapshot(parsed);
          assert.deepEqual(
            live.anchors.map((item) => [item.anchorId, item.visibleText]),
            reread.anchors.map((item) => [item.anchorId, item.visibleText]),
            `seed ${seed} step ${step} ${operation} kotwice`,
          );
        }
      }
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }
});
