/**
 * PDF zero-leak test for "Zadania dla Asystenta":
 * - Verifies that a canary string in a private task never leaks into `exportPdf` (`X.final.pdf`).
 * - When LibreOffice (`SOFFICE`) is available, also verifies zero leak when converting `X.final.docx` with `convertToPdf`.
 *   (Auto-bucketed into the CI `soffice` job by scripts/list-tests.mjs.)
 */
import test, { type TestContext } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { LexDocxHubService } from './hub-service';
import { extractPdfPages } from '../core/pdf-text-extract';
import { convertToPdf, SOFFICE } from '../../tests/acceptance/soffice';

const FIXTURES = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../tests/fixtures/edytor');
const CANARY = 'TAJNY_KANAREK_PDF_ZERO_LEAK_77E2A9';

test('Canary in lawyer task never leaks into exportPdf (X.final.pdf) or LibreOffice PDF conversion', async (t: TestContext) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'trop-tasks-pdf-leak-'));
  fs.copyFileSync(path.join(FIXTURES, 'umowa-lo.docx'), path.join(dir, 'Umowa.docx'));
  const hub = new LexDocxHubService(dir, 'r.pr. Jan Testowy', { enableDiskWatch: false });
  t.after(async () => {
    await hub.close();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  const opened = await hub.openDocument('Umowa.docx', 'review');
  const p2 = opened.snapshot.anchors.find((a) => a.anchorId === 'p_002')!;
  assert.ok(p2?.stableId);

  const created = await hub.createLawyerInstruction(opened.docId, {
    instruction: `Prywatna notatka dla asystenta: ${CANARY}`,
    anchor: { stableIds: [p2.stableId!], quote: p2.visibleText.slice(0, 20) },
  });
  const taskId = created.task.id;

  // Positive control: canary exists in sidecar.
  const sessionPath = path.join(dir, 'Umowa.asystent.session.json');
  assert.equal(fs.readFileSync(sessionPath, 'utf8').includes(CANARY), true);

  // 1. Built-in TropWord PDF export (`X.final.pdf`).
  const pdfRes = await hub.exportPdf(opened.docId, 'r.pr. Jan Testowy', { overwrite: true });
  assert.equal(pdfRes.ok, true, pdfRes.ok ? '' : pdfRes.reason);
  if (pdfRes.ok) {
    const pdfBytes = fs.readFileSync(pdfRes.outputPath);
    const extracted = extractPdfPages(pdfBytes);
    const pdfText = extracted.pages.map((p) => p.text).join('\n');
    assert.equal(pdfText.includes(CANARY), false, 'extracted X.final.pdf text leaked canary');
    assert.equal(pdfText.includes(taskId), false, 'extracted X.final.pdf text leaked task id');
  }

  // 2. LibreOffice PDF conversion of clean export (`X.final.docx`) when soffice is installed.
  const hasSoffice = spawnSync(SOFFICE, ['--version'], { timeout: 10_000 }).status === 0;
  if (hasSoffice) {
    const cleanExp = await hub.exportForClient(opened.docId, 'clean', 'r.pr. Jan Testowy');
    const loOutDir = path.join(dir, 'lo-pdf');
    fs.mkdirSync(loOutDir, { recursive: true });
    const converted = convertToPdf(cleanExp.outputPath, loOutDir);
    assert.equal(converted.status, 0, `LibreOffice conversion failed: ${converted.stderr}`);
    const loPdfPath = path.join(loOutDir, path.basename(cleanExp.outputPath).replace(/\.docx$/i, '.pdf'));
    const loBytes = fs.readFileSync(loPdfPath);
    const loExtracted = extractPdfPages(loBytes);
    const loText = loExtracted.pages.map((p) => p.text).join('\n');
    assert.equal(loText.includes(CANARY), false, 'LibreOffice PDF text leaked canary');
    assert.equal(loText.includes(taskId), false, 'LibreOffice PDF text leaked task id');
  }
});
