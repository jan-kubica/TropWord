import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import JSZip from 'jszip';
import { validateInsertParagraph, validateProposeEdit } from '../core/anchor-validator';
import { buildSampleItContractModel } from '../core/sample-contracts';
import type { CommentThread, LegalAuditReport, TrackedChangeSummary } from '../core/types';
import { ExportClientModal } from '../components/ExportClientModal';
import { InspectorPanel } from '../components/InspectorPanel';
import { LexDocxHubService } from './hub-service';
import { withPackageSkeleton } from '../../tests/helpers/valid-package';

const noop = () => undefined;
const noopAsync = () => Promise.resolve();

function comment(id: string): CommentThread {
  return {
    id,
    anchorId: 'p_001',
    quote: 'Umowa',
    author: 'Anna Nowak',
    initials: 'AN',
    date: '2026-01-01T00:00:00Z',
    body: 'Uwaga',
    category: 'question',
    replies: [],
  };
}

function inspector(comments: CommentThread[], tab: 'changes' | 'audit', audit: LegalAuditReport | null = null): string {
  return renderToStaticMarkup(createElement(InspectorPanel, {
    trackedChanges: [],
    comments,
    audit,
    activeTab: tab,
    activeChangeId: null,
    isAuditing: false,
    reviewScope: comments.length > 0 ? 'all' : 'assistant',
    onChangeTab: noop,
    onJumpToAnchor: noop,
    onAcceptChange: noop,
    onRejectChange: noop,
    onAcceptAllAi: noop,
    onRunAudit: noop,
    onResolveComment: noop,
  }));
}

test('M8 lawyer-facing sentences use plain Polish and the right plural', async () => {
  const model = buildSampleItContractModel();
  const inserted = validateInsertParagraph(model, {
    docId: model.docId,
    afterAnchorId: 'p_001',
    text: 'Linia 1\nLinia 2',
    reason: 'Nowy akapit',
  });
  assert.equal(inserted.ok, false);
  if (!inserted.ok) {
    assert.equal(
      inserted.reason,
      'nie zastosowano: nowy akapit może zawierać tylko jedną linię (usuń znaki nowej linii)',
    );
  }
  const empty = validateProposeEdit(model, {
    docId: model.docId, anchorId: 'p_001', oldText: '', newText: 'X', reason: 'Próba',
  });
  assert.equal(empty.ok, false);
  if (!empty.ok) {
    assert.equal(empty.reason.includes('propose_'), false);
    assert.match(empty.reason, /nowy akapit wstawia się osobno/);
  }
  const ambiguous = validateProposeEdit(model, {
    docId: model.docId, anchorId: 'p_002', oldText: 'zwaną dalej', newText: 'określaną', reason: 'Próba',
  });
  assert.equal(ambiguous.ok, false);
  if (!ambiguous.ok) assert.match(ambiguous.reason, /znaleziono 2 wystąpienia/);
  const outOfRange = validateProposeEdit(model, {
    docId: model.docId, anchorId: 'p_002', oldText: 'zwaną dalej', newText: 'określaną', occurrence: 9, reason: 'Próba',
  });
  assert.equal(outOfRange.ok, false);
  if (!outOfRange.ok) assert.match(outOfRange.reason, /znaleziono 2 wystąpienia/);

  const emptyPanel = inspector([], 'changes');
  assert.equal(/propose_|MCP/.test(emptyPanel), false);
  assert.match(emptyPanel, /Brak otwartych propozycji zmian/);
  for (const [count, form] of [[1, 'otwarty'], [2, 'otwarte'], [5, 'otwartych'], [12, 'otwartych'], [22, 'otwarte']] as const) {
    const html = inspector(Array.from({ length: count }, (_, index) => comment(`c_${index}`)), 'changes');
    assert.match(html, new RegExp(`Komentarze \\(${count} ${form}\\)`));
  }
  const audit: LegalAuditReport = {
    docId: model.docId,
    docRevision: 1,
    generatedAt: '2026-01-01T00:00:00Z',
    checksRun: ['cross_refs'],
    crossRefSummary: {
      totalReferencesFound: 1, checkedReferences: 0, brokenReferences: 0, uncheckedReferences: 1,
      uncheckedAutoNumberedCount: 1, summarySentence: 'Audyt policzył wystąpienia odesłań.',
    },
    summary: { total: 1, definitions: 0, crossRefs: 1, citations: 0, openVerificationFlags: 0 },
    findings: [{
      id: 'f1', category: 'cross_refs', severity: 'info', title: 'Odesłanie', description: 'Pominięte',
      anchorId: 'p_001', locationLabel: 'Treść główna', excerpt: '§ 1', isAutoNumberedUnchecked: true,
    }],
  };
  const auditHtml = inspector([], 'audit', audit);
  assert.equal(auditHtml.includes('w:numPr'), false);
  assert.match(auditHtml, /Niesprawdzone · numeracja automatyczna/);

  const exportHtml = renderToStaticMarkup(createElement(ExportClientModal, {
    fileName: 'Umowa.docx',
    defaultAuthor: 'r.pr. Jan Kowalski',
    openVerificationFlags: 0,
    trackedChanges: [] as TrackedChangeSummary[],
    onClose: noop,
    onExport: () => Promise.reject(new Error('eksport')),
    onAcceptChange: noopAsync,
    onRejectChange: noopAsync,
    onAcceptAllByAuthor: noopAsync,
    onRejectAllByAuthor: noopAsync,
  }));
  assert.equal(/people\.xml|docProps|customXml|w:date|w:rsid/.test(exportHtml), false);
  assert.match(exportHtml, /wykazie osób/);
  assert.match(exportHtml, /właściwościach dokumentu/);
  assert.match(exportHtml, /danych dodatkowych/);
  assert.match(exportHtml, /datę zmian Asystenta/);
  const modalSource = fs.readFileSync(path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../components/ExportClientModal.tsx'), 'utf8');
  assert.equal(modalSource.includes('Usunięte w:rsid'), false);
  assert.match(modalSource, /Usunięto z pliku dane o edycji w Wordzie/);

  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lex-m8-'));
  try {
    const zip = new JSZip();
    zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Umowa</w:t></w:r></w:p></w:body></w:document>');
    zip.file('word/footer1.xml', '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:ftr>');
    fs.writeFileSync(path.join(dir, 'M8.docx'), await (await withPackageSkeleton(zip)).generateAsync({ type: 'nodebuffer' }));
    const hub = new LexDocxHubService(dir, 'r.pr. Jan Kowalski');
    const opened = await hub.openDocument('M8.docx');
    const output = await hub.exportForClient(opened.docId, 'redline');
    const summary = hub.getSessionLogs(opened.docId).find((entry) => entry.tool === 'export_for_client')?.summary ?? '';
    assert.equal(summary.includes('ZIP'), false);
    const scanned = output.leakAudit.scannedFiles;
    const plural = scanned === 1 ? 'plik' : scanned % 10 >= 2 && scanned % 10 <= 4 && (scanned % 100 < 12 || scanned % 100 > 14) ? 'pliki' : 'plików';
    assert.match(summary, new RegExp(`skan pakietu: ${scanned} ${plural},`));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
