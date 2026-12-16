import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { LexDocxHubService } from './hub-service';
import { InspectorPanel } from '../components/InspectorPanel';
import {
  buildPreSendAuditDocx,
  buildStyleNumberedContractDocx,
} from '../../tests/helpers/r-aud-pl-fixtures';

test('R-AUD-PL Hub/MCP: run_legal_audit supports pre_send, includeOrphanSpaces, TC-08 style numbering, and InspectorPanel renders Przed wysłaniem + Dlaczego', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'lexdocx-raudpl-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));

  fs.writeFileSync(path.join(dir, 'pre-send.docx'), await buildPreSendAuditDocx());
  fs.writeFileSync(path.join(dir, 'tc08.docx'), await buildStyleNumberedContractDocx());

  const hub = new LexDocxHubService(dir);

  // 1. TC-08 via Hub + default engine
  const openedTc08 = await hub.openDocument('tc08.docx');
  assert.equal(openedTc08.audit.crossRefSummary.uncheckedAutoNumberedCount, 1);
  assert.equal(openedTc08.audit.crossRefSummary.brokenReferences, 1);

  // 2. Pre-send audit via Hub + MCP callTool (mode-aware cache invalidation on review -> draft)
  const openedPre = await hub.openDocument('pre-send.docx');
  assert.ok((openedPre.audit.summary.preSend ?? 0) >= 6, 'Initial review-mode audit on openDocument should include actionable pre_send findings');
  assert.ok((openedPre.audit.summary.reviewSuppressed ?? 0) >= 3, 'Review mode should suppress counterparty typography and report reviewSuppressed');
  assert.equal(
    openedPre.audit.findings.some((f) => f.ruleId === 'typography_orphans'),
    false,
    'Orphan spaces must be off by default via Hub'
  );

  // Switching to draft mode must invalidate auditFor memo and surface full-document typography
  await hub.setWorkMode(openedPre.docId, 'draft');
  const draftAudit = hub.getAudit(openedPre.docId)!;
  assert.equal(draftAudit.mode, 'draft');
  assert.equal(draftAudit.summary.reviewSuppressed, undefined);
  assert.ok((draftAudit.summary.preSend ?? 0) > (openedPre.audit.summary.preSend ?? 0));

  const preOnly = (await hub.executeMcpTool('run_legal_audit', {
    docId: openedPre.docId,
    checks: ['pre_send'],
    includeOrphanSpaces: true,
  })) as typeof openedPre.audit;
  assert.equal(preOnly.summary.definitions, 0);
  assert.equal(preOnly.summary.crossRefs, 0);
  assert.equal(preOnly.summary.citations, 0);
  assert.ok((preOnly.summary.preSend ?? 0) > (draftAudit.summary.preSend ?? 0));
  assert.ok(
    preOnly.findings.some((f) => f.ruleId === 'typography_orphans'),
    'includeOrphanSpaces: true via MCP should enable grouped orphan space findings in draft mode'
  );

  // Grok P2-2: switching mode preserves the user's includeOrphanSpaces opt-in
  await hub.setWorkMode(openedPre.docId, 'review');
  const backToReviewAudit = hub.getAudit(openedPre.docId)!;
  assert.equal(backToReviewAudit.mode, 'review');
  assert.equal(backToReviewAudit.includeOrphanSpaces, true);

  // 3. InspectorPanel SSR renders the "Przed wysłaniem" category chip, orphan toggle, and "Dlaczego:" line
  const html = renderToStaticMarkup(
    React.createElement(InspectorPanel, {
      trackedChanges: [],
      comments: [],
      audit: openedPre.audit,
      activeTab: 'audit',
      activeChangeId: null,
      isAuditing: false,
      onChangeTab: () => undefined,
      onJumpToAnchor: () => undefined,
      onAcceptChange: () => undefined,
      onRejectChange: () => undefined,
      onAcceptAllAi: () => undefined,
      onRunAudit: () => undefined,
      onResolveComment: () => undefined,
    })
  );

  assert.ok(html.includes('Przed wysłaniem'), 'InspectorPanel should render Przed wysłaniem filter chip');
  assert.ok(html.includes('Sprawdzaj spójniki (twarde spacje)'), 'InspectorPanel should render opt-in orphan spaces toggle');
  assert.ok(html.includes('Dlaczego:'), 'InspectorPanel should render short Polish "why" on pre-send cards');
});
