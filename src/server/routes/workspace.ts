import path from 'node:path';
import express from 'express';
import { attachmentDisposition } from '../../hub/file-names';
import { RedlinePreviewNotFoundError } from '../../hub/hub-service';
import type { ServerRouteContext } from './route-context';

export function registerWorkspaceRoutes({ app, hub, requireAuth, withStateStamp }: ServerRouteContext): void {
  app.get('/api/workspace/files', requireAuth, (_req, res) => {
    res.json({
      workspaceDir: hub.realWorkspaceDir,
      activeDocId: hub.getActiveDocId(),
      files: hub.listWorkspaceFiles(),
      redlineFiles: hub.listRedlineFiles(),
      sentFiles: hub.listSentFiles(),
    });
  });

  // R6: read-only `.redline.docx` preview metadata + in-memory bytes (never creates `.asystent.*` or a session).
  app.get('/api/redlines/preview', requireAuth, async (req, res) => {
    try {
      const file = typeof req.query.file === 'string' ? req.query.file : '';
      const preview = await hub.getRedlinePreview(file);
      res.setHeader('Cache-Control', 'no-store');
      res.json(preview);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Nie udało się otworzyć podglądu porównania.';
      const status = err instanceof RedlinePreviewNotFoundError ? 404 : /zamknięty/i.test(msg) ? 503 : 400;
      res.status(status).json({ error: msg });
    }
  });

  app.get('/api/redlines/bytes', requireAuth, async (req, res) => {
    try {
      const file = typeof req.query.file === 'string' ? req.query.file : '';
      const { bytes } = await hub.getRedlinePreviewBytes(file);
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      res.setHeader('Cache-Control', 'no-store');
      res.send(Buffer.from(bytes));
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Nie udało się wczytać pliku porównania.';
      const status = err instanceof RedlinePreviewNotFoundError ? 404 : /zamknięty/i.test(msg) ? 503 : 400;
      res.status(status).json({ error: msg });
    }
  });

  app.post(
    '/api/workspace/upload',
    requireAuth,
    express.raw({ type: 'application/octet-stream', limit: '25mb' }),
    async (req, res) => {
      try {
        const rawName = String(req.headers['x-file-name'] || 'dokument.docx');
        let decodedName: string;
        try {
          decodedName = decodeURIComponent(rawName);
        } catch {
          res.status(400).json({ error: 'Nieprawidłowe kodowanie nazwy pliku w nagłówku X-File-Name.' });
          return;
        }
        const buffer = Buffer.isBuffer(req.body) ? req.body : Buffer.alloc(0);
        const overwrite = req.headers['x-lexdocx-overwrite'] === 'yes';
        const saved = await hub.saveUploadedDocx(decodedName, buffer, { overwrite });
        const opened = await hub.openDocument(saved.relativePath, 'review');
        res.json(withStateStamp({
          file: saved,
          docId: opened.docId,
          model: opened.model,
          snapshot: opened.snapshot,
          audit: opened.audit,
          logs: hub.getSessionLogs(opened.docId),
        }));
      } catch (err) {
        res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd wczytywania pliku .docx' });
      }
    }
  );

  app.post('/api/workspace/create', requireAuth, async (req, res) => {
    try {
      const fileName = typeof req.body?.fileName === 'string' ? req.body.fileName : '';
      const template = typeof req.body?.template === 'string' ? req.body.template : 'contract_light';
      const fontPreset = typeof req.body?.fontPreset === 'string' ? req.body.fontPreset : 'calibri';
      const created = await hub.createDocumentFromTemplate({
        fileName,
        template: template as import('../../core/document-templates').DocumentTemplateId,
        fontPreset: fontPreset as import('../../core/document-templates').DocumentFontPreset,
      });
      res.status(201).json(withStateStamp(created));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się utworzyć nowego dokumentu.' });
    }
  });

  app.get('/api/workspace/download/:fileName', requireAuth, (req, res) => {
    try {
      const safeName = path.basename(String(req.params.fileName || ''));
      const fullPath = hub.resolveSandboxPath(safeName, false);
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      res.setHeader('Content-Disposition', attachmentDisposition(safeName));
      res.sendFile(fullPath);
    } catch (err) {
      res.status(404).json({ error: err instanceof Error ? err.message : 'Nie znaleziono pliku.' });
    }
  });

}
