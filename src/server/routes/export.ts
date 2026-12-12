import { attachmentDisposition } from '../../hub/file-names';
import { ExportLinkGoneError, ExportOutputExistsError, ExternalChangeError } from '../../hub/hub-service';
import { PDF_WORKER_ERROR_MESSAGE } from '../../hub/pdf-runner';
import { EXPORT_OPTION_KEYS } from '../../core/types';
import type { ServerRouteContext } from './route-context';

export function registerExportRoutes({ app, hub, requireAuth }: ServerRouteContext): void {
  const configuredAuthor = () => (hub.isAuthorConfigured() ? hub.defaultAuthor : '');

  app.post('/api/documents/:docId/export', requireAuth, async (req, res) => {
    try {
      const mode: unknown = req.body?.mode;
      const lawyerAuthor =
        typeof req.body?.lawyerAuthor === 'string' ? req.body.lawyerAuthor : configuredAuthor();
      // The hub validates the choices of the export screen (comments of the assistant, confirmation of flags).
      const options = Object.fromEntries(
        EXPORT_OPTION_KEYS.filter((key) => req.body?.[key] !== undefined).map((key) => [key, req.body[key]])
      );
      const result = await hub.exportForClient(req.params.docId, mode, lawyerAuthor, options);
      res.json(result);
    } catch (err) {
      if (err instanceof ExportOutputExistsError) {
        res.status(409).json({ error: err.message, code: err.code, outputFileName: err.outputFileName });
        return;
      }
      if (err instanceof ExternalChangeError) {
        res.status(409).json({ error: err.message, code: err.code, externalChange: err.info });
        return;
      }
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd eksportu dla klienta.' });
    }
  });

  // EKS-08: the lists of what blocks each export for the current revision, from the trial export (the window asks for them).
  app.get('/api/documents/:docId/export-info', requireAuth, async (req, res) => {
    try {
      res.json(await hub.getExportInfo(req.params.docId));
    } catch (err) {
      res.status(404).json({ error: err instanceof Error ? err.message : 'Nie znaleziono dokumentu.' });
    }
  });

  // EKS-10 / A3 / R6c: the download is found by document and mode, never by a bare file name.
  app.get('/api/documents/:docId/export/:mode/download', requireAuth, (req, res) => {
    try {
      const mode = req.params.mode;
      const { outputPath, fileName } = hub.exportFileFor(req.params.docId, mode, typeof req.query.export === 'string' ? req.query.export : undefined);
      res.setHeader(
        'Content-Type',
        mode === 'pdf'
          ? 'application/pdf'
          : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      res.setHeader('Content-Disposition', attachmentDisposition(fileName));
      if (mode === 'pdf') res.setHeader('Cache-Control', 'no-store');
      res.sendFile(outputPath);
    } catch (err) {
      // R4k: a link of a replaced export is 410 (gone), not "not found".
      res.status(err instanceof ExportLinkGoneError ? 410 : 404).json({ error: err instanceof Error ? err.message : 'Nie znaleziono pliku eksportu.' });
    }
  });

  // R6c: clean PDF export (`X.final.pdf`) from the window only (no MCP tool).
  app.post('/api/export-pdf', requireAuth, async (req, res) => {
    try {
      const docId = typeof req.body?.docId === 'string' ? req.body.docId : '';
      const lawyerAuthor =
        typeof req.body?.lawyerAuthor === 'string' ? req.body.lawyerAuthor : configuredAuthor();
      const cleanOptions = Object.fromEntries(
        EXPORT_OPTION_KEYS.filter((key) => req.body?.[key] !== undefined).map((key) => [key, req.body[key]])
      );
      const result = await hub.exportPdf(docId, lawyerAuthor, {
        ...cleanOptions,
        overwrite: req.body?.overwrite === true,
        ...(req.body?.warningConfirmation !== undefined ? { warningConfirmation: req.body.warningConfirmation } : {}),
      });
      if (result.ok) {
        res.json(result);
        return;
      }
      const status =
        result.code === 'output_exists' ||
        result.code === 'external_change' ||
        result.code === 'glyph_warnings' ||
        result.code === 'layout_warnings' ||
        result.code === 'font_warnings' ||
        result.code === 'export_warnings' ||
        result.code === 'stale_warning_confirmation'
          ? 409
          : result.code === 'document_not_found'
            ? 404
            : result.code === 'invalid_request' ||
                result.code === 'clean_export_blocked' ||
                result.code === 'unsafe_output_path'
              ? 400
              : 422;
      res.status(status).json({ ...result, error: result.reason });
    } catch {
      res.status(500).json({
        ok: false,
        code: 'pdf_engine_failed',
        reason: PDF_WORKER_ERROR_MESSAGE,
        error: PDF_WORKER_ERROR_MESSAGE,
      });
    }
  });

}
