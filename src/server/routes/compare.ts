import express from 'express';
import { attachmentDisposition } from '../../hub/file-names';
import { ExportLinkGoneError } from '../../hub/hub-service';
import { COMPARE_WORKER_ERROR_MESSAGE, COMPARE_WORKER_SHUTDOWN_MESSAGE } from '../../hub/compare-runner';
import type { ServerRouteContext } from './route-context';

export function registerCompareRoutes({ app, hub, requireAuth }: ServerRouteContext): void {
  // R6b (owner decision D14): version comparison from the window only (no MCP tool).
  app.post('/api/compare', requireAuth, async (req, res) => {
    try {
      const result = await hub.compareWorkspaceDocuments({
        left: req.body?.left,
        right: req.body?.right,
        openChanges: req.body?.openChanges,
        overwrite: req.body?.overwrite === true,
      });
      if (result.ok) {
        res.json(result);
        return;
      }
      const status =
        result.code === 'open_changes_refused' || result.code === 'output_exists'
          ? 409
          : result.code === 'file_not_found'
            ? 404
            : result.code === 'invalid_selection' ||
                result.code === 'derived_file' ||
                result.code === 'same_file' ||
                result.code === 'invalid_author' ||
                result.code === 'invalid_input' ||
                result.code === 'unsafe_output_path'
              ? 400
              : 422;
      res.status(status).json({ ...result, error: result.reason });
    } catch {
      res.status(500).json({
        ok: false,
        code: 'compare_engine_failed',
        reason: COMPARE_WORKER_ERROR_MESSAGE,
        error: COMPARE_WORKER_ERROR_MESSAGE,
      });
    }
  });

  app.get('/api/compare/:compareId/download', requireAuth, (req, res) => {
    try {
      const { outputPath, fileName } = hub.compareFileFor(String(req.params.compareId || ''));
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      );
      res.setHeader('Content-Disposition', attachmentDisposition(fileName));
      res.setHeader('Cache-Control', 'no-store');
      res.sendFile(outputPath);
    } catch (err) {
      res.status(err instanceof ExportLinkGoneError ? 410 : 404).json({
        error: err instanceof Error ? err.message : 'Nie znaleziono pliku porównania.',
      });
    }
  });

  // R-WC3 (G2): compare the live in-memory session (or live window bytes) against the externally modified file on disk (redline).
  app.post(
    '/api/documents/:docId/compare-disk',
    requireAuth,
    express.raw({ type: 'application/octet-stream', limit: '25mb' }),
    async (req, res) => {
      try {
        let windowBytes: Uint8Array | undefined;
        let opts: { target?: unknown; openChanges?: unknown; overwrite?: unknown } = {};
        if (Buffer.isBuffer(req.body)) {
          if (req.body.byteLength > 0) {
            windowBytes = new Uint8Array(req.body.buffer, req.body.byteOffset, req.body.byteLength);
          }
          const rawHeader = req.headers['x-lexdocx-compare-options'];
          if (typeof rawHeader === 'string' && rawHeader.length > 0) {
            try {
              const parsed = JSON.parse(decodeURIComponent(rawHeader));
              if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
                opts = parsed as { target?: unknown; openChanges?: unknown; overwrite?: unknown };
              } else {
                res.status(400).json({ ok: false, code: 'invalid_selection', error: 'Nieprawidłowy nagłówek X-LexDocx-Compare-Options.', reason: 'Nieprawidłowy nagłówek X-LexDocx-Compare-Options.' });
                return;
              }
            } catch {
              res.status(400).json({ ok: false, code: 'invalid_selection', error: 'Nieprawidłowy nagłówek X-LexDocx-Compare-Options.', reason: 'Nieprawidłowy nagłówek X-LexDocx-Compare-Options.' });
              return;
            }
          }
        } else {
          opts = (req.body && typeof req.body === 'object' ? req.body : {}) as { target?: unknown; openChanges?: unknown; overwrite?: unknown };
          if (req.body?.windowBytesBase64 !== undefined) {
            if (typeof req.body.windowBytesBase64 !== 'string' || !/^[A-Za-z0-9+/]*={0,2}$/.test(req.body.windowBytesBase64)) {
              res.status(400).json({ ok: false, code: 'invalid_input', error: 'Nieprawidłowy format windowBytesBase64.', reason: 'Nieprawidłowy format windowBytesBase64.' });
              return;
            }
            const buf = Buffer.from(req.body.windowBytesBase64, 'base64');
            if (buf.byteLength > 0) windowBytes = new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
          }
        }
        const result = await hub.compareSessionWithDisk(req.params.docId, {
          ...(opts.target !== undefined ? { target: opts.target as 'oryginał' | 'kopia robocza' } : {}),
          ...(opts.openChanges !== undefined ? { openChanges: opts.openChanges as never } : {}),
          overwrite: opts.overwrite === true,
          ...(windowBytes ? { windowBytes } : {}),
        });
        if (result.ok) {
          res.json(result);
          return;
        }
        const status =
          result.code === 'compare_engine_failed' && result.reason === COMPARE_WORKER_SHUTDOWN_MESSAGE
            ? 503
            : result.code === 'open_changes_refused' || result.code === 'output_exists'
              ? 409
              : result.code === 'file_not_found'
                ? 404
                : result.code === 'invalid_selection' ||
                    result.code === 'derived_file' ||
                    result.code === 'same_file' ||
                    result.code === 'invalid_author' ||
                    result.code === 'invalid_input' ||
                    result.code === 'unsafe_output_path'
                  ? 400
                  : 422;
        res.status(status).json({ ...result, error: result.reason });
      } catch {
        res.status(500).json({
          ok: false,
          code: 'compare_engine_failed',
          reason: COMPARE_WORKER_ERROR_MESSAGE,
          error: COMPARE_WORKER_ERROR_MESSAGE,
        });
      }
    },
  );

}
