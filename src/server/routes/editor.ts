import { attachmentDisposition } from '../../hub/file-names';
import express from 'express';
import type { ServerRouteContext } from './route-context';

export function registerEditorRoutes({ app, hub, requireAuth }: ServerRouteContext): void {
  // R3: the editing window loads the working copy with its revision and saves the lawyer's edits with the
  // revision it edited. A stale revision is 409 and the hub keeps nothing from the bytes.
  app.get('/api/documents/:docId/working-copy', requireAuth, async (req, res) => {
    try {
      const { bytes, docRevision, fileName, savedFrom } = await hub.getWorkingCopy(req.params.docId);
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      if (savedFrom) res.setHeader('X-LexDocx-Saved-From', savedFrom); // R3l: hash of the window bytes behind this revision
      res.setHeader('X-LexDocx-Doc-Revision', String(docRevision));
      res.setHeader('Content-Disposition', attachmentDisposition(fileName));
      res.setHeader('Cache-Control', 'no-store');
      res.end(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength));
    } catch (err) {
      res.status(404).json({ error: err instanceof Error ? err.message : 'Nie znaleziono dokumentu.' });
    }
  });

  app.get('/api/documents/:docId/para-ids', requireAuth, async (req, res) => {
    try {
      res.json(await hub.paraIdMap(req.params.docId));
    } catch (err) {
      res.status(404).json({ error: err instanceof Error ? err.message : 'Nie znaleziono dokumentu.' });
    }
  });

  app.post(
    '/api/documents/:docId/editor-save',
    requireAuth,
    express.raw({ type: 'application/octet-stream', limit: '25mb' }),
    async (req, res) => {
      const rawBase = req.headers['x-lexdocx-base-revision'] ?? req.query.baseRevision;
      const baseRevision = Number(Array.isArray(rawBase) ? rawBase[0] : rawBase);
      const bytes = Buffer.isBuffer(req.body) ? req.body : Buffer.alloc(0);
      if (!Number.isInteger(baseRevision) || bytes.length === 0) {
        res.status(400).json({ error: 'Zapis z okna wymaga nagłówka X-LexDocx-Base-Revision (liczba całkowita) i bajtów pliku .docx; nic nie zapisano.' });
        return;
      }
      try {
        const out = await hub.editorSave(req.params.docId, baseRevision, bytes);
        res.setHeader('X-LexDocx-Doc-Revision', String(out.docRevision));
        if (out.status === 'stale') res.status(409).json({ error: out.reason, docRevision: out.docRevision });
        else if (out.status === 'rejected') res.status(422).json({ error: out.reason, docRevision: out.docRevision });
        else res.json(out);
      } catch (err) {
        res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd zapisu z okna.' });
      }
    }
  );

}
