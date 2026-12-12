import crypto from 'node:crypto';
import fs from 'node:fs';
import { isIPv4 } from 'node:net';
import path from 'node:path';
import type express from 'express';
import type { DocumentModel } from '../core/types';

export type UiKind = 'sheet' | 'folio';

/** `LEXDOCX_UI` picks the window (`folio` by default since R5; `sheet` stays selectable by the flag). */
export function uiFromEnvironment(value: string | undefined = process.env.LEXDOCX_UI): UiKind {
  const wanted = value?.trim();
  if (!wanted) return 'folio';
  if (wanted === 'sheet' || wanted === 'folio') return wanted;
  throw new Error(`Nieznany interfejs „${wanted}” w LEXDOCX_UI. Dostępne: sheet, folio.`);
}

export function safeTimingEqual(a: string, b: string): boolean {
  const ba = Buffer.from(a);
  const bb = Buffer.from(b);
  if (ba.length !== bb.length) return false;
  return crypto.timingSafeEqual(ba, bb);
}

/** realpath of the nearest existing ancestor plus the not-yet-existing rest. */
export function resolveReal(target: string): string {
  let head = path.resolve(target);
  const rest: string[] = [];
  while (!fs.existsSync(head)) {
    const parent = path.dirname(head);
    if (parent === head) break;
    rest.unshift(path.basename(head));
    head = parent;
  }
  let real = head;
  try {
    real = fs.realpathSync(head);
  } catch {
    // Keep the lexical path.
  }
  return path.join(real, ...rest);
}

export const pathsOverlap = (a: string, b: string) =>
  a === b || a.startsWith(b + path.sep) || b.startsWith(a + path.sep);

export function isIpv4Loopback(address: string): boolean {
  return address.startsWith('127.') && isIPv4(address);
}

export function isLoopbackPeer(address: string | undefined): boolean {
  return address === '::1' || isIpv4Loopback((address ?? '').replace(/^::ffff:/i, ''));
}

/**
 * Refuses overlapping directories BEFORE the hub creates anything (BEZ-02): what the UI/Vite can serve
 * must never include case files or the token.
 */
export function assertUiDirectoriesSafe(options: {
  serveUi: boolean; dev: boolean; packageRoot: string; workspaceDir: string; uiDir: string; stateDir: string;
}): void {
  const { serveUi, dev, packageRoot, workspaceDir, uiDir, stateDir } = options;
  if (serveUi && dev) {
    const root = resolveReal(packageRoot);
    const workspaceReal = resolveReal(workspaceDir);
    if (root === workspaceReal || root.startsWith(workspaceReal + path.sep) || pathsOverlap(workspaceReal, path.join(root, 'public'))) {
      throw new Error(
        `Odmowa startu w trybie --dev: katalog roboczy „${workspaceReal}” nakłada się na katalog pakietu „${root}” ` +
        'lub jego katalog public/ (sprawdzono po realpath); Vite mógłby wydać pliki spraw.'
      );
    }
  } else if (serveUi) {
    const ui = resolveReal(uiDir);
    for (const [other, what, risk] of [
      [resolveReal(workspaceDir), 'katalog roboczy', 'pliki spraw'],
      [resolveReal(stateDir), 'katalog stanu huba', 'token i pliki odnajdywania'],
    ] as const) {
      if (pathsOverlap(ui, other)) {
        throw new Error(
          `Odmowa startu: katalog interfejsu „${ui}” i ${what} „${other}” nakładają się (jeden zawiera drugi, sprawdzono po realpath); ${risk} mogłyby zostać wydane przez HTTP.`
        );
      }
    }
  }
}

/**
 * PR5: the Folio window renders the document from the .docx bytes and the snapshot, never from `model.blocks` or
 * `model.comments` (only the legacy `sheet` view does), so it may ask for a model without them (~75% of the payload).
 * Returns a shallow copy: the hub's live model is never mutated.
 */
export function slimModelForFolio(model: DocumentModel): DocumentModel {
  return { ...model, blocks: [], comments: [], blocksOmitted: true };
}

export const isDocumentModel = (value: unknown): value is DocumentModel =>
  !!value && typeof value === 'object' && Array.isArray((value as { blocks?: unknown }).blocks) && typeof (value as { docId?: unknown }).docId === 'string';

/** PR5: copy of an HTTP answer with its `model` (top-level or `active.model`) slimmed; anything else is returned as is. */
export function slimResponseBody(body: unknown): unknown {
  if (!body || typeof body !== 'object' || Array.isArray(body)) return body;
  const out = body as { model?: unknown; active?: unknown };
  if (isDocumentModel(out.model)) return { ...out, model: slimModelForFolio(out.model) };
  const active = out.active as { model?: unknown } | null | undefined;
  if (active && typeof active === 'object' && isDocumentModel(active.model)) {
    return { ...out, active: { ...active, model: slimModelForFolio(active.model) } };
  }
  return body;
}

export interface HostOriginGuards {
  isAllowedHost: (value: string | undefined) => boolean;
  isAllowedOrigin: (value: string | undefined) => boolean;
}

export function createHostOriginGuards(listenAddress: string, getPort: () => number): HostOriginGuards {
  const allowedHosts = new Set(['localhost', listenAddress === '::1' ? '[::1]' : listenAddress]);
  const isAllowedHost = (value: string | undefined) =>
    [...allowedHosts].some((hostname) => value === `${hostname}:${getPort()}`);
  const isAllowedOrigin = (value: string | undefined) =>
    value?.startsWith('http://') === true && isAllowedHost(value.slice('http://'.length));
  return { isAllowedHost, isAllowedOrigin };
}

/** Installs the Host check, the `/api` Origin check (+ slim-model answers) and the loopback-only auth endpoints guard. */
export function installApiGuards(app: express.Express, guards: HostOriginGuards): void {
  app.use((req, res, next) => {
    if (!guards.isAllowedHost(req.headers.host)) {
      res.status(403).json({ error: 'Nagłówek Host nie wskazuje lokalnego Huba.' });
      return;
    }
    next();
  });
  app.use('/api', (req, res, next) => {
    if (req.path === '/auth/bootstrap') res.setHeader('Cache-Control', 'no-store');
    if (req.headers.origin !== undefined && !guards.isAllowedOrigin(req.headers.origin)) {
      res.status(403).json({ error: 'Nagłówek Origin nie wskazuje lokalnego Huba.' });
      return;
    }
    // PR5: a Folio window asks (`X-Trop-Model: slim`) for answers whose `model` carries no blocks/comments.
    if (req.headers['x-trop-model'] === 'slim') {
      const json = res.json.bind(res);
      res.json = (body?: unknown) => json(slimResponseBody(body));
    }
    next();
  });
}

export function installAuthLoopbackGuard(app: express.Express): void {
  app.use(['/api/auth/bootstrap', '/api/auth/exchange'], (req, res, next) => {
    if (!isLoopbackPeer(req.socket.remoteAddress)) {
      res.status(403).json({ error: 'Uwierzytelnianie wymaga połączenia z adresu lokalnego (loopback).' });
      return;
    }
    next();
  });
}
