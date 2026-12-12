import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import { isIPv4 } from 'node:net';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import express from 'express';
import { WebSocketServer, WebSocket } from 'ws';
import { ensureStateDir, removeHubDescriptor, writeHubDescriptor, hubStateDir } from './src/hub/discovery';
import { attachmentDisposition } from './src/hub/file-names';
import { openInBrowser } from './src/hub/open-browser';
import { findPackageRoot, isServerBundleFile } from './src/hub/prebuilt.mjs';
import {
  DocumentNotFoundError,
  ExportLinkGoneError,
  ExportOutputExistsError,
  ExternalChangeError,
  LexDocxHubService,
  RedlinePreviewNotFoundError,
  ReloadConfirmationRequiredError,
} from './src/hub/hub-service';
import { COMPARE_WORKER_ERROR_MESSAGE, COMPARE_WORKER_SHUTDOWN_MESSAGE } from './src/hub/compare-runner';
import { PDF_WORKER_ERROR_MESSAGE } from './src/hub/pdf-runner';
import type { EngineKind } from './src/core/engine-session';
import { EDITOR_FLUSH_TIMEOUT_MS, type EditorFlushAck } from './src/hub/editor-sync';
import { EXPORT_OPTION_KEYS, type DocumentModel, type DocumentSnapshot, type WorkMode } from './src/core/types';

/**
 * Directory of this package (not the process cwd): the built UI lives in `<packageRoot>/dist`. Found by walking up
 * to package.json, so it is the same when this file runs from source (`server.ts`) or as the bundle `dist/hub.mjs`.
 */
const packageRoot = findPackageRoot(import.meta.url);

function parseCliArgs(argv: string[]) {
  const args: {
    workspace?: string; port?: number; author?: string; host?: string; dev?: boolean; noOpen?: boolean; demo?: boolean; noPrintToken?: boolean;
  } = {};
  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    if (token === '--workspace' && argv[i + 1]) args.workspace = argv[++i];
    else if (token === '--port' && argv[i + 1]) args.port = Number(argv[++i]);
    else if (token === '--author' && argv[i + 1]) args.author = argv[++i];
    else if (token === '--host' && argv[i + 1]) args.host = argv[++i];
    else if (token === '--dev') args.dev = true;
    else if (token === '--no-open') args.noOpen = true;
    else if (token === '--demo') args.demo = true;
    else if (token === '--no-print-token') args.noPrintToken = true;
  }
  return args;
}

function parseCookies(cookieHeader: string | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  if (!cookieHeader) return out;
  for (const part of cookieHeader.split(';')) {
    const idx = part.indexOf('=');
    if (idx === -1) continue;
    const k = part.slice(0, idx).trim();
    const v = part.slice(idx + 1).trim();
    if (k) {
      try {
        out[k] = decodeURIComponent(v);
      } catch {
        // Ignore invalid cookie encoding.
      }
    }
  }
  return out;
}

function safeTimingEqual(a: string, b: string): boolean {
  const ba = Buffer.from(a);
  const bb = Buffer.from(b);
  if (ba.length !== bb.length) return false;
  return crypto.timingSafeEqual(ba, bb);
}

/** realpath of the nearest existing ancestor plus the not-yet-existing rest. */
function resolveReal(target: string): string {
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

const pathsOverlap = (a: string, b: string) =>
  a === b || a.startsWith(b + path.sep) || b.startsWith(a + path.sep);

function isIpv4Loopback(address: string): boolean {
  return address.startsWith('127.') && isIPv4(address);
}

function isLoopbackPeer(address: string | undefined): boolean {
  return address === '::1' || isIpv4Loopback((address ?? '').replace(/^::ffff:/i, ''));
}

interface ServerOptions {
  port?: number;
  host?: string;
  workspace?: string;
  author?: string;
  token?: string;
  /** Serve the UI at all (tests start API-only hubs with `false`). */
  serveUi?: boolean;
  /** Explicit development mode: Vite middleware from the package directory instead of the built UI. */
  dev?: boolean;
  /** Directory with the built UI (default `<package>/dist`, or `LEX_UI_DIR`). Never the workspace. */
  uiDir?: string;
  /** Lifetime of a one-time launch token (the `#token=` fragment of the URL printed by the hub). */
  launchTokenTtlMs?: number;
  /** Demo/tests only: write synthetic sample contracts into an empty workspace. Off by default (A17). */
  demo?: boolean;
  /** Hub state directory (token files); only used to refuse a UI directory that overlaps it. */
  stateDir?: string;
  /** R3: how long an agent's operation waits for the editing window's save (decision 7: up to about 3 s). */
  editorFlushTimeoutMs?: number;
  /** R3: which window the page shows (`LEXDOCX_UI=sheet|folio`, default `folio` since R5). */
  ui?: UiKind;
  /** R5: the engine of the hub; absent = `LEXDOCX_ENGINE`, folio by default. Tests of the old engine name it. */
  engine?: EngineKind;
  /**
   * R3n D1: keep window sessions across a hub restart (the CLI hub does; tests opt in): SHA-256 hashes of the session
   * ids with their expiry, in `browser-sessions-<port>.json` of the state directory (mode 0600).
   */
  persistBrowserSessions?: boolean;
  /** R3n D1: lifetime of a window session (default 12 h). */
  browserSessionTtlMs?: number;
}

/** R3n D1: a window session lasts about a working day. */
export const BROWSER_SESSION_TTL_MS = 12 * 60 * 60 * 1000;

export type UiKind = 'sheet' | 'folio';

/** `LEXDOCX_UI` picks the window (`folio` by default since R5; `sheet` stays selectable by the flag). */
export function uiFromEnvironment(value: string | undefined = process.env.LEXDOCX_UI): UiKind {
  const wanted = value?.trim();
  if (!wanted) return 'folio';
  if (wanted === 'sheet' || wanted === 'folio') return wanted;
  throw new Error(`Nieznany interfejs „${wanted}” w LEXDOCX_UI. Dostępne: sheet, folio.`);
}

/**
 * PR5: the Folio window renders the document from the .docx bytes and the snapshot, never from `model.blocks` or
 * `model.comments` (only the legacy `sheet` view does), so it may ask for a model without them (~75% of the payload).
 * Returns a shallow copy: the hub's live model is never mutated.
 */
export function slimModelForFolio(model: DocumentModel): DocumentModel {
  return { ...model, blocks: [], comments: [], blocksOmitted: true };
}

const isDocumentModel = (value: unknown): value is DocumentModel =>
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

export async function createServer({
  port = 3000,
  host = '127.0.0.1',
  workspace = path.resolve(process.cwd(), 'workspace-samples'),
  author = 'r.pr. Jan Kowalski',
  token: sessionToken = crypto.randomBytes(32).toString('hex'),
  serveUi = true,
  dev = false,
  uiDir = process.env.LEX_UI_DIR?.trim() || path.join(packageRoot, 'dist'),
  launchTokenTtlMs = 10 * 60 * 1000,
  demo = false,
  stateDir = hubStateDir(),
  editorFlushTimeoutMs = EDITOR_FLUSH_TIMEOUT_MS,
  ui = uiFromEnvironment(),
  engine,
  persistBrowserSessions = false,
  browserSessionTtlMs = BROWSER_SESSION_TTL_MS,
}: ServerOptions = {}) {
  const listenAddress = host === 'localhost' ? '127.0.0.1' : host;
  if (listenAddress !== '::1' && !isIpv4Loopback(listenAddress)) {
    throw new Error('Hub może nasłuchiwać wyłącznie na adresie lokalnym (loopback).');
  }
  const WORKSPACE_DIR = workspace;
  let PORT = port;
  const allowedHosts = new Set(['localhost', listenAddress === '::1' ? '[::1]' : listenAddress]);
  const isAllowedHost = (value: string | undefined) =>
    [...allowedHosts].some((hostname) => value === `${hostname}:${PORT}`);
  const isAllowedOrigin = (value: string | undefined) =>
    value?.startsWith('http://') === true && isAllowedHost(value.slice('http://'.length));

  // Refuse overlapping directories BEFORE the hub creates anything (BEZ-02): what the UI/Vite can serve
  // must never include case files or the token.
  if (serveUi && dev) {
    const root = resolveReal(packageRoot);
    const workspaceReal = resolveReal(WORKSPACE_DIR);
    if (root === workspaceReal || root.startsWith(workspaceReal + path.sep) || pathsOverlap(workspaceReal, path.join(root, 'public'))) {
      throw new Error(
        `Odmowa startu w trybie --dev: katalog roboczy „${workspaceReal}” nakłada się na katalog pakietu „${root}” ` +
        'lub jego katalog public/ (sprawdzono po realpath); Vite mógłby wydać pliki spraw.'
      );
    }
  } else if (serveUi) {
    const ui = resolveReal(uiDir);
    for (const [other, what, risk] of [
      [resolveReal(WORKSPACE_DIR), 'katalog roboczy', 'pliki spraw'],
      [resolveReal(stateDir), 'katalog stanu huba', 'token i pliki odnajdywania'],
    ] as const) {
      if (pathsOverlap(ui, other)) {
        throw new Error(
          `Odmowa startu: katalog interfejsu „${ui}” i ${what} „${other}” nakładają się (jeden zawiera drugi, sprawdzono po realpath); ${risk} mogłyby zostać wydane przez HTTP.`
        );
      }
    }
  }

  const hub = new LexDocxHubService(WORKSPACE_DIR, author, engine);
  const DEFAULT_AUTHOR = hub.defaultAuthor;
  /**
   * PR4: stamps an HTTP answer carrying `{ model, snapshot, audit }` with the `stateSeq`/`hubEpoch` of the `doc:state`
   * the hub emitted for that same snapshot, so the window drops the WebSocket copy of it (or this copy) as a duplicate.
   * An answer without a snapshot, or with one the hub never emitted, is returned with `hubEpoch` only (always applied).
   */
  const withStateStamp = <T extends object>(out: T): T & { stateSeq?: number; hubEpoch?: string } => {
    const snapshot = (out as { snapshot?: unknown }).snapshot;
    if (!snapshot || typeof snapshot !== 'object') return out;
    return { ...out, ...hub.stateStampOf(snapshot as DocumentSnapshot) };
  };
  if (demo) await hub.ensureSampleContracts();

  // Open the primary Polish IT contract on startup so workspace is immediately live
  const initialFiles = hub.listWorkspaceFiles();
  if (initialFiles.length > 0) {
    const preferred =
      initialFiles.find((f) => f.fileName === 'Umowa_wspolpracy_IT_2026.docx') ??
      initialFiles[0];
    try {
      await hub.openDocument(preferred.relativePath, 'review');
    } catch (error) {
      console.error(error instanceof Error ? error.message : error);
    }
  }

  const app = express();
  app.use((req, res, next) => {
    if (!isAllowedHost(req.headers.host)) {
      res.status(403).json({ error: 'Nagłówek Host nie wskazuje lokalnego Huba.' });
      return;
    }
    next();
  });
  app.use('/api', (req, res, next) => {
    if (req.path === '/auth/bootstrap') res.setHeader('Cache-Control', 'no-store');
    if (req.headers.origin !== undefined && !isAllowedOrigin(req.headers.origin)) {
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
  app.use(express.json({ limit: '12mb' }));

  const launchUrl = () =>
    `http://${listenAddress === '::1' ? '[::1]' : listenAddress}:${PORT}/#token=${issueLaunchToken()}`;
  const cookieName = () => `lex_docx_session_${PORT}`;
  // The cookie carries a random browser-session id, never the write token: a cookie on 127.0.0.1 is sent
  // to every loopback port, so whoever receives it may at most read (GET) or ask bootstrap for the token
  // (which also needs an exact Origin). The id is refused as X-LexDocx-Token / Bearer.
  // R3n D1: the hub keeps only the SHA-256 hash of each session id with its expiry; with `persistBrowserSessions` they
  // are also written (0600) to the state directory, so a restarted hub on the same port accepts the window's cookie.
  const MAX_BROWSER_SESSIONS = 32;
  const hashSession = (id: string) => crypto.createHash('sha256').update(id).digest('hex');
  const sessionsFile = () => path.join(stateDir, `browser-sessions-${PORT}.json`);
  // R3o B6: each persisted session belongs to the workspace (case folder) it was issued for, named by the SHA-256 of
  // the workspace's real path; a hub restarted over another workspace refuses it (401) and the window needs a new link.
  const workspaceKey = crypto.createHash('sha256').update(`lexdocx-workspace\0${hub.realWorkspaceDir}`).digest('hex');
  let browserSessions: Map<string, number> | null = null;
  let browserSessionsPort = -1;
  const liveSessions = (): Map<string, number> => {
    const now = Date.now();
    if (!browserSessions || browserSessionsPort !== PORT) {
      browserSessions = new Map();
      browserSessionsPort = PORT;
      if (persistBrowserSessions && PORT > 0) {
        try {
          const stored = JSON.parse(fs.readFileSync(sessionsFile(), 'utf8')) as { sessions?: Array<{ hash?: unknown; expires?: unknown; workspace?: unknown }> };
          for (const entry of stored.sessions ?? []) {
            // R3o B6: a session of another workspace (or one stored without a workspace) is not this hub's.
            if (entry.workspace !== workspaceKey) continue;
            if (typeof entry.hash === 'string' && /^[0-9a-f]{64}$/.test(entry.hash) && typeof entry.expires === 'number') browserSessions.set(entry.hash, entry.expires);
          }
        } catch {
          // No file yet (or unreadable): no stored sessions.
        }
      }
    }
    for (const [hash, expires] of browserSessions) if (expires <= now) browserSessions.delete(hash);
    return browserSessions;
  };
  const storeSessions = (sessions: Map<string, number>) => {
    if (!persistBrowserSessions || PORT <= 0) return;
    try {
      ensureStateDir(stateDir);
      const target = sessionsFile();
      const tmp = `${target}.tmp.${process.pid}`;
      fs.writeFileSync(tmp, JSON.stringify({ sessions: [...sessions].map(([hash, expires]) => ({ hash, expires, workspace: workspaceKey })) }), { mode: 0o600 });
      if (process.platform !== 'win32') fs.chmodSync(tmp, 0o600);
      fs.renameSync(tmp, target);
    } catch (error) {
      console.error(`[TropWord Hub] Nie zapisano sesji okna w ${stateDir} (po restarcie huba okno poprosi o nowy adres): ${error instanceof Error ? error.message : error}`);
    }
  };
  const newBrowserSession = (): string => {
    const sessions = liveSessions();
    while (sessions.size >= MAX_BROWSER_SESSIONS) sessions.delete(sessions.keys().next().value as string);
    const id = crypto.randomBytes(32).toString('hex');
    sessions.set(hashSession(id), Date.now() + browserSessionTtlMs);
    storeSessions(sessions);
    return id;
  };
  const setSessionCookie = (res: express.Response, id: string) => {
    res.setHeader('Set-Cookie', `${cookieName()}=${encodeURIComponent(id)}; Path=/; HttpOnly; SameSite=Strict`);
    res.setHeader('Cache-Control', 'no-store');
  };
  /** Returns the valid browser-session id carried by the request cookie, or undefined. */
  const cookieSession = (headers: http.IncomingHttpHeaders): string | undefined => {
    const supplied = parseCookies(headers.cookie)[cookieName()] || '';
    if (!supplied) return undefined;
    const hash = hashSession(supplied);
    let found = false;
    for (const stored of liveSessions().keys()) if (safeTimingEqual(hash, stored)) found = true;
    return found ? supplied : undefined;
  };

  app.use(['/api/auth/bootstrap', '/api/auth/exchange'], (req, res, next) => {
    if (!isLoopbackPeer(req.socket.remoteAddress)) {
      res.status(403).json({ error: 'Uwierzytelnianie wymaga połączenia z adresu lokalnego (loopback).' });
      return;
    }
    next();
  });

  // One-time launch tokens (PRD §5, BEZ-03): the hub prints http://127.0.0.1:<port>/#token=<launch token>;
  // the page exchanges it once for the HttpOnly session cookie. The session token itself is never
  // accepted here and is never handed out on the strength of an Origin header.
  const launchTokens = new Map<string, number>();
  const MAX_LAUNCH_TOKENS = 16;
  const issueLaunchToken = (): string => {
    const now = Date.now();
    for (const [value, expires] of launchTokens) if (expires <= now) launchTokens.delete(value);
    while (launchTokens.size >= MAX_LAUNCH_TOKENS) launchTokens.delete(launchTokens.keys().next().value as string);
    const value = crypto.randomBytes(32).toString('hex');
    launchTokens.set(value, now + launchTokenTtlMs);
    return value;
  };
  const consumeLaunchToken = (supplied: string): boolean => {
    let matched: string | undefined;
    for (const value of launchTokens.keys()) if (safeTimingEqual(supplied, value)) matched = value;
    if (matched === undefined) return false;
    const expires = launchTokens.get(matched)!;
    launchTokens.delete(matched);
    return expires > Date.now();
  };
  app.post('/api/auth/exchange', (req, res) => {
    const supplied = typeof req.body?.token === 'string' ? req.body.token : '';
    if (!supplied || !consumeLaunchToken(supplied)) {
      res.status(401).json({
        error: 'Nieprawidłowy lub zużyty token startowy. Otwórz adres wypisany przez Hub przy starcie (zawiera #token=…).',
      });
      return;
    }
    setSessionCookie(res, newBrowserSession());
    res.json({ ok: true, token: sessionToken, author: DEFAULT_AUTHOR, workspaceDir: hub.realWorkspaceDir, hubPort: PORT, ui, engine: hub.engine });
  });

  // Page reload / second tab: only a caller that already holds the session cookie gets the token back.
  const bootstrap: express.RequestHandler = (req, res) => {
    if (!isAllowedOrigin(req.headers.origin)) {
      res.status(403).json({ error: 'Wymagany jest nagłówek Origin lokalnego Huba.' });
      return;
    }
    const session = cookieSession(req.headers);
    if (!session) {
      res.status(401).json({
        error: 'Brak sesji. Otwórz adres wypisany przez Hub przy starcie (zawiera #token=…).',
      });
      return;
    }
    setSessionCookie(res, session);
    res.json({
      ok: true,
      token: sessionToken,
      author: DEFAULT_AUTHOR,
      workspaceDir: hub.realWorkspaceDir,
      hubPort: PORT,
      ui,
      engine: hub.engine,
    });
  };
  app.get('/api/auth/bootstrap', bootstrap);
  app.post('/api/auth/bootstrap', bootstrap);

  // Session verification middleware (PRD review pkt 11):
  // - All HTTP mutations (POST/PUT/PATCH/DELETE) REQUIRE explicit X-LexDocx-Token header
  //   (cookie alone is NEVER accepted on mutations to prevent cross-port 127.0.0.1 cookie CSRF).
  // - GET requests (e.g. file downloads via <a download>) accept header token OR a port-scoped browser-session cookie.
  const requireAuth: express.RequestHandler = (req, res, next) => {
    const headerToken =
      typeof req.headers['x-lexdocx-token'] === 'string'
        ? req.headers['x-lexdocx-token'].trim()
        : '';
    const authHeader = req.headers.authorization;
    const bearer = authHeader?.startsWith('Bearer ') ? authHeader.slice(7).trim() : '';

    const validHeader = headerToken.length > 0 && safeTimingEqual(headerToken, sessionToken);
    const validBearer = bearer.length > 0 && safeTimingEqual(bearer, sessionToken);
    const validCookie = cookieSession(req.headers) !== undefined;

    const isMutation = !['GET', 'HEAD', 'OPTIONS'].includes(req.method.toUpperCase());
    if (isMutation) {
      if (!validHeader) {
        res.status(401).json({
          error:
            'Wymagany prawidłowy nagłówek X-LexDocx-Token dla operacji zapisu.',
        });
        return;
      }
      // R3o S5: a window's write carries its session cookie; once that session has expired (or is unknown to this
      // hub) the window's write is refused, although the write token (the hub's, shared with the MCP client) is valid.
      if ((parseCookies(req.headers.cookie)[cookieName()] || '') && !validCookie) {
        res.status(401).json({
          error: 'Sesja okna LexDocx wygasła; zapis odrzucono. Otwórz nowy adres z #token=… wypisany przez Hub albo poleceniem „lex-docx-mcp --print-url”.',
        });
        return;
      }
      next();
      return;
    }

    if (!validHeader && !validBearer && !validCookie) {
      res.status(401).json({ error: 'Wymagana autoryzacja sesji lokalnego Huba MCP.' });
      return;
    }
    next();
  };

  // Fresh one-time browser URL for a caller that already holds the session token (e.g. `lex-docx-mcp --print-url`).
  app.post('/api/auth/launch', requireAuth, (_req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    res.json({ ok: true, url: launchUrl() });
  });

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true, service: 'lex-docx-mcp-hub', port: PORT });
  });

  app.get('/api/workspace/files', requireAuth, (_req, res) => {
    res.json({
      workspaceDir: hub.realWorkspaceDir,
      activeDocId: hub.getActiveDocId(),
      files: hub.listWorkspaceFiles(),
      redlineFiles: hub.listRedlineFiles(),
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
        const decodedName = decodeURIComponent(rawName);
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
        template: template as import('./src/core/document-templates').DocumentTemplateId,
        fontPreset: fontPreset as import('./src/core/document-templates').DocumentFontPreset,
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

  app.post('/api/documents/open', requireAuth, async (req, res) => {
    try {
      const filePath = String(req.body?.filePath || '');
      const mode: WorkMode = req.body?.mode === 'draft' ? 'draft' : 'review';
      const opened = await hub.openDocument(filePath, mode);
      res.json(withStateStamp({
        docId: opened.docId,
        restoredFromCheckpoint: opened.restoredFromCheckpoint,
        model: opened.model,
        snapshot: opened.snapshot,
        audit: opened.audit,
        logs: hub.getSessionLogs(opened.docId),
        ...(opened.externalChange ? { externalChange: opened.externalChange } : {}),
      }));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się otworzyć dokumentu.' });
    }
  });

  // R-WC1 / G2: discards the in-memory session and reloads the document from disk without restarting the hub.
  app.post('/api/reload', requireAuth, async (req, res) => {
    try {
      const docId = typeof req.body?.docId === 'string' ? req.body.docId.trim() : '';
      if (!docId) {
        res.status(400).json({ ok: false, code: 'invalid_request', error: 'Wskaż otwarty dokument (docId), który ma zostać przeładowany z dysku.' });
        return;
      }
      if (req.body?.confirm !== undefined && typeof req.body.confirm !== 'boolean') {
        res.status(400).json({ ok: false, code: 'invalid_request', error: 'Pole confirm przeładowania musi być wartością logiczną (true lub false).' });
        return;
      }
      const reloaded = await hub.reloadDocument(docId, { confirm: req.body?.confirm === true });
      res.json(withStateStamp({
        ok: true,
        ...reloaded,
        logs: hub.getSessionLogs(reloaded.docId),
      }));
    } catch (err) {
      if (err instanceof ReloadConfirmationRequiredError) {
        res.status(409).json({
          ok: false,
          code: err.code,
          error: err.message,
          reason: err.message,
          assistantChangesCount: err.assistantChangesCount,
          assistantCommentsCount: err.assistantCommentsCount,
          dirtyParagraphsCount: err.dirtyParagraphsCount,
        });
        return;
      }
      if (err instanceof DocumentNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      if (err instanceof ExternalChangeError) {
        res.status(409).json({ ok: false, code: err.code, error: err.message, externalChange: err.info });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się przeładować dokumentu z dysku.' });
    }
  });

  app.get('/api/documents/active', requireAuth, async (req, res) => {
    // R3h item 4: the window asks for the document it last showed; if it is open it becomes the active one.
    const wanted = typeof req.query.docId === 'string' ? req.query.docId : '';
    if (wanted) hub.activateDocument(wanted);
    const activeId = hub.getActiveDocId();
    if (!activeId) {
      res.json({ active: null });
      return;
    }
    const model = hub.getDocument(activeId);
    if (!model) {
      res.json({ active: null });
      return;
    }
    // PR4: read the stamp before building the snapshot, so a state emitted meanwhile is never shadowed by this one.
    const stateSeq = hub.currentStateSeq(activeId);
    const snapshot = await hub.executeMcpTool('inspect_document', { docId: activeId });
    const audit = hub.getAudit(activeId);
    const externalChange = hub.checkExternalChange(activeId, 'watch');
    res.json({
      active: {
        docId: activeId,
        model,
        snapshot,
        audit,
        logs: hub.getSessionLogs(activeId),
        ...(stateSeq > 0 ? { stateSeq } : {}),
        hubEpoch: hub.hubEpoch,
        ...(externalChange ? { externalChange } : {}),
      },
    });
  });

  app.post('/api/documents/:docId/mode', requireAuth, async (req, res) => {
    try {
      const mode: WorkMode = req.body?.mode === 'draft' ? 'draft' : 'review';
      const model = await hub.setWorkMode(req.params.docId, mode);
      res.json({ ok: true, mode: model.mode, docRevision: model.docRevision });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd zmiany trybu.' });
    }
  });

  app.post('/api/documents/:docId/manual-edit', requireAuth, async (req, res) => {
    try {
      const anchorId = String(req.body?.anchorId || '');
      const newText = typeof req.body?.newText === 'string' ? req.body.newText : '';
      const out = await hub.applyManualEdit(req.params.docId, anchorId, newText);
      res.json(withStateStamp(out));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd ręcznej edycji.' });
    }
  });

  app.post('/api/documents/:docId/manual-proposal/:tool(propose_insert_paragraph|propose_comment)', requireAuth, async (req, res) => {
    try {
      const tool = req.params.tool === 'propose_comment' ? 'propose_comment' : 'propose_insert_paragraph';
      const result = await hub.applyLawyerProposal(tool, { ...req.body, docId: req.params.docId });
      res.json({ tool, result });
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd ręcznej edycji.' });
    }
  });

  app.post('/api/documents/:docId/changes/:changeId/:action', requireAuth, async (req, res) => {
    try {
      const action = req.params.action === 'reject' ? 'reject' : 'accept';
      const out = await hub.resolveChange(req.params.docId, req.params.changeId, action);
      res.json(withStateStamp(out));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd obsługi zmiany.' });
    }
  });

  app.post('/api/documents/:docId/changes/:action(accept-all|reject-all)', requireAuth, async (req, res) => {
    try {
      const onlyAuthor = typeof req.body?.onlyAuthor === 'string' ? req.body.onlyAuthor : undefined;
      const out = req.params.action === 'reject-all'
        ? await hub.rejectAllChanges(req.params.docId, onlyAuthor ?? '')
        : await hub.acceptAllChanges(req.params.docId, onlyAuthor);
      res.json(withStateStamp(out));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd obsługi zmiany.' });
    }
  });

  app.post('/api/documents/:docId/comments/:commentId/resolve', requireAuth, async (req, res) => {
    try {
      const resolved = Boolean(req.body?.resolved);
      const out = await hub.resolveCommentThread(req.params.docId, req.params.commentId, resolved);
      res.json(withStateStamp(out));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Błąd aktualizacji komentarza.' });
    }
  });

  // R4g D9: deletes a whole thread of the assistant (needs `confirm: true`; without it the answer states the numbers).
  app.post('/api/documents/:docId/comments/:commentId/delete-thread', requireAuth, async (req, res) => {
    try {
      const out = await hub.deleteAssistantCommentThread(req.params.docId, req.params.commentId, req.body?.confirm === true);
      res.json(withStateStamp({ ...out, logs: hub.getSessionLogs(req.params.docId) }));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się usunąć wątku komentarzy.' });
    }
  });

  // R4g B5: the lawyer marks a comment of their own internal (kept out of the exports for the other side).
  app.post('/api/documents/:docId/comments/:commentId/internal', requireAuth, async (req, res) => {
    try {
      const out = await hub.setCommentInternal(req.params.docId, req.params.commentId, req.body?.internal as boolean);
      res.json(withStateStamp({ ...out, logs: hub.getSessionLogs(req.params.docId) }));
    } catch (err) {
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się oznaczyć komentarza.' });
    }
  });

  // R-WC5 (G4, additive): lawyer explicitly confirms (or revokes) an author alias as their own for this document.
  app.post('/api/documents/:docId/author-aliases', requireAuth, async (req, res) => {
    try {
      const alias = typeof req.body?.alias === 'string' ? req.body.alias : '';
      if (!alias.trim()) {
        res.status(400).json({ ok: false, code: 'invalid_request', error: 'Podaj nazwę aliasu autora (pole alias).' });
        return;
      }
      if (req.body?.treatAsOwn !== undefined && typeof req.body.treatAsOwn !== 'boolean') {
        res.status(400).json({ ok: false, code: 'invalid_request', error: 'Pole treatAsOwn musi być wartością logiczną (true lub false).' });
        return;
      }
      const treatAsOwn = req.body?.treatAsOwn !== false;
      const out = await hub.setAuthorAlias(req.params.docId, alias, treatAsOwn);
      res.json(withStateStamp({ ok: true, ...out, logs: hub.getSessionLogs(req.params.docId) }));
    } catch (err) {
      if (err instanceof DocumentNotFoundError) {
        res.status(404).json({ ok: false, code: err.code, error: err.message });
        return;
      }
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'Nie udało się zapisać decyzji o aliasie autora.' });
    }
  });

  app.post('/api/documents/:docId/reset', requireAuth, async (req, res) => {
    try {
      const out = await hub.resetToOriginal(req.params.docId);
      res.json(withStateStamp({ ...out, logs: hub.getSessionLogs(out.model.docId) }));
    } catch (err) {
      if (err instanceof ExternalChangeError) {
        res.status(409).json({ error: err.message, code: err.code, externalChange: err.info });
        return;
      }
      res.status(400).json({ error: err instanceof Error ? err.message : 'Nie udało się przywrócić oryginału.' });
    }
  });

  app.post('/api/documents/:docId/export', requireAuth, async (req, res) => {
    try {
      const mode: unknown = req.body?.mode;
      const lawyerAuthor =
        typeof req.body?.lawyerAuthor === 'string' ? req.body.lawyerAuthor : DEFAULT_AUTHOR;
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
        typeof req.body?.lawyerAuthor === 'string' ? req.body.lawyerAuthor : DEFAULT_AUTHOR;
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

  // R-WC3 (G1 / G2): save the live session (or live window bytes) as a new standalone copy without touching modified disk files.
  app.post(
    '/api/documents/:docId/save-copy',
    requireAuth,
    express.raw({ type: 'application/octet-stream', limit: '25mb' }),
    async (req, res) => {
      try {
        let windowBytes: Uint8Array | undefined;
        if (Buffer.isBuffer(req.body) && req.body.byteLength > 0) {
          windowBytes = new Uint8Array(req.body.buffer, req.body.byteOffset, req.body.byteLength);
        } else if (req.body && typeof req.body === 'object' && typeof (req.body as { windowBytesBase64?: unknown }).windowBytesBase64 === 'string') {
          const rawB64 = (req.body as { windowBytesBase64: string }).windowBytesBase64;
          if (!/^[A-Za-z0-9+/]*={0,2}$/.test(rawB64)) {
            res.status(400).json({ ok: false, error: 'Nieprawidłowy format windowBytesBase64.' });
            return;
          }
          const buf = Buffer.from(rawB64, 'base64');
          if (buf.byteLength > 0) windowBytes = new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
        }
        const saved = await hub.saveSessionAsCopy(req.params.docId, windowBytes ? { windowBytes } : {});
        res.json({ ...saved, logs: hub.getSessionLogs(req.params.docId) });
      } catch (err) {
        if (err instanceof DocumentNotFoundError) {
          res.status(404).json({ ok: false, code: err.code, error: err.message });
          return;
        }
        const errnoCode = (err as NodeJS.ErrnoException)?.code;
        if (typeof errnoCode === 'string' && ['ENOSPC', 'EACCES', 'EIO', 'EROFS', 'EMFILE', 'ENFILE'].includes(errnoCode)) {
          res.status(500).json({ ok: false, error: err instanceof Error ? err.message : 'Błąd zapisu pliku kopii na dysk.' });
          return;
        }
        const msg = err instanceof Error ? err.message : 'Nie udało się zapisać kopii sesji.';
        const status = /zamknięty/i.test(msg) ? 503 : 400;
        res.status(status).json({ ok: false, error: msg });
      }
    },
  );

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

  // Real MCP Tool RPC endpoint used by both multi-session stdio MCP attach clients & live MCP tool runner
  app.post('/api/mcp/call', requireAuth, async (req, res) => {
    try {
      const tool = String(req.body?.tool || '');
      const args =
        req.body?.args && typeof req.body.args === 'object'
          ? (req.body.args as Record<string, unknown>)
          : {};
      const result = await hub.executeMcpTool(tool, args);
      res.json({ tool, result });
    } catch (err) {
      res.status(400).json({
        error: err instanceof Error ? err.message : 'Błąd wywołania narzędzia MCP.',
      });
    }
  });

  // The UI is the built `dist` of this package. Vite runs only in the explicit --dev mode. Neither mode
  // ever serves the workspace, session files or the token (BEZ-02).
  const server = http.createServer(app);
  const viteWsPath = '/__vite_hmr';
  const uiRoot = path.resolve(uiDir);
  const uiBuilt = fs.existsSync(path.join(uiRoot, 'index.html'));
  if (serveUi && !dev && !uiBuilt) {
    // The API (and thus MCP, headless) keeps working; only the browser page is missing.
    console.warn(`[TropWord Hub] Nie znaleziono zbudowanego interfejsu (${path.join(uiRoot, 'index.html')}). Zbuduj go poleceniem „npm run build”.`);
  }
  const vite = serveUi && dev
    ? await (await import('vite')).createServer({
      root: packageRoot,
      configFile: path.join(packageRoot, 'vite.config.ts'),
      appType: 'spa',
      server: {
        middlewareMode: true,
        ws: { server, path: viteWsPath },
        fs: {
          deny: [
            '.env', '.env.*', '*.{crt,pem}', '**/.git/**',
            '**/*.docx', '**/*.session.json', '**/.lex-docx-hub.token', '**/hub-*.json',
            `${hub.realWorkspaceDir}/**`, `${hub.workspaceDir}/**`,
          ],
        },
      },
    })
    : undefined;
  if (serveUi && !dev && uiBuilt) {
    // express.static follows symlinks: refuse any request whose real path leaves the UI directory.
    const realUiRoot = fs.realpathSync(uiRoot);
    app.use((req, res, next) => {
      if (req.method !== 'GET' && req.method !== 'HEAD') {
        next();
        return;
      }
      let relative: string;
      try {
        relative = decodeURIComponent(req.path);
      } catch {
        res.status(400).type('text/plain; charset=utf-8').send('Nieprawidłowy adres.');
        return;
      }
      // dist/ also holds the prebuilt server bundles (scripts/build-server.mjs); the browser never gets them.
      if (isServerBundleFile(path.posix.normalize(`/${relative.replace(/\\/g, '/')}`).slice(1))) {
        res.status(404).type('text/plain; charset=utf-8').send('Nie znaleziono.');
        return;
      }
      try {
        const real = fs.realpathSync(path.join(realUiRoot, relative));
        if (real !== realUiRoot && !real.startsWith(realUiRoot + path.sep)) {
          res.status(404).type('text/plain; charset=utf-8').send('Nie znaleziono.');
          return;
        }
      } catch {
        // Missing path: static answers 404 itself.
      }
      next();
    });
    app.use(express.static(uiRoot, {
      dotfiles: 'ignore',
      index: 'index.html',
      setHeaders: (res, filePath) => {
        // Vite content-hashes everything under /assets; the HTML shell must always be revalidated.
        const relative = path.relative(uiRoot, filePath).split(path.sep).join('/');
        if (relative.startsWith('assets/')) res.setHeader('Cache-Control', 'public, max-age=31536000, immutable');
        else if (/\.html?$/i.test(filePath)) res.setHeader('Cache-Control', 'no-cache');
      },
    }));
    // No catch-all: the UI is one page served at "/"; any other path is a plain 404, never index.html.
  } else if (serveUi && !dev) {
    app.get(/^(?!\/(?:api|ws)(?:\/|$)).*/, (_req, res) => {
      res.status(503).type('text/plain; charset=utf-8').send(
        `Interfejs przeglądarkowy nie jest zbudowany: nie znaleziono pliku ${path.join(uiRoot, 'index.html')}. Uruchom „npm run build”. Narzędzia MCP działają bez interfejsu.`
      );
    });
  } else if (vite) {
    app.use(vite.middlewares);
  }

  // WebSocket Server with Origin + session authentication (PRD §5)
  const wss = new WebSocketServer({ noServer: true });
  const connectedBrowsers = new Set<WebSocket>();
  /** R3 / BEZ-09: the document each window watches; events of a document go only to its windows (audit A7). */
  const subscriptions = new Map<WebSocket, { docId: string; flush: boolean; slimModel: boolean }>();

  const send = (ws: WebSocket, data: unknown) => {
    if (ws.readyState === WebSocket.OPEN) ws.send(typeof data === 'string' ? data : JSON.stringify(data));
  };
  const broadcast = (data: { docId?: string; type?: string; payload?: unknown }) => {
    // PR5: a `doc:state` is serialized at most twice, full (sheet windows, default) and slim (Folio windows),
    // each only when a window that needs it is subscribed.
    const statePayload = data.type === 'doc:state' ? (data.payload as { model?: unknown } | undefined) : undefined;
    const canSlim = isDocumentModel(statePayload?.model);
    let full: string | undefined;
    let slim: string | undefined;
    for (const ws of connectedBrowsers) {
      const sub = subscriptions.get(ws);
      if (data.docId !== undefined && sub?.docId !== data.docId) continue;
      if (canSlim && sub?.slimModel) {
        slim ??= JSON.stringify({ ...data, payload: { ...statePayload, model: slimModelForFolio(statePayload!.model as DocumentModel) } });
        send(ws, slim);
      } else {
        full ??= JSON.stringify(data);
        send(ws, full);
      }
    }
  };

  hub.subscribe((event) => {
    broadcast(event);
  });

  // R3: before an agent's operation the windows of that document save their pending edits and answer
  // (editor:flush-ack). The hub waits at most editorFlushTimeoutMs, then goes on (decision 7).
  const pendingFlushes = new Map<string, { docId: string; waiting: Set<WebSocket>; pending: Set<string>; caret: Map<WebSocket, string>; unknown: boolean; done: () => void }>();
  hub.setEditorFlushGate((docId, docRevision) => {
    const windows = [...connectedBrowsers].filter((ws) => {
      const sub = subscriptions.get(ws);
      return sub?.docId === docId && sub.flush && ws.readyState === WebSocket.OPEN;
    });
    if (windows.length === 0) return Promise.resolve(null);
    const flushId = crypto.randomBytes(8).toString('hex');
    const started = Date.now();
    return new Promise<EditorFlushAck>((resolve) => {
      const entry = {
        docId, waiting: new Set(windows), pending: new Set<string>(), caret: new Map<WebSocket, string>(), unknown: false,
        done: () => {
          clearTimeout(timer);
          pendingFlushes.delete(flushId);
          resolve({ flushId, pendingParaIds: [...entry.pending], waitedMs: Date.now() - started, timedOut: entry.waiting.size > 0, ...(entry.unknown ? { unknown: true } : {}), ...(entry.caret.size ? { caretParaIds: [...new Set(entry.caret.values())] } : {}) });
        },
      };
      const timer = setTimeout(() => entry.done(), editorFlushTimeoutMs);
      pendingFlushes.set(flushId, entry);
      for (const ws of windows) send(ws, { type: 'editor:flush', docId, payload: { flushId, docRevision } });
    });
  });
  const acknowledgeFlush = (ws: WebSocket, flushId: unknown, docId: unknown, pendingParaIds: unknown, pendingUnknown: unknown, caretParaId: unknown) => {
    const entry = typeof flushId === 'string' ? pendingFlushes.get(flushId) : undefined;
    if (!entry || entry.docId !== docId || !entry.waiting.has(ws)) return;
    entry.waiting.delete(ws);
    if (pendingUnknown === true) entry.unknown = true;
    if (Array.isArray(pendingParaIds)) {
      for (const id of pendingParaIds) if (typeof id === 'string' && /^[0-9A-Fa-f]{1,8}$/.test(id)) entry.pending.add(id.toUpperCase());
    }
    // R3n D3b: the paragraph with the lawyer's caret (only while the lawyer is active in the window). R3o S3: kept per
    // window, so a window that closes before the flush ends takes its caret with it (dropWindow).
    if (typeof caretParaId === 'string' && /^[0-9A-Fa-f]{1,8}$/.test(caretParaId)) entry.caret.set(ws, caretParaId.toUpperCase());
    if (entry.waiting.size === 0) entry.done();
  };
  const dropWindow = (ws: WebSocket) => {
    subscriptions.delete(ws);
    for (const [, entry] of pendingFlushes) {
      entry.caret.delete(ws);
      if (entry.waiting.delete(ws) && entry.waiting.size === 0) entry.done();
    }
  };

  server.on('upgrade', (req, socket, head) => {
    const pathname = req.url?.split('?', 1)[0];
    if (!isAllowedHost(req.headers.host) || !isAllowedOrigin(req.headers.origin)) {
      socket.write('HTTP/1.1 403 Forbidden\r\n\r\n');
      socket.destroy();
      return;
    }
    if (pathname !== '/ws') {
      if (!vite || pathname !== viteWsPath) socket.destroy();
      return;
    }

    const authed = cookieSession(req.headers) !== undefined;

    if (!authed) {
      socket.write('HTTP/1.1 401 Unauthorized\r\n\r\n');
      socket.destroy();
      return;
    }

    wss.handleUpgrade(req, socket, head, (ws) => {
      wss.emit('connection', ws, req);
    });
  });

  // R3o S5: a window's WebSocket lives only as long as the browser session it was opened with; at the session's expiry
  // the hub closes it (the window then asks bootstrap, which refuses, and shows the lost session).
  const SESSION_CLOSE_CODE = 4401;
  const watchSessionExpiry = (ws: WebSocket, req: http.IncomingMessage) => {
    const id = cookieSession(req.headers);
    if (!id) return;
    const hash = hashSession(id);
    let timer: NodeJS.Timeout | undefined;
    const arm = () => {
      const expires = liveSessions().get(hash);
      if (expires === undefined) {
        ws.close(SESSION_CLOSE_CODE, 'session expired');
        return;
      }
      timer = setTimeout(arm, Math.min(Math.max(expires - Date.now(), 0) + 5, 2 ** 31 - 1));
      timer.unref();
    };
    arm();
    ws.on('close', () => clearTimeout(timer));
  };

  wss.on('connection', (ws, req: http.IncomingMessage) => {
    connectedBrowsers.add(ws);
    watchSessionExpiry(ws, req);
    broadcast({ type: 'clients:count', payload: { count: connectedBrowsers.size } } as { docId?: string });

    ws.on('message', (raw) => {
      let message: { type?: unknown; docId?: unknown; flush?: unknown; slimModel?: unknown; flushId?: unknown; pendingParaIds?: unknown; pendingUnknown?: unknown; caretParaId?: unknown };
      try {
        message = JSON.parse(String(raw));
      } catch {
        return;
      }
      if (message.type === 'subscribe') {
        if (typeof message.docId === 'string' && message.docId) {
          subscriptions.set(ws, { docId: message.docId, flush: message.flush === true, slimModel: message.slimModel === true });
          // R3d: the window (and the tests) can wait for this instead of a wall-clock delay.
          send(ws, { type: 'subscribed', docId: message.docId, payload: { flush: message.flush === true, ...(message.slimModel === true ? { slimModel: true } : {}) } });
        } else {
          dropWindow(ws);
        }
      } else if (message.type === 'editor:flush-ack') {
        acknowledgeFlush(ws, message.flushId, message.docId, message.pendingParaIds, message.pendingUnknown, message.caretParaId);
      }
    });

    ws.on('close', () => {
      connectedBrowsers.delete(ws);
      dropWindow(ws);
      broadcast({ type: 'clients:count', payload: { count: connectedBrowsers.size } } as { docId?: string });
    });
  });

  await new Promise<void>((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, listenAddress, () => {
      server.off('error', reject);
      const address = server.address();
      if (address && typeof address !== 'string') PORT = address.port;
      resolve();
    });
  });
  return {
    server,
    workspaceDir: hub.realWorkspaceDir,
    author: DEFAULT_AUTHOR,
    issueLaunchToken,
    launchUrl,
    close: async () => {
      hub.setEditorFlushGate(null);
      await hub.close();
      for (const ws of connectedBrowsers) ws.terminate();
      await vite?.close();
      await new Promise<void>((resolve, reject) => server.close((error) => error ? reject(error) : resolve()));
      wss.close();
    },
  };
}

async function startServer() {
  const cli = parseCliArgs(process.argv.slice(2));
  const port = cli.port ?? (Number(process.env.PORT) || 3000);
  const host = cli.host || process.env.HOST || '127.0.0.1';
  const workspace = cli.workspace || process.env.LEX_WORKSPACE || path.resolve('workspace-samples');
  const token = process.env.LEX_HUB_TOKEN || crypto.randomBytes(32).toString('hex');
  const dev = cli.dev === true || process.env.LEX_DEV === '1';
  const { server, close, workspaceDir, author, launchUrl } = await createServer({
    port, host, workspace, author: cli.author || process.env.LEX_AUTHOR, token, dev,
    demo: cli.demo === true || process.env.LEX_DEMO === '1',
    persistBrowserSessions: true,
  });
  const address = server.address();
  const boundPort = address && typeof address !== 'string' ? address.port : port;
  const stateDir = hubStateDir();
  let descriptorWritten = false;
  try {
    writeHubDescriptor({
      port: boundPort, token, pid: process.pid, workspace: workspaceDir, author,
      host: host === 'localhost' ? '127.0.0.1' : host, startedAt: new Date().toISOString(),
    }, stateDir);
    descriptorWritten = true;
  } catch (error) {
    console.error(`[TropWord Hub] Nie zapisano pliku odnajdywania huba w ${stateDir}: ${error instanceof Error ? error.message : error}`);
  }
  const removeDescriptor = () => {
    if (descriptorWritten) removeHubDescriptor(boundPort, process.pid, stateDir);
  };
  process.once('exit', removeDescriptor);
  for (const signal of ['SIGINT', 'SIGTERM'] as const) {
    process.once(signal, () => {
      removeDescriptor();
      void close().finally(() => process.exit(0));
      setTimeout(() => process.exit(0), 3000).unref();
    });
  }
  const urlHost = host === '::1' ? '[::1]' : host;
  console.log(`[TropWord Hub] Listening on http://${urlHost}:${boundPort} (workspace: ${workspace})`);
  const openBrowser = !cli.noOpen && process.env.LEX_NO_OPEN !== '1';
  if (cli.noPrintToken) {
    console.log('[TropWord Hub] Adres z jednorazowym tokenem nie jest wypisywany do dziennika; nowy adres wypisze „lex-docx-mcp --print-url”.');
    if (openBrowser) openInBrowser(launchUrl());
  } else {
    const url = launchUrl();
    console.log(`[TropWord Hub] Otwórz w przeglądarce (adres jednorazowy, ważny 10 min): ${url}`);
    if (openBrowser) openInBrowser(url);
  }
}

/** Starts the hub from the command line: `tsx server.ts …` below, or the prebuilt launcher `node dist/hub.mjs …`. */
export function runHubCli(): void {
  startServer().catch((err) => {
    console.error('[TropWord Hub] Fatal startup error:', err);
    process.exit(1);
  });
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  runHubCli();
}
