import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import express from 'express';
import { WebSocketServer, WebSocket } from 'ws';
import { removeHubDescriptor, writeHubDescriptor, hubStateDir } from './src/hub/discovery';
import { openInBrowser } from './src/hub/open-browser';
import { findPackageRoot, isServerBundleFile } from './src/hub/prebuilt.mjs';
import { LexDocxHubService } from './src/hub/hub-service';
import type { EngineKind } from './src/core/engine-session';
import { EDITOR_FLUSH_TIMEOUT_MS, type EditorFlushAck } from './src/hub/editor-sync';
import type { DocumentModel, DocumentSnapshot } from './src/core/types';
import { parseCliArgs } from './src/server/cli-args';
import {
  assertUiDirectoriesSafe, createHostOriginGuards, installApiGuards, installAuthLoopbackGuard, isDocumentModel, isIpv4Loopback,
  slimModelForFolio, uiFromEnvironment, type UiKind,
} from './src/server/http-guards';
import { BROWSER_SESSION_TTL_MS, createBrowserSessions, hashSession } from './src/server/browser-sessions';
import type { ServerRouteContext } from './src/server/routes/route-context';
import { registerAuthRoutes } from './src/server/routes/auth';
import { registerWorkspaceRoutes } from './src/server/routes/workspace';
import { registerDocumentRoutes } from './src/server/routes/documents';
import { registerEditorRoutes } from './src/server/routes/editor';
import { registerExportRoutes } from './src/server/routes/export';
import { registerCompareRoutes } from './src/server/routes/compare';
import { registerMcpRoutes } from './src/server/routes/mcp';

// Public surface of the server module (tests and launchers import these from here).
export { BROWSER_SESSION_TTL_MS, uiFromEnvironment, slimModelForFolio };
export { slimResponseBody } from './src/server/http-guards';
export type { UiKind };

/**
 * Directory of this package (not the process cwd): the built UI lives in `<packageRoot>/dist`. Found by walking up
 * to package.json, so it is the same when this file runs from source (`server.ts`) or as the bundle `dist/hub.mjs`.
 */
const packageRoot = findPackageRoot(import.meta.url);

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
  const guards = createHostOriginGuards(listenAddress, () => PORT);
  const { isAllowedHost, isAllowedOrigin } = guards;

  assertUiDirectoriesSafe({ serveUi, dev, packageRoot, workspaceDir: WORKSPACE_DIR, uiDir, stateDir });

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
  installApiGuards(app, guards);
  app.use(express.json({ limit: '12mb' }));

  const sessions = createBrowserSessions({
    stateDir, getPort: () => PORT, realWorkspaceDir: hub.realWorkspaceDir, persistBrowserSessions, browserSessionTtlMs, launchTokenTtlMs, sessionToken,
  });
  const { cookieSession, liveSessions, issueLaunchToken, requireAuth } = sessions;
  const launchUrl = () =>
    `http://${listenAddress === '::1' ? '[::1]' : listenAddress}:${PORT}/#token=${issueLaunchToken()}`;

  installAuthLoopbackGuard(app);

  const routeContext: ServerRouteContext = {
    app, hub, requireAuth, withStateStamp, defaultAuthor: DEFAULT_AUTHOR, sessionToken, ui, getPort: () => PORT, launchUrl, sessions, isAllowedOrigin,
  };
  registerAuthRoutes(routeContext);
  registerWorkspaceRoutes(routeContext);
  registerDocumentRoutes(routeContext);
  registerEditorRoutes(routeContext);
  registerExportRoutes(routeContext);
  registerCompareRoutes(routeContext);
  registerMcpRoutes(routeContext);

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