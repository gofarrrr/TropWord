import type express from 'express';
import type { LexDocxHubService } from '../../hub/hub-service';
import type { BrowserSessions } from '../browser-sessions';
import type { UiKind } from '../http-guards';

/** Shared dependencies of the HTTP route registrars (`registerXRoutes(ctx)`). */
export interface ServerRouteContext {
  app: express.Express;
  hub: LexDocxHubService;
  requireAuth: express.RequestHandler;
  /** PR4: stamps an HTTP answer carrying a snapshot with the `stateSeq`/`hubEpoch` of the `doc:state` emitted for it. */
  withStateStamp: <T extends object>(out: T) => T & { stateSeq?: number; hubEpoch?: string };
  defaultAuthor: string;
  sessionToken: string;
  ui: UiKind;
  getPort: () => number;
  launchUrl: () => string;
  sessions: BrowserSessions;
  isAllowedOrigin: (value: string | undefined) => boolean;
}
