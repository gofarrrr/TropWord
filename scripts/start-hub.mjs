#!/usr/bin/env node
/**
 * `npm start`: runs the hub with the same arguments as `tsx server.ts` (--workspace, --port, --author, --host,
 * --no-open, --demo, …). Uses the prebuilt dist/hub.mjs when `npm run build` made it and the sources have not
 * changed since; otherwise runs server.ts through tsx, exactly as before.
 */
import { pathToFileURL } from 'node:url';
import { findPackageRoot, freshPrebuilt } from '../src/hub/prebuilt.mjs';

const bundle = freshPrebuilt(findPackageRoot(import.meta.url), 'hub.mjs');
if (bundle) {
  await import(pathToFileURL(bundle).href);
} else {
  const { register } = await import('tsx/esm/api');
  register();
  const { runHubCli } = await import('../server.ts');
  runHubCli();
}
