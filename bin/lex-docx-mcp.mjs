#!/usr/bin/env node
// Entry point of the `lex-docx-mcp` command (package.json "bin"): runs the MCP stdio server from any working
// directory. Arguments: --workspace <dir> --port <n> --author <name> --no-open --print-url.
// After `npm run build` it loads the prebuilt dist/mcp-stdio.mjs (no tsx, faster start); without a build, or
// when the sources changed after the build, it runs src/mcp/stdio-server.ts through tsx as before.
import { findPackageRoot, freshPrebuilt } from '../src/hub/prebuilt.mjs';
import { pathToFileURL } from 'node:url';

const bundle = freshPrebuilt(findPackageRoot(import.meta.url), 'mcp-stdio.mjs');
if (bundle) {
  await import(pathToFileURL(bundle).href);
} else {
  const { register } = await import('tsx/esm/api');
  register();
  await import('../src/mcp/stdio-server.ts');
}
