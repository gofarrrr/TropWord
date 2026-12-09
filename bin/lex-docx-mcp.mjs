#!/usr/bin/env node
// Entry point of the `lex-docx-mcp` command (package.json "bin"): runs the TypeScript MCP stdio server
// from any working directory. Arguments: --workspace <dir> --port <n> --author <name> --no-open --print-url.
import { register } from 'tsx/esm/api';

register();
await import('../src/mcp/stdio-server.ts');
