/**
 * Prebuilt server bundles (`dist/hub.mjs`, `dist/mcp-stdio.mjs`, workers), built by scripts/build-server.mjs
 * after `vite build`. Plain JavaScript on purpose: bin/lex-docx-mcp.mjs imports it before tsx is loaded.
 *
 * - `findPackageRoot` gives the package directory both from source (`src/hub/…`, `server.ts`) and from the
 *   bundles (`dist/…`), so `dist/index.html`, `vite.config.ts` and `server.ts` resolve the same way from any cwd.
 * - `freshPrebuilt` returns a bundle only when it exists and none of its recorded source files is newer than it.
 *   A missing, partial or stale build (sources edited after `npm run build`) falls back to running the TypeScript
 *   sources through tsx, so the dev workflow never runs old code. `LEX_NO_PREBUILT=1` forces the fallback.
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export const PACKAGE_NAME = 'tropword';
export const PREBUILT_DIR = 'dist';
export const PREBUILT_MANIFEST = 'prebuilt.json';

/**
 * True for a path inside dist/ (relative, `/`-separated) that is a server bundle, its source map or the manifest:
 * dist/ is also the browser UI root, and the hub must not serve its own code there.
 * @param {string} relativePath
 * @returns {boolean}
 */
export function isServerBundleFile(relativePath) {
  const name = relativePath.toLowerCase();
  if (name.includes('/')) return false;
  return name === PREBUILT_MANIFEST || name.endsWith('.mjs') || name.endsWith('.mjs.map');
}

/**
 * Walks up from the module at `fromUrl` to the directory holding this package's package.json.
 * @param {string | URL} fromUrl `import.meta.url` of the caller
 * @returns {string}
 */
export function findPackageRoot(fromUrl) {
  const start = path.dirname(fileURLToPath(fromUrl));
  let dir = start;
  for (;;) {
    try {
      const pkg = JSON.parse(fs.readFileSync(path.join(dir, 'package.json'), 'utf8'));
      if (pkg && pkg.name === PACKAGE_NAME) return dir;
    } catch {
      // No (readable) package.json here: keep walking up.
    }
    const parent = path.dirname(dir);
    if (parent === dir) throw new Error(`Nie znaleziono katalogu pakietu ${PACKAGE_NAME} (szukano od ${start}).`);
    dir = parent;
  }
}

/**
 * Absolute path of `dist/<name>` when it is usable, otherwise null.
 * @param {string} packageRoot
 * @param {string} name bundle file name inside dist/, e.g. `hub.mjs`
 * @param {NodeJS.ProcessEnv} [env]
 * @returns {string | null}
 */
export function freshPrebuilt(packageRoot, name, env = process.env) {
  if (env.LEX_NO_PREBUILT === '1') return null;
  const distDir = path.join(packageRoot, PREBUILT_DIR);
  const file = path.join(distDir, name);
  let inputs;
  let builtMs;
  try {
    const manifest = JSON.parse(fs.readFileSync(path.join(distDir, PREBUILT_MANIFEST), 'utf8'));
    inputs = manifest?.entries?.[name];
    builtMs = fs.statSync(file).mtimeMs;
  } catch {
    return null;
  }
  if (!Array.isArray(inputs) || inputs.length === 0) return null;
  for (const rel of inputs) {
    try {
      if (fs.statSync(path.join(packageRoot, rel)).mtimeMs > builtMs) return null;
    } catch {
      return null;
    }
  }
  return file;
}
