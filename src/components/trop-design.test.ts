/**
 * Trop Family Design Guard Tests (mirroring trop-v2/test/memo-design.test.ts).
 *
 * Guarantees that TropWord shares 100% of Trop's visual DNA:
 * 1. Exact Trop neutral grey ramp in Light & Dark themes.
 * 2. Exact Trop P3 status tokens (s-ok, s-chk, s-unc, s-gap, s-cli + -ink/-bg/-bg2).
 * 3. Zero banned amber hexes and zero Tailwind `amber-` classes across all of `src/`.
 * 4. One-radius discipline (--radius: 6px, 12px floating dialogs/popovers, pills), button:disabled 0.5 opacity,
 *    white-paper `.layout-page` pin in both themes, and non-empty PNG data URIs in `src/brand.ts`.
 * 5. WCAG AA contrast ratio (>= 4.5) for all core Light & Dark foreground/background pairs.
 */
import assert from 'node:assert/strict';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { iconDataUri, lightLogoDataUri, logoDataUri, logoDimensions } from '../brand';

const THIS_FILE = fileURLToPath(import.meta.url);
const SRC_DIR = resolve(THIS_FILE, '../..');
const CSS_PATH = join(SRC_DIR, 'index.css');
const CSS = readFileSync(CSS_PATH, 'utf8');

function extractBlock(css: string, selectorRegex: RegExp): string {
  const match = selectorRegex.exec(css);
  assert.ok(match, `Expected CSS block matching ${selectorRegex}`);
  let idx = match.index + match[0].length;
  let depth = 1;
  const start = idx;
  while (idx < css.length && depth > 0) {
    if (css[idx] === '{') depth += 1;
    else if (css[idx] === '}') depth -= 1;
    idx += 1;
  }
  assert.equal(depth, 0, `Unbalanced braces in block matching ${selectorRegex}`);
  return css.slice(start, idx - 1);
}

function parseTokens(block: string): Record<string, string> {
  const raw: Record<string, string> = {};
  for (const m of block.matchAll(/--([\w-]+)\s*:\s*([^;]+);/g)) {
    raw[m[1]!] = m[2]!.trim();
  }
  const resolveVar = (val: string, seen = new Set<string>()): string => {
    const varMatch = /^var\(--([\w-]+)\)$/.exec(val);
    if (!varMatch) return val;
    const key = varMatch[1]!;
    if (seen.has(key) || !(key in raw)) return val;
    seen.add(key);
    return resolveVar(raw[key]!, seen);
  };
  return Object.fromEntries(Object.entries(raw).map(([k, v]) => [k, resolveVar(v)]));
}

const lightBlock = extractBlock(CSS, /:root\s*\{/);
const darkMediaWrapper = extractBlock(CSS, /@media\s+screen\s+and\s+\(prefers-color-scheme:\s*dark\)\s*\{/);
const darkMediaBlock = extractBlock(darkMediaWrapper, /:root:not\(\[data-theme="light"\]\)\s*\{/);
const darkExplicitBlock = extractBlock(CSS, /:root\[data-theme="dark"\]\s*\{/);

const lightTokens = parseTokens(lightBlock);
const darkMediaTokens = parseTokens(darkMediaBlock);
const darkExplicitTokens = parseTokens(darkExplicitBlock);

const EXPECTED_LIGHT_GREY = {
  canvas: '#ffffff',
  paper: '#ffffff',
  card: '#ffffff',
  'bar-bg': '#ffffff',
  chrome: '#f7f7f7',
  g1: '#f7f7f7',
  g2: '#f0f0f0',
  g3: '#e6e6e6',
  radius: '6px',
  surface: '#f7f7f7',
  hover: '#f7f7f7',
  selected: '#f0f0f0',
  'selected-hover': '#e6e6e6',
  separator: '#e6e6e6',
  border: '#cfcfcf',
  text: '#242424',
  heading: '#242424',
  secondary: '#5d5d5d',
  decorative: '#767676',
  link: '#1d4ed8',
  primary: '#242424',
  'on-primary': '#ffffff',
  'primary-hover': '#0d0d0d',
  focus: '#242424',
  tooltip: '#242424',
  'on-tooltip': '#ffffff',
  'logo-day': 'block',
  'logo-night': 'none',
  'theme-moon': '1',
  'theme-sun': '0',
};

const EXPECTED_DARK_GREY = {
  canvas: '#161616',
  paper: '#161616',
  card: '#1e1e1e',
  'bar-bg': '#161616',
  chrome: '#1e1e1e',
  g1: '#1e1e1e',
  g2: '#2a2a2a',
  g3: '#333333',
  radius: '6px',
  surface: '#1e1e1e',
  hover: '#1e1e1e',
  selected: '#2a2a2a',
  'selected-hover': '#333333',
  separator: '#333333',
  border: '#555555',
  text: '#ededed',
  heading: '#ededed',
  secondary: '#a6a6a6',
  decorative: '#989898',
  link: '#93b4ff',
  primary: '#f3f3f3',
  'on-primary': '#161616',
  'primary-hover': '#d7d7d7',
  focus: '#eeeeee',
  tooltip: '#242424',
  'on-tooltip': '#ffffff',
  'logo-day': 'none',
  'logo-night': 'block',
  'theme-moon': '0',
  'theme-sun': '1',
};

const EXPECTED_P3_LIGHT = {
  's-ok': '#1b9142',
  's-chk': '#2f5c91',
  's-unc': '#d21038',
  's-gap': '#6f3ae3',
  's-cli': '#7d7d7d',
  'ok-ink': '#1a7434',
  'chk-ink': '#2f5c91',
  'unc-ink': '#c90f35',
  'gap-ink': '#6f3ae3',
  'cli-ink': '#5d5d5d',
  'ok-bg': '#edf7f0',
  'chk-bg': '#ecf4fe',
  'unc-bg': '#feefef',
  'gap-bg': '#f3f2fe',
  'cli-bg': '#f0f0f0',
  'ok-bg2': '#eaf7ee',
  'chk-bg2': '#dce9fa',
  'unc-bg2': '#fce6e8',
  'gap-bg2': '#e8e5fc',
  'cli-bg2': '#e6e6e6',
};

const EXPECTED_P3_DARK = {
  's-ok': '#4cc477',
  's-chk': '#89b4ea',
  's-unc': '#fd8a8c',
  's-gap': '#b0a2ff',
  's-cli': '#b0b0b0',
  'ok-ink': '#80d99a',
  'chk-ink': '#89b4ea',
  'unc-ink': '#fd8a8c',
  'gap-ink': '#b0a2ff',
  'cli-ink': '#c2c2c2',
  'ok-bg': '#1c3022',
  'chk-bg': '#1b2f46',
  'unc-bg': '#442323',
  'gap-bg': '#2d2945',
  'cli-bg': '#2a2a2a',
  'ok-bg2': '#25402e',
  'chk-bg2': '#243d5a',
  'unc-bg2': '#552b2b',
  'gap-bg2': '#3a3458',
  'cli-bg2': '#333333',
};

const BANNED_AMBER_HEXES = [
  '#a96300',
  '#f3bd63',
  '#875000',
  '#7a5400',
  '#fff9ee',
  '#332817',
  '#44341d',
  '#d97706',
  '#b87800',
] as const;

function walkSourceFiles(dir: string, out: string[] = []): string[] {
  for (const name of readdirSync(dir)) {
    const full = join(dir, name);
    const stat = statSync(full);
    if (stat.isDirectory()) {
      walkSourceFiles(full, out);
    } else if (full.endsWith('.ts') || full.endsWith('.tsx') || full.endsWith('.css')) {
      out.push(full);
    }
  }
  return out;
}

function relativeLuminance(hex: string): number {
  const clean = hex.replace('#', '');
  assert.equal(clean.length, 6, `Expected 6-digit hex color, got ${hex}`);
  const rgb = [0, 2, 4].map((offset) => {
    const s = parseInt(clean.slice(offset, offset + 2), 16) / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  });
  return 0.2126 * rgb[0]! + 0.7152 * rgb[1]! + 0.0722 * rgb[2]!;
}

function contrastRatio(fgHex: string, bgHex: string): number {
  const l1 = relativeLuminance(fgHex);
  const l2 = relativeLuminance(bgHex);
  const lighter = Math.max(l1, l2);
  const darker = Math.min(l1, l2);
  return (lighter + 0.05) / (darker + 0.05);
}

test('Trop design guard: exact Light and Dark neutral grey ramp matches trop-v2 1:1', () => {
  for (const [key, expected] of Object.entries(EXPECTED_LIGHT_GREY)) {
    assert.equal(lightTokens[key], expected, `Light token --${key}`);
  }
  for (const [key, expected] of Object.entries(EXPECTED_DARK_GREY)) {
    assert.equal(darkMediaTokens[key], expected, `Dark @media token --${key}`);
    assert.equal(darkExplicitTokens[key], expected, `Dark [data-theme="dark"] token --${key}`);
  }
});

test('Trop design guard: exact P3 status tokens match trop-v2 in Light and Dark themes', () => {
  for (const [key, expected] of Object.entries(EXPECTED_P3_LIGHT)) {
    assert.equal(lightTokens[key], expected, `Light P3 token --${key}`);
  }
  for (const [key, expected] of Object.entries(EXPECTED_P3_DARK)) {
    assert.equal(darkMediaTokens[key], expected, `Dark @media P3 token --${key}`);
    assert.equal(darkExplicitTokens[key], expected, `Dark [data-theme="dark"] P3 token --${key}`);
  }
});

test('Trop design guard: zero banned amber hexes and zero Tailwind amber- classes across src/', () => {
  const files = walkSourceFiles(SRC_DIR).filter((file) => resolve(file) !== resolve(THIS_FILE));
  assert.ok(files.length > 30, `Expected >30 source files under src/, got ${files.length}`);

  for (const file of files) {
    const content = readFileSync(file, 'utf8');
    const lower = content.toLowerCase();
    for (const hex of BANNED_AMBER_HEXES) {
      assert.equal(lower.includes(hex), false, `Banned amber hex ${hex} found in ${file}`);
    }
    assert.equal(
      /\bamber-\d+\b/i.test(content),
      false,
      `Banned Tailwind amber-* class found in ${file}`,
    );
  }
});

test('Trop design guard: one-radius (--radius: 6px), button:disabled opacity 0.5, .layout-page paper pin, and brand PNG data URIs', () => {
  assert.equal(lightTokens.radius, '6px');
  assert.equal(darkExplicitTokens.radius, '6px');

  assert.match(CSS, /button:disabled\s*\{[^}]*\bopacity:\s*0?\.5\s*;/);
  assert.match(
    CSS,
    /--shadow-dialog:\s*0\s+1px\s+3px\s+rgb\(0\s+0\s+0\s*\/\s*6%\),\s*0\s+10px\s+32px\s+rgb\(0\s+0\s+0\s*\/\s*10%\)\s*;/,
  );

  const pageBlock = extractBlock(CSS, /\.lexdocx-folio\s+\.layout-page\s*\{/);
  assert.match(pageBlock, /--doc-canvas:\s*#ffffff\s*;/);
  assert.match(pageBlock, /--doc-canvas-text:\s*#000000\s*;/);
  assert.match(pageBlock, /--doc-page:\s*#ffffff\s*;/);
  assert.match(pageBlock, /--doc-bg:\s*#f7f7f7\s*;/);
  assert.match(pageBlock, /--doc-text:\s*#000000\s*;/);

  // One-radius discipline across all UI components
  const componentFiles = walkSourceFiles(join(SRC_DIR, 'components')).filter((f) => f.endsWith('.tsx'));
  assert.ok(componentFiles.length >= 8);
  const forbiddenRadius = /\brounded-(?:lg|xl|2xl|md|sm|xs|card|\[5px\])\b/;
  for (const file of componentFiles) {
    const content = readFileSync(file, 'utf8');
    const match = forbiddenRadius.exec(content);
    assert.equal(match, null, `Disallowed radius class "${match?.[0]}" found in ${file}`);
  }

  // Brand PNG data URIs in src/brand.ts
  for (const [name, uri] of [
    ['iconDataUri', iconDataUri],
    ['logoDataUri', logoDataUri],
    ['lightLogoDataUri', lightLogoDataUri],
  ] as const) {
    assert.ok(uri.startsWith('data:image/png;base64,'), `${name} must be a PNG data URI`);
    assert.ok(uri.length > 200, `${name} must be non-empty`);
  }
  assert.ok(logoDimensions.width > 0 && logoDimensions.height > 0);
});

test('Trop design guard: WCAG AA contrast ratio (>= 4.5) for core Light and Dark pairings', () => {
  const pairs: Array<{ name: string; fg: string; bg: string }> = [
    // Light theme
    { name: 'light text on paper', fg: lightTokens.text!, bg: lightTokens.paper! },
    { name: 'light text on surface', fg: lightTokens.text!, bg: lightTokens.surface! },
    { name: 'light secondary on paper', fg: lightTokens.secondary!, bg: lightTokens.paper! },
    { name: 'light secondary on surface', fg: lightTokens.secondary!, bg: lightTokens.surface! },
    { name: 'light on-primary on primary', fg: lightTokens['on-primary']!, bg: lightTokens.primary! },
    { name: 'light check ink on check-soft', fg: lightTokens['chk-ink']!, bg: lightTokens['chk-bg']! },
    { name: 'light confirm ink on confirm-soft', fg: lightTokens['ok-ink']!, bg: lightTokens['ok-bg']! },
    { name: 'light danger ink on danger-soft', fg: lightTokens['unc-ink']!, bg: lightTokens['unc-bg']! },
    { name: 'light gap ink on gap-soft', fg: lightTokens['gap-ink']!, bg: lightTokens['gap-bg']! },
    // Dark theme
    { name: 'dark text on paper', fg: darkExplicitTokens.text!, bg: darkExplicitTokens.paper! },
    { name: 'dark text on card', fg: darkExplicitTokens.text!, bg: darkExplicitTokens.card! },
    { name: 'dark secondary on paper', fg: darkExplicitTokens.secondary!, bg: darkExplicitTokens.paper! },
    { name: 'dark secondary on card', fg: darkExplicitTokens.secondary!, bg: darkExplicitTokens.card! },
    { name: 'dark on-primary on primary', fg: darkExplicitTokens['on-primary']!, bg: darkExplicitTokens.primary! },
    { name: 'dark check ink on check-soft', fg: darkExplicitTokens['chk-ink']!, bg: darkExplicitTokens['chk-bg']! },
    { name: 'dark confirm ink on confirm-soft', fg: darkExplicitTokens['ok-ink']!, bg: darkExplicitTokens['ok-bg']! },
    { name: 'dark danger ink on danger-soft', fg: darkExplicitTokens['unc-ink']!, bg: darkExplicitTokens['unc-bg']! },
    { name: 'dark gap ink on gap-soft', fg: darkExplicitTokens['gap-ink']!, bg: darkExplicitTokens['gap-bg']! },
  ];

  for (const { name, fg, bg } of pairs) {
    const ratio = contrastRatio(fg, bg);
    assert.ok(
      ratio >= 4.5,
      `WCAG AA contrast failed for "${name}" (${fg} on ${bg}): ${ratio.toFixed(2)} < 4.5`,
    );
  }
});

test('Trop design guard: no invented thick colored left-edge card stripes in components', () => {
  const forbiddenStripe = /\b(?:border-l-[234]|border-l-\[|border-l-(?:check|gap|danger|confirm|ink))/;
  for (const file of walkSourceFiles(join(SRC_DIR, 'components')).filter((f) => f.endsWith('.tsx'))) {
    const content = readFileSync(file, 'utf8');
    const match = forbiddenStripe.exec(content);
    assert.equal(match, null, `Non-Trop colored left accent stripe "${match?.[0]}" found in ${file}`);
  }
});
