import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import { TEST_GLOBS } from '../../scripts/list-tests.mjs';

test('F16 npm test includes core, hub and server suites and npm has a matching lockfile', () => {
  const pkg = JSON.parse(fs.readFileSync(new URL('../../package.json', import.meta.url), 'utf8'));
  assert.equal(pkg.scripts.test, 'node scripts/run-tests.mjs');
  for (const suite of ['src/core/*.test.ts', 'src/hub/*.test.ts', 'src/server/*.test.ts']) {
    assert.ok(TEST_GLOBS.includes(suite), `Missing npm test suite: ${suite}`);
  }
  const lock = JSON.parse(fs.readFileSync(new URL('../../package-lock.json', import.meta.url), 'utf8'));
  assert.equal(lock.packages[''].devDependencies.esbuild, pkg.devDependencies.esbuild);
  const peer = lock.packages['node_modules/vite'].peerDependencies.esbuild as string;
  const esbuildVersion = lock.packages['node_modules/esbuild'].version as string;
  const esbuildMajorMinor = esbuildVersion.split('.').slice(0, 2).join('.');
  assert.ok(peer.split(' || ').some((range) => range.startsWith(`^${esbuildMajorMinor}.`)),
    `esbuild ${esbuildVersion} is outside Vite's peer range ${peer}`);
});

test('K9 the repository has no bun.lock', () => {
  assert.equal(fs.existsSync(new URL('../../bun.lock', import.meta.url)), false);
});

test('K10 the repository includes open-source license and third-party notices', () => {
  const license = fs.readFileSync(new URL('../../LICENSE', import.meta.url), 'utf8');
  const notice = fs.readFileSync(new URL('../../NOTICE', import.meta.url), 'utf8');
  const thirdParty = fs.readFileSync(new URL('../../THIRD-PARTY-NOTICES.md', import.meta.url), 'utf8');
  assert.match(license, /Apache License\s+Version 2\.0/);
  assert.match(notice, /TropWord/);
  assert.match(thirdParty, /THIRD-PARTY-NOTICES/);
});
