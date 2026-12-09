import { defineConfig } from '@playwright/test';

// R3: browser tests of the folio window (npm run test:e2e). Not part of `npm test`: CI has no browser yet.
// Chromium build 1187 (Playwright 1.55.0) is used from the local cache; nothing is downloaded.
export default defineConfig({
  testDir: 'tests/e2e',
  timeout: 240_000,
  workers: 1,
  reporter: [['list']],
  use: { headless: true, viewport: { width: 1400, height: 900 } },
});
