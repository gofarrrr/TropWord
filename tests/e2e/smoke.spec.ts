import { test, expect } from '@playwright/test';
import { startHub } from './hub';

test('folio window renders the working copy', async ({ page }) => {
  const hub = await startHub(['umowa-lo']);
  try {
    page.on('console', (msg) => { if (msg.type() === 'error') console.log('console:', msg.text()); });
    await page.goto(hub.launchUrl);
    await expect(page.getByTestId('folio-view')).toBeVisible({ timeout: 30_000 });
    await expect(page.getByText('UMOWA O ŚWIADCZENIE USŁUG').first()).toBeVisible({ timeout: 30_000 });
    await page.screenshot({ path: 'test-results/smoke.png' });
  } finally {
    await hub.stop();
  }
});
