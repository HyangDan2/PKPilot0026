import { defineConfig, devices } from '@playwright/test';

/**
 * 브라우저 스모크(E2E) — `apps/workbench` production build 결과물을 preview 서버로 띄워 검증한다.
 * 실행: `npm run build && npm run test:e2e`
 */
export default defineConfig({
  testDir: './tests/e2e',
  timeout: 30_000,
  expect: { timeout: 7_000 },
  fullyParallel: true,
  forbidOnly: !!process.env.CI,
  retries: process.env.CI ? 1 : 0,
  workers: process.env.CI ? 1 : undefined,
  reporter: process.env.CI ? [['list'], ['html', { open: 'never' }]] : [['list']],
  use: {
    baseURL: 'http://127.0.0.1:4173/PKPilot0026/',
    trace: 'retain-on-failure',
    screenshot: 'only-on-failure',
  },
  projects: [{ name: 'chromium', use: { ...devices['Desktop Chrome'] } }],
  webServer: {
    command: 'npm run preview',
    url: 'http://127.0.0.1:4173/PKPilot0026/',
    reuseExistingServer: !process.env.CI,
    timeout: 120_000,
  },
});
