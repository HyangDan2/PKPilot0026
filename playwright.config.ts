import { defineConfig, devices } from '@playwright/test';

/**
 * 브라우저 스모크(E2E) — `apps/workbench` production build 결과물을 preview 서버로 띄워 검증한다.
 * 실행: `npm run build && npm run test:e2e`
 *
 * 예외 — R1.2 m-8 실패 주입 테스트(`wo-r12-b-m8-ui-e2e.spec.ts` ①)만 `import.meta.env.DEV` 한정
 * 테스트 훅을 쓰므로 DEV 서버(5173)로 실행한다. 프로덕션 번들에는 훅이 포함되지 않는다.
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
  webServer: [
    {
      // 프로덕션 빌드(preview) — 대부분의 E2E가 이 산출물을 검증한다.
      command: 'npm run preview',
      url: 'http://127.0.0.1:4173/PKPilot0026/',
      reuseExistingServer: !process.env.CI,
      timeout: 120_000,
    },
    {
      // 서버 배포 빌드(에이전트 진입점) — `server-entry.spec.ts`가 쓴다.
      command: 'npm run build:server && npx vite preview --config vite.server.config.ts --host 127.0.0.1 --port 4174',
      cwd: './apps/workbench',
      url: 'http://127.0.0.1:4174/office/',
      reuseExistingServer: !process.env.CI,
      timeout: 120_000,
    },
    {
      // R1.2 m-8 ① 실패 주입 전용 DEV 서버 — 테스트 훅이 `import.meta.env.DEV` 한정이라
      // 그 테스트만 baseURL 5173(dev)으로 실행한다. DEV 서버도 같은 `npm run build` 산출물과 무관하게
      // 소스를 직접 서빙하며, 프로덕션 preview 테스트(4173)에는 영향을 주지 않는다.
      command: 'npm run dev --workspace @pkpilot0026/workbench -- --host 127.0.0.1',
      url: 'http://127.0.0.1:5173/PKPilot0026/',
      reuseExistingServer: !process.env.CI,
      timeout: 120_000,
    },
  ],
});
