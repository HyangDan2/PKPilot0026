import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

// Phase 2 기본값은 일반 사용자 모드다 — 이 스펙은 기존 테스트벤치 표면을 검증한다.
test.beforeEach(async ({ page }) => {
  await enableDeveloperMode(page);
});

/**
 * B404·B405·B406 — 브라우저 실측(실제 워크벤치 · 실제 파일).
 *
 * - Import/Export 지연: `window.__pkpilotPerf`(앱이 기록) + 업로드→상태 표시 wall time
 * - Preview Rendering: 그리드가 보이는 시점까지의 wall time
 * - UI 응답성: 업로드 동안 requestAnimationFrame 간격을 기록해 최대/95백분위 공백을 잰다
 * - 메모리: CDP `Performance.getMetrics`의 JSHeapUsedSize 전/후
 * - Web Worker 효과: 같은 대형 파일을 `?worker=off`(메인 스레드)와 비교
 */
const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const FIXTURES = {
  small: resolve(repoRoot, 'fixtures/xlsx/golden/01-minimal.xlsx'),
  medium: resolve(repoRoot, 'fixtures/xlsx/golden/15-mixed-complex.xlsx'),
  large: resolve(repoRoot, 'fixtures/xlsx/golden/14-large-2000.xlsx'),
};
const EVIDENCE = resolve(repoRoot, 'docs/engineering-b/wo-0004/evidence/perf-browser.json');

interface BrowserMeasurement {
  readonly fixture: string;
  readonly mode: 'worker' | 'main';
  readonly uploadWallMs: number;
  readonly openDurationMs: number;
  readonly previewVisibleMs: number;
  readonly exportWallMs: number;
  readonly exportDurationMs: number;
  readonly frameCount: number;
  readonly maxGapMs: number;
  readonly p95GapMs: number;
  readonly longFrames: number;
  readonly heapBeforeBytes: number | null;
  readonly heapAfterImportBytes: number | null;
  readonly heapAfterExportBytes: number | null;
  readonly bytes: number;
  readonly exportedBytes: number;
  readonly secondOpenDurationMs: number | null;
}

async function installFrameRecorder(page: Page): Promise<void> {
  await page.evaluate(() => {
    const state = globalThis as unknown as { __frames?: { gaps: number[]; last: number; running: boolean } };
    const record = { gaps: [] as number[], last: performance.now(), running: true };
    state.__frames = record;
    const tick = (now: number): void => {
      if (!record.running) return;
      record.gaps.push(now - record.last);
      record.last = now;
      requestAnimationFrame(tick);
    };
    requestAnimationFrame(tick);
  });
}

async function readFrameStats(page: Page): Promise<{ frameCount: number; maxGapMs: number; p95GapMs: number; longFrames: number }> {
  return page.evaluate(() => {
    const state = globalThis as unknown as { __frames?: { gaps: number[]; running: boolean } };
    const gaps = state.__frames?.gaps ?? [];
    if (state.__frames !== undefined) state.__frames.running = false;
    const sorted = [...gaps].sort((a, b) => a - b);
    const p95 = sorted[Math.min(sorted.length - 1, Math.floor(sorted.length * 0.95))] ?? 0;
    return {
      frameCount: gaps.length,
      maxGapMs: Number((sorted[sorted.length - 1] ?? 0).toFixed(1)),
      p95GapMs: Number(p95.toFixed(1)),
      longFrames: gaps.filter((gap) => gap > 100).length,
    };
  });
}

async function heapUsed(page: Page, session: Awaited<ReturnType<Page['context']>['newCDPSession']>): Promise<number | null> {
  try {
    const metrics = (await session.send('Performance.getMetrics')) as { metrics: { name: string; value: number }[] };
    return metrics.metrics.find((metric) => metric.name === 'JSHeapUsedSize')?.value ?? null;
  } catch {
    return null;
  }
}

async function measureOnce(
  page: Page,
  fixture: keyof typeof FIXTURES,
  workerOn: boolean,
  secondOpen = false,
): Promise<BrowserMeasurement> {
  const session = await page.context().newCDPSession(page);
  await page.goto(workerOn ? '/' : '/?worker=off');
  await expect(page.getByTestId('workbench-layout')).toBeVisible();
  await installFrameRecorder(page);
  const heapBefore = await heapUsed(page, session);

  const uploadStarted = Date.now();
  await page.getByTestId('file-input').setInputFiles(FIXTURES[fixture]);
  const previewStarted = Date.now();
  await expect(page.getByTestId('sheet-grid')).toBeVisible();
  const previewVisibleMs = Date.now() - previewStarted;
  await expect(page.getByTestId('status-notice')).toContainText('시트');
  const uploadWallMs = Date.now() - uploadStarted;
  const heapAfterImport = await heapUsed(page, session);
  const frames = await readFrameStats(page);
  const openPerf = await page.evaluate(() => (globalThis as unknown as { __pkpilotPerf?: { lastOpen?: { durationMs: number; mode: string } } }).__pkpilotPerf?.lastOpen ?? null);

  const pending = page.waitForEvent('download');
  const exportStarted = Date.now();
  await page.getByTestId('btn-export').click();
  const download = await pending;
  const path = await download.path();
  const exportedBytes = path === null ? 0 : readFileSync(path).byteLength;
  await expect(page.getByTestId('export-verified')).toContainText('통과');
  const exportWallMs = Date.now() - exportStarted;
  const heapAfterExport = await heapUsed(page, session);
  const exportPerf = await page.evaluate(() => (globalThis as unknown as { __pkpilotPerf?: { lastExport?: { durationMs: number; mode: string } } }).__pkpilotPerf?.lastExport ?? null);
  let secondOpenDurationMs: number | null = null;
  if (secondOpen) {
    // 워커가 이미 살아 있는 상태의 두 번째 열기 — 시작 비용을 뺀 값.
    await page.getByTestId('file-input').setInputFiles(FIXTURES[fixture]);
    await expect(page.getByTestId('status-notice')).toContainText('시트');
    secondOpenDurationMs = await page.evaluate(
      () =>
        Number(
          (
            (globalThis as unknown as { __pkpilotPerf?: { lastOpen?: { durationMs: number } } }).__pkpilotPerf?.lastOpen
              ?.durationMs ?? 0
          ).toFixed(1),
        ),
    );
  }
  await session.detach();

  return {
    fixture,
    mode: openPerf?.mode === 'worker' ? 'worker' : 'main',
    uploadWallMs,
    openDurationMs: Number((openPerf?.durationMs ?? 0).toFixed(1)),
    previewVisibleMs,
    exportWallMs,
    exportDurationMs: Number((exportPerf?.durationMs ?? 0).toFixed(1)),
    ...frames,
    heapBeforeBytes: heapBefore,
    heapAfterImportBytes: heapAfterImport,
    heapAfterExportBytes: heapAfterExport,
    bytes: readFileSync(FIXTURES[fixture]).byteLength,
    exportedBytes,
    secondOpenDurationMs,
  };
}

test.describe.serial('B404·B405·B406 — 성능 실측과 UI 응답성', () => {
  const results: BrowserMeasurement[] = [];

  for (const fixture of ['small', 'medium', 'large'] as const) {
    test(`${fixture} XLSX — 워커 경로 열기/내보내기 지연과 프레임 공백`, async ({ page }) => {
      const measurement = await measureOnce(page, fixture, true, fixture === 'large');
      results.push(measurement);
      expect(measurement.exportedBytes).toBeGreaterThan(0);
      expect(measurement.openDurationMs).toBeGreaterThan(0);
      // 48KiB를 넘는 대형 파일만 워커에서 연다(작은 파일은 워커 시작 비용이 더 크다).
      expect(measurement.mode).toBe(fixture === 'large' ? 'worker' : 'main');
    });
  }

  test('large XLSX — worker=off(메인 스레드)와 응답성 비교', async ({ page }) => {
    const off = await measureOnce(page, 'large', false);
    results.push(off);
    expect(off.mode).toBe('main');
    const worker = results.find((entry) => entry.fixture === 'large' && entry.mode === 'worker');
    expect(worker).toBeDefined();
    // 워커 경로는 유휴 프레임 공백이 더 짧아야 한다(동일 조건·동일 기기).
    expect(worker?.maxGapMs ?? Number.POSITIVE_INFINITY).toBeLessThanOrEqual(off.maxGapMs + 5);
  });

  test.afterAll(() => {
    mkdirSync(dirname(EVIDENCE), { recursive: true });
    writeFileSync(
      EVIDENCE,
      `${JSON.stringify(
        {
          generatedAt: new Date().toISOString(),
          environment: {
            baseURL: 'http://127.0.0.1:4173/PKPilot0026/',
            browser: 'Playwright Chromium (headless shell 1259)',
            viewport: '1280×720 (Playwright 기본 Desktop Chrome)',
            note: 'CDP Performance.getMetrics JSHeapUsedSize — GC 미강제',
          },
          measurements: results,
        },
        null,
        2,
      )}\n`,
    );
  });
});
