import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

/**
 * R1.2 B-3 — 대형 문서 UI 성능 기준선 (합성 10/30/50MB × XLSX·DOCX·PPTX).
 *
 * 생성기: `docs/engineering-b/r12-perf/generate-fixtures.ts`
 * 합성 픽스처는 커밋하지 않는다(tmp/r12-perf 등). 그래서 이 스펙은
 *   R12_PERF=1 R12_PERF_LABEL=r1-1-baseline npx playwright test tests/e2e/r12-perf.spec.ts --workers=1
 * 로 명시 실행할 때만 측정하고, 일반 `npx playwright test`에서는 skip한다.
 *
 * 측정(실제 워크벤치 · headless Chromium):
 *  - openWallMs: 파일 선택 이벤트 → 프리뷰 DOM 가시
 *  - renderSettleMs: 파일 선택 이벤트 → 가시 뒤 두 animation frame까지(페인트 안정)
 *  - editCommitMs: 편집 확정 입력(Enter/blur) → 화면 반영
 *  - undoMs: Undo 클릭 → 이전 값 화면 반영
 *  - saveWallMs: 저장/내보내기 클릭 → 다운로드 이벤트(파일 쓰기 완료)
 *  - heapUsedBefore/AfterOpen/AfterSave: CDP Performance.getMetrics JSHeapUsedSize(GC 미강제)
 *  - frame stats: 열기 동안 requestAnimationFrame 간격(최대·p95·>100ms 프레임 수)
 */
const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const PERF_DIR = process.env.R12_PERF_DIR ?? resolve(repoRoot, 'tmp/r12-perf');
const RUN = process.env.R12_PERF === '1';
const LABEL = process.env.R12_PERF_LABEL ?? 'run';
const EVIDENCE = resolve(repoRoot, `docs/engineering-b/r12-perf/evidence/perf-browser-${LABEL}.json`);

const TIERS = ['10mb', '30mb', '50mb'] as const;
const FORMATS = ['xlsx', 'docx', 'pptx'] as const;
type Tier = (typeof TIERS)[number];
type Format = (typeof FORMATS)[number];

interface BrowserPerfMeasurement {
  readonly tier: Tier;
  readonly format: Format;
  readonly fixture: string;
  readonly bytes: number;
  readonly openWallMs: number;
  readonly renderSettleMs: number;
  readonly openEngineMs: number | null;
  readonly editCommitMs: number;
  readonly undoMs: number;
  readonly saveWallMs: number;
  readonly saveEngineMs: number | null;
  readonly exportedBytes: number;
  readonly frameCount: number;
  readonly maxGapMs: number;
  readonly p95GapMs: number;
  readonly longFrames: number;
  readonly heapBeforeBytes: number | null;
  readonly heapAfterOpenBytes: number | null;
  readonly heapAfterSaveBytes: number | null;
  readonly status: 'PASS' | 'FAIL';
  readonly error?: string;
}

const results: BrowserPerfMeasurement[] = [];

function fixturePath(tier: Tier, format: Format): string {
  return resolve(PERF_DIR, `r12-${tier}-${format}.${format}`);
}

function now(): number {
  return Number(performance.now().toFixed(2));
}

async function twoAnimationFrames(page: Page): Promise<void> {
  await page.evaluate(
    () =>
      new Promise<void>((resolveFrame) => {
        requestAnimationFrame(() => requestAnimationFrame(() => resolveFrame()));
      }),
  );
}

async function installFrameRecorder(page: Page): Promise<void> {
  await page.evaluate(() => {
    const state = globalThis as unknown as { __frames?: { gaps: number[]; last: number; running: boolean } };
    const record = { gaps: [] as number[], last: performance.now(), running: true };
    state.__frames = record;
    const tick = (time: number): void => {
      if (!record.running) return;
      record.gaps.push(time - record.last);
      record.last = time;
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

type CdpSession = Awaited<ReturnType<Page['context']>['newCDPSession']>;

async function heapUsed(page: Page, session: CdpSession): Promise<number | null> {
  try {
    const metrics = (await session.send('Performance.getMetrics')) as { metrics: { name: string; value: number }[] };
    return metrics.metrics.find((metric) => metric.name === 'JSHeapUsedSize')?.value ?? null;
  } catch {
    return null;
  }
}

async function readPerf(page: Page): Promise<{ lastOpen?: { durationMs: number }; lastExport?: { durationMs: number } }> {
  return page.evaluate(
    () =>
      (globalThis as unknown as { __pkpilotPerf?: { lastOpen?: { durationMs: number }; lastExport?: { durationMs: number } } })
        .__pkpilotPerf ?? {},
  );
}

async function previewSelector(format: Format): Promise<string> {
  return format === 'xlsx' ? '[data-testid="sheet-grid"]' : format === 'docx' ? '[data-testid="docx-preview"]' : '[data-testid="pptx-preview"]';
}

async function measure(page: Page, tier: Tier, format: Format): Promise<BrowserPerfMeasurement> {
  const path = fixturePath(tier, format);
  const bytes = readFileSync(path).byteLength;
  const session = await page.context().newCDPSession(page);
  try {
    await session.send('Performance.enable');
  } catch {
    /* Performance 도메인이 없으면 heap 은 null 로 남는다. */
  }
  const debug = (message: string): void => {
    if (process.env.R12_PERF_DEBUG === '1') console.log(`[r12-perf ${tier}/${format}] ${message}`);
  };
  if (process.env.R12_PERF_DEBUG === '1') {
    page.on('console', (message) => console.log(`[r12-perf console] ${message.type()}: ${message.text().slice(0, 200)}`));
    page.on('pageerror', (error) => console.log(`[r12-perf pageerror] ${error.message}`));
    page.on('crash', () => console.log('[r12-perf crash] page crashed'));
  }
  const base: Omit<BrowserPerfMeasurement, 'openWallMs' | 'renderSettleMs' | 'editCommitMs' | 'undoMs' | 'saveWallMs'> = {
    tier,
    format,
    fixture: fixturePath(tier, format).replace(`${repoRoot}/`, ''),
    bytes,
    openEngineMs: null,
    saveEngineMs: null,
    exportedBytes: 0,
    frameCount: 0,
    maxGapMs: 0,
    p95GapMs: 0,
    longFrames: 0,
    heapBeforeBytes: null,
    heapAfterOpenBytes: null,
    heapAfterSaveBytes: null,
    status: 'PASS',
  };
  try {
    await page.goto('/');
    await expect(page.getByTestId('workbench-layout')).toBeVisible();
    await installFrameRecorder(page);
    const heapBefore = await heapUsed(page, session);

    const openStart = now();
    debug('setInputFiles');
    await page.getByTestId('file-input').setInputFiles(path);
    await expect(page.locator(await previewSelector(format))).toBeVisible({ timeout: 300_000 });
    debug('preview visible');
    await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false', { timeout: 300_000 });
    debug('busy false');
    const openEnd = now();
    await twoAnimationFrames(page);
    const settleEnd = now();
    const frames = await readFrameStats(page);
    const heapAfterOpen = await heapUsed(page, session);
    const openPerf = await readPerf(page);

    // 편집 — 첫 셀/첫 문단/첫 도형 제목만 바꾼다(대형 문서에서의 실제 UI 커밋 경로).
    debug('edit start');
    let editStart = now();
    if (format === 'xlsx') {
      await page.locator('td[aria-label="A1"]').click();
      await page.getByTestId('cell-input').fill('R1.2 perf edit');
      editStart = now();
      await page.getByTestId('cell-input').press('Enter');
      await expect(page.locator('td[aria-label="A1"]')).toContainText('R1.2 perf edit', { timeout: 120_000 });
    } else if (format === 'docx') {
      await page.getByTestId('docx-paragraph-0').dblclick();
      const editor = page.getByTestId('docx-inline-editor');
      await expect(editor).toBeVisible();
      await editor.fill('R1.2 perf edit');
      editStart = now();
      await page.getByTestId('docx-paragraph-1').click();
      await expect(page.getByTestId('docx-paragraph-0')).toContainText('R1.2 perf edit', { timeout: 120_000 });
    } else {
      await page.getByTestId('slide-item-2').dblclick();
      const editor = page.getByTestId('pptx-inline-editor');
      await expect(editor).toBeVisible();
      await editor.fill('R1.2 perf edit');
      editStart = now();
      await page.getByTestId('pptx-preview-note').click();
      await expect(page.getByTestId('slide-item-2')).toContainText('R1.2 perf edit', { timeout: 120_000 });
    }
    const editEnd = now();
    debug(`edit done ${(editEnd - editStart).toFixed(0)}ms`);

    // Undo — 원래 값 복귀.
    const undoStart = now();
    await page.getByTestId('btn-undo').click();
    if (format === 'xlsx') {
      await expect(page.locator('td[aria-label="A1"]')).toContainText('R1.2 synthetic workbook', { timeout: 120_000 });
    } else if (format === 'docx') {
      await expect(page.getByTestId('docx-paragraph-0')).toContainText('R1.2 synthetic document', { timeout: 120_000 });
    } else {
      await expect(page.getByTestId('slide-item-2')).toContainText('Slide 1 title', { timeout: 120_000 });
    }
    const undoEnd = now();
    debug(`undo done ${(undoEnd - undoStart).toFixed(0)}ms`);

    // 저장 지연을 재기 위해 방금 편집을 Redo로 되돌린 뒤 저장.
    debug('redo start');
    await page.getByTestId('btn-redo').click();
    if (format === 'xlsx') {
      await expect(page.locator('td[aria-label="A1"]')).toContainText('R1.2 perf edit', { timeout: 120_000 });
    } else if (format === 'docx') {
      await expect(page.getByTestId('docx-paragraph-0')).toContainText('R1.2 perf edit', { timeout: 120_000 });
    } else {
      await expect(page.getByTestId('slide-item-2')).toContainText('R1.2 perf edit', { timeout: 120_000 });
    }
    debug('redo done');

    const downloadPromise = page.waitForEvent('download', { timeout: 300_000 });
    const saveStart = now();
    await page.getByTestId('btn-export').click();
    debug('export clicked');
    const download = await downloadPromise;
    debug('download event');
    const downloadPath = await download.path();
    const exportedBytes = downloadPath === null ? 0 : readFileSync(downloadPath).byteLength;
    await twoAnimationFrames(page);
    const saveEnd = now();
    const heapAfterSave = await heapUsed(page, session);
    const savePerf = await readPerf(page);

    await session.detach();
    return {
      ...base,
      openWallMs: Number((openEnd - openStart).toFixed(2)),
      renderSettleMs: Number((settleEnd - openStart).toFixed(2)),
      openEngineMs: openPerf.lastOpen === undefined ? null : Number(openPerf.lastOpen.durationMs.toFixed(2)),
      editCommitMs: Number((editEnd - editStart).toFixed(2)),
      undoMs: Number((undoEnd - undoStart).toFixed(2)),
      saveWallMs: Number((saveEnd - saveStart).toFixed(2)),
      saveEngineMs: savePerf.lastExport === undefined ? null : Number(savePerf.lastExport.durationMs.toFixed(2)),
      exportedBytes,
      ...frames,
      heapBeforeBytes: heapBefore,
      heapAfterOpenBytes: heapAfterOpen,
      heapAfterSaveBytes: heapAfterSave,
      status: 'PASS',
    };
  } catch (cause) {
    await session.detach().catch(() => undefined);
    const message = cause instanceof Error ? cause.message : String(cause);
    return {
      ...base,
      openWallMs: 0,
      renderSettleMs: 0,
      editCommitMs: 0,
      undoMs: 0,
      saveWallMs: 0,
      status: 'FAIL',
      error: message,
    };
  }
}

test.describe('R1.2 B-3 — 대형 합성 픽스처 UI 성능 실측', () => {
  test.setTimeout(360_000);
  test.skip(!RUN, 'R12_PERF=1(및 generate-fixtures.ts 실행)일 때만 대형 실측을 수행한다');

  for (const tier of TIERS) {
    for (const format of FORMATS) {
      test(`${tier} ${format} — 열기·렌더·편집·Undo·저장`, async ({ page }) => {
        const path = fixturePath(tier, format);
        test.skip(!existsSync(path), `합성 픽스처 없음: ${path} — docs/engineering-b/r12-perf/generate-fixtures.ts를 먼저 실행`);
        // 일반 사용자 모드로 측정한다 — 개발자 모드는 DOCX 런 패널(수천 입력칸)을 열어 UI 비용이 달라진다.
        const measurement = await measure(page, tier, format);
        results.push(measurement);
        expect(measurement.status, measurement.error ?? '').toBe('PASS');
        expect(measurement.exportedBytes).toBeGreaterThan(0);
        expect(measurement.openWallMs).toBeGreaterThan(0);
        expect(measurement.editCommitMs).toBeGreaterThan(0);
        expect(measurement.undoMs).toBeGreaterThan(0);
        expect(measurement.saveWallMs).toBeGreaterThan(0);
      });
    }
  }

  test.afterAll(() => {
    if (!RUN) return;
    mkdirSync(dirname(EVIDENCE), { recursive: true });
    // 파일 순서 고정(병렬/실행 순서 무관).
    const ordered = [...results].sort((a, b) => {
      const tierOrder = TIERS.indexOf(a.tier) - TIERS.indexOf(b.tier);
      if (tierOrder !== 0) return tierOrder;
      return FORMATS.indexOf(a.format) - FORMATS.indexOf(b.format);
    });
    writeFileSync(
      EVIDENCE,
      `${JSON.stringify(
        {
          label: LABEL,
          generatedAt: new Date().toISOString(),
          environment: {
            baseURL: 'http://127.0.0.1:4173/PKPilot0026/',
            browser: 'Playwright Chromium headless shell (chromium_headless_shell-1259)',
            viewport: '1280×720 (Playwright 기본 Desktop Chrome)',
            node: process.version,
            note:
              '합성 픽스처는 생성기로 만든 고엔트로피 텍스트 10/30/50MB 3등급. 수치는 단일 실행(headless, 이 컨테이너) 기준이며 절대 성능 보증이 아니라 추세·비퇴화 비교용 기준선이다.',
          },
          measurements: ordered,
        },
        null,
        2,
      )}\n`,
    );
  });
});
