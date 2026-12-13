import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

/**
 * WO-R10-HOTFIX-B — F1·F3·F4 실제 화면 검증(빌드 산출물).
 *
 *  F1  같은 슬라이드의 서로 다른 도형/표 셀을 각각 편집 → 저장 → 재개방에서 미편집 텍스트 보존.
 *  F3  PPTX·DOCX 일반 모드(Developer Mode OFF)에서 트랜잭션 버튼·transactionId·내부 도형 라벨·
 *      CSV 진입점이 없고, 개발자 모드에서는 기존 진단 표면이 그대로 열린다(390px·1440px).
 *  F4  첫·중간·마지막 슬라이드에서 탭·미리보기·상태바·탐색기 강조·검사기가 같은 슬라이드를 가리킨다.
 *
 * 네이티브 창 닫기·저장 대화상자(Windows/macOS 실기)는 이 환경에 WebView가 없어 NOT RUN이다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const PPTX = resolve(here, '../../fixtures/pptx/complex-deck.pptx');
const DOCX = resolve(here, '../../fixtures/docx/complex-report.docx');
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
/** 스크린샷 보관 위치 — 환경 변수가 있을 때만 파일을 쓴다(저장소에는 커밋하지 않는다). */
const SHOTS = process.env['WO_R10_SHOTS'];

async function openPptx(page: Page, path: string = PPTX, name = 'complex-deck.pptx'): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({ name, mimeType: PPTX_MIME, buffer: readFileSync(path) });
  await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');
}

async function openDocx(page: Page): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({
    name: 'complex-report.docx',
    mimeType: DOCX_MIME,
    buffer: readFileSync(DOCX),
  });
  await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'docx');
}

/** 일반/개발자 모드 모두 런 입력칸은 "펼치기"를 눌러야 보인다. */
async function showRuns(page: Page): Promise<void> {
  const toggle = page.getByTestId('toggle-runs');
  if ((await toggle.getAttribute('aria-expanded')) !== 'true') await toggle.click();
  await expect(page.getByTestId('office-run-input').first()).toBeVisible();
}

/** 값으로 런 입력칸을 찾는다(런 순서는 픽스처 구조에 의존한다). */
async function inputIndexWithValue(page: Page, value: string): Promise<number> {
  const inputs = page.getByTestId('office-run-input');
  const count = await inputs.count();
  for (let index = 0; index < count; index += 1) {
    if ((await inputs.nth(index).inputValue()) === value) return index;
  }
  throw new Error(`런 입력칸에서 "${value}"를 찾지 못했습니다(${count}개)`);
}

async function applyRun(page: Page, index: number, text: string): Promise<void> {
  // 적용 버튼은 긴 런 목록에서 상태바에 가려질 수 있어, 편집칸에서 Enter로 적용한다.
  const input = page.getByTestId('office-run-input').nth(index);
  await input.fill(text);
  await input.press('Enter');
  await expect(input).toHaveValue(text);
}

async function saveAndReopenPptx(page: Page): Promise<void> {
  const downloadPromise = page.waitForEvent('download');
  await page.getByTestId('btn-export').click();
  const download = await downloadPromise;
  const path = await download.path();
  expect(path).not.toBeNull();
  await openPptx(page, path as string, '반영본.pptx');
}

test.describe('F1 — PPTX 다중 도형/표 셀 왕복', () => {
  test('같은 위치 번호의 두 도형을 각각 편집해 저장·재개방해도 서로 덮어쓰지 않는다', async ({ page }) => {
    await page.goto('/');
    await openPptx(page);
    await showRuns(page);

    // 슬라이드 1의 두 도형 — 둘 다 문단 1·런 1(내부 주소 p0/r0)이다.
    await expect(page.getByTestId('office-run-input')).toHaveCount(2);
    await applyRun(page, 0, '표지 — 첫 번째 도형');
    await applyRun(page, 1, '부제 — 두 번째 도형');

    await saveAndReopenPptx(page);
    await showRuns(page);
    await expect(page.getByTestId('office-run-input').nth(0)).toHaveValue('표지 — 첫 번째 도형');
    await expect(page.getByTestId('office-run-input').nth(1)).toHaveValue('부제 — 두 번째 도형');
    await expect(page.getByTestId('office-run-input')).toHaveCount(2);

    // 손대지 않은 마지막 슬라이드도 그대로다.
    await page.getByTestId('office-group-5').click();
    await showRuns(page);
    const untouched = await inputIndexWithValue(page, 'Untouched shape with its own style');
    expect(untouched).toBeGreaterThanOrEqual(0);
  });

  test('같은 슬라이드의 표 셀 두 곳을 각각 편집해 저장·재개방해도 셀끼리 섞이지 않는다', async ({ page }) => {
    await page.goto('/');
    await openPptx(page);
    await page.getByTestId('office-group-2').click();
    await showRuns(page);

    const corner = await inputIndexWithValue(page, 'Part group');
    const centre = await inputIndexWithValue(page, '5');
    await applyRun(page, centre, '다섯');
    await applyRun(page, corner, '구성 요소');

    await saveAndReopenPptx(page);
    await page.getByTestId('office-group-2').click();
    await showRuns(page);
    await expect(page.getByTestId('office-run-input').nth(corner)).toHaveValue('구성 요소');
    await expect(page.getByTestId('office-run-input').nth(centre)).toHaveValue('다섯');
    // 같은 값('5')을 가진 다른 셀은 그대로다.
    await expect(page.getByTestId('office-run-input').nth(await inputIndexWithValue(page, '5'))).toHaveValue('5');
    await expect(page.getByTestId('office-run-input').nth(await inputIndexWithValue(page, 'byte-identical unless targeted'))).toHaveValue(
      'byte-identical unless targeted',
    );
  });

  test('DOCX 문단과 표 셀을 각각 편집해 저장·재개방해도 다른 텍스트가 남는다', async ({ page }) => {
    await page.goto('/');
    await openDocx(page);
    await showRuns(page);

    await applyRun(page, await inputIndexWithValue(page, 'REPLACE_ME_DOCX'), '교체된 대상');
    await applyRun(page, await inputIndexWithValue(page, 'CELL_TARGET'), '셀 대상 교체');

    const downloadPromise = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    const download = await downloadPromise;
    const path = await download.path();
    expect(path).not.toBeNull();
    await page.getByTestId('file-input').setInputFiles({
      name: '반영본.docx',
      mimeType: DOCX_MIME,
      buffer: readFileSync(path as string),
    });
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'docx');
    await showRuns(page);

    await expect(page.getByTestId('office-run-input').nth(await inputIndexWithValue(page, '교체된 대상'))).toHaveValue('교체된 대상');
    await expect(page.getByTestId('office-run-input').nth(await inputIndexWithValue(page, '셀 대상 교체'))).toHaveValue('셀 대상 교체');
    expect(await inputIndexWithValue(page, 'only targeted run changes')).toBeGreaterThanOrEqual(0);
    expect(await inputIndexWithValue(page, 'Independent paragraph (must stay byte-identical).')).toBeGreaterThanOrEqual(0);
  });
});

test.describe('F3 — 일반 모드 개발자 정보 차단', () => {
  for (const kind of ['pptx', 'docx'] as const) {
    for (const width of [390, 1440] as const) {
      test(`${kind.toUpperCase()} ${width}px — 일반 모드에는 트랜잭션·transactionId·내부 라벨·CSV가 없고 개발자 모드에서만 열린다`, async ({
        page,
      }) => {
        await page.setViewportSize({ width, height: width === 390 ? 844 : 900 });
        await page.goto('/');
        if (kind === 'pptx') await openPptx(page);
        else await openDocx(page);

        // 1) 일반 모드: 트랜잭션 제어·transactionId·CSV 진입점·개발자 칩이 없다.
        await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'standard');
        await expect(page.getByTestId('transaction-begin')).toHaveCount(0);
        await expect(page.getByTestId('transaction-controls')).toHaveCount(0);
        await expect(page.getByTestId('office-document-id')).toHaveCount(0);
        await expect(page.getByTestId('undo-state')).toHaveCount(0);
        const bodyText = await page.locator('body').innerText();
        expect(bodyText).not.toContain('트랜잭션');
        expect(bodyText).not.toContain('transactionId');
        // 내부 도형 라벨(`Rectangle 3 · shape`)·파트 주소가 화면에 없다.
        expect(bodyText).not.toMatch(/Rectangle \d/);
        expect(bodyText).not.toMatch(/slide\d+\.xml/);
        const titles = await page.locator('[title]').evaluateAll((elements) =>
          elements.map((element) => element.getAttribute('title') ?? ''),
        );
        expect(titles.some((title) => /·\s*(shape|graphicFrame|picture|connector|group|table)\s*$/.test(title))).toBe(false);

        await page.getByTestId('more-menu').click();
        await expect(page.getByTestId('menu-export-csv')).toHaveCount(0);
        await expect(page.getByTestId('export-csv')).toHaveCount(0);
        await page.keyboard.press('Escape');
        await expect(page.getByTestId('more-menu-list')).toHaveCount(0);

        if (SHOTS !== undefined) {
          await page.screenshot({ path: resolve(SHOTS, `f3-${kind}-${width}-standard.png`), fullPage: false });
        }

        // 2) 개발자 모드: 기존 진단 표면(트랜잭션·내부 라벨)이 그대로 열린다.
        await page.getByTestId('more-menu').click();
        await page.getByTestId('mode-toggle').click();
        await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'developer');
        await expect(page.getByTestId('transaction-begin')).toBeVisible();
        await showRuns(page);
        // 개발자 칩(documentId·리비전)은 390px에서 CSS로 숨겨질 수 있지만 DOM에는 있어야 한다.
        await expect(page.getByTestId('office-document-id')).toHaveCount(1);

        if (width === 1440 && kind === 'pptx') {
          // 좌측 트리·슬라이드 이름표에 내부 도형 라벨이 보인다(개발자 모드 한정).
          const titlesDev = await page.locator('[title]').evaluateAll((elements) =>
            elements.map((element) => element.getAttribute('title') ?? ''),
          );
          expect(titlesDev.some((title) => /·\s*(shape|graphicFrame|picture)\s*$/.test(title))).toBe(true);
        }
        if (kind === 'docx') {
          // 390px에서는 탐색기가 드로어로 숨겨지지만 개발자 트리는 DOM에 있다.
          expect(await page.getByTestId('tree-node-paragraph').count()).toBeGreaterThan(0);
        }

        if (SHOTS !== undefined) {
          await page.screenshot({ path: resolve(SHOTS, `f3-${kind}-${width}-developer.png`), fullPage: false });
        }
      });
    }
  }

  test('XLSX의 CSV 진입점은 그대로다(형식별 차단이지 기능 삭제가 아니다)', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await expect(page.getByTestId('export-csv')).toBeVisible();

    await openPptx(page);
    await expect(page.getByTestId('export-csv')).toHaveCount(0);
    await page.getByTestId('more-menu').click();
    await expect(page.getByTestId('menu-export-csv')).toHaveCount(0);
  });
});

test.describe('F4 — 슬라이드 번호 일치', () => {
  test('일반 모드 문서 목록: 첫·중간·마지막 슬라이드가 미리보기·상태바와 같다', async ({ page }) => {
    await page.goto('/');
    await openPptx(page);

    const cases = [
      { item: 0, label: '슬라이드 1', status: '슬라이드 1/5', title: 'Office Standalone' },
      { item: 2, label: '슬라이드 3', status: '슬라이드 3/5', title: 'Release Notes' },
      { item: 4, label: '슬라이드 5', status: '슬라이드 5/5', title: 'Media & Theme' },
    ] as const;

    for (const item of cases) {
      await page.getByTestId(`outline-item-${item.item}`).click();
      await expect(page.getByTestId('status-bar')).toContainText(item.status);
      await expect(page.getByTestId('pptx-preview')).toContainText(item.title);
      await expect(page.getByTestId(`outline-item-${item.item}`)).toHaveAttribute('aria-current', 'true');
      // 다른 목록 항목이 함께 강조되지 않는다.
      const active = await page
        .locator('[data-testid^="outline-item-"][aria-current="true"]')
        .allInnerTexts();
      expect(active).toEqual([item.label]);
    }
  });

  test('개발자 모드: 탭·트리·상태바·검사기가 같은 슬라이드를 가리킨다', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await openPptx(page);

    // 마지막 슬라이드(5)를 탭으로 연다.
    await page.getByTestId('office-group-5').click();
    await expect(page.getByTestId('office-group-5')).toHaveAttribute('aria-selected', 'true');
    await expect(page.getByTestId('status-bar')).toContainText('슬라이드 5/5');
    await expect(page.getByTestId('pptx-preview')).toContainText('Media & Theme');
    await expect(page.getByTestId('inspector-slide-number')).toHaveText('5');

    // 첫 슬라이드(1).
    await page.getByTestId('office-group-1').click();
    await expect(page.getByTestId('status-bar')).toContainText('슬라이드 1/5');
    await expect(page.getByTestId('pptx-preview')).toContainText('Office Standalone');
    await expect(page.getByTestId('inspector-slide-number')).toHaveText('1');

    // 트리에서 중간(3) 슬라이드를 고르면 미리보기·상태바·검사기·강조가 함께 움직인다.
    const node = page.locator('[data-testid="tree-node-slide"][data-node-id="pptx:slide:2"]');
    await node.click();
    await expect(node).toHaveAttribute('aria-current', 'true');
    await expect(page.getByTestId('status-bar')).toContainText('슬라이드 3/5');
    await expect(page.getByTestId('pptx-preview')).toContainText('Release Notes');
    await expect(page.getByTestId('office-group-3')).toHaveAttribute('aria-selected', 'true');
    await expect(page.getByTestId('inspector-slide-number')).toHaveText('3');

    if (SHOTS !== undefined) {
      await page.screenshot({ path: resolve(SHOTS, 'f4-slide-3-developer-1440.png') });
    }
  });

  test('두 장짜리 새 프레젠테이션도 1/2·2/2가 어긋나지 않는다', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await page.getByTestId('btn-new-pptx').click();
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');
    await expect(page.getByTestId('status-bar')).toContainText('슬라이드 1/2');
    await expect(page.getByTestId('pptx-preview')).toContainText('새 프레젠테이션');

    await page.getByTestId('office-group-2').click();
    await expect(page.getByTestId('status-bar')).toContainText('슬라이드 2/2');
    await expect(page.getByTestId('pptx-preview')).toContainText('내용');
    await expect(page.getByTestId('inspector-slide-number')).toHaveText('2');
  });
});
