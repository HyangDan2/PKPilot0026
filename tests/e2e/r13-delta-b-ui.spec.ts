import { mkdirSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

/**
 * R1.3 FINAL delta — B 통합 E2E (Futaba M-1 · m-1 · m-2 · m-3 · m-4 / Acting PO #8003265978).
 *
 *  - D1 DOCX: 텍스트 상자(wps) 안 중첩 그림 1개 + 본문 그림 2개.
 *      · 중첩 해당 그림은 다른 사진으로 대체되지 않고 **명시 미지원 배지**(`unsupportedShape`)로 표시된다.
 *      · 뒤 본문 그림 2개는 실제 파일(PNG · JPEG) 그대로 `<img>` 실렌더링된다(imageOrdinal 1:1).
 *      · m-4: 이미지는 `data:` URL `<img>`만 쓴다 — 외부 fetch·`<object>`·`<iframe>`·HTML 렌더 없음.
 *  - XLSX m-3: 삭제 구간에 걸친 하이퍼링크/그림 앵커 거절 사유를 한국어로 분명히 보여 주고 문서를 바꾸지 않는다.
 *  - XLSX delta m-1: oneCell 앵커 내부 삽입 거절 사유를 상태 알림에 그대로 보여 준다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const FIXTURES = {
  /** golden/04-image.docx 기반: 텍스트 상자 안 중첩 그림(rId10=JPEG) + 본문 그림 2개(rId9 PNG · rId10 JPEG). */
  d1: resolve(root, 'fixtures/docx/r13-delta-d1-textbox-nested.docx'),
  xlsx: resolve(root, 'fixtures/xlsx/advanced-workbook.xlsx'),
} as const;
const SHOTS = process.env['R13_DELTA_SHOTS'];

async function captureErrors(page: Page): Promise<string[]> {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(`console: ${message.text()}`);
  });
  page.on('pageerror', (error) => errors.push(`pageerror: ${String(error)}`));
  return errors;
}

async function settle(page: Page): Promise<void> {
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false', { timeout: 20_000 });
}

async function screenshot(page: Page, name: string): Promise<void> {
  if (SHOTS === undefined) return;
  mkdirSync(SHOTS, { recursive: true });
  await page.screenshot({ path: join(SHOTS, `${name}.png`), fullPage: false });
}

test.describe('R1.3 FINAL delta B — D1 DOCX 중첩 그림 fallback · 본문 그림 2개 실렌더링', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('D1: 텍스트 상자 안 그림은 명시 미지원(다른 사진 대체 금지), 본문 그림 2개는 PNG/JPEG 실제 파일로 렌더된다', async ({ page }) => {
    test.setTimeout(90_000);
    const errors = await captureErrors(page);
    const externalRequests: string[] = [];
    page.on('request', (request) => {
      const url = request.url();
      if (!url.startsWith('http://127.0.0.1:4173') && !url.startsWith('data:') && !url.startsWith('blob:')) {
        externalRequests.push(url);
      }
    });
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(FIXTURES.d1);
    await expect(page.getByTestId('docx-preview')).toBeVisible({ timeout: 20_000 });
    await settle(page);

    // 1) 텍스트 상자 중첩 그림(TextBox 1) — 명시 미지원 배지 1개, <img> 없음(다른 사진으로 대체 금지).
    const unsupported = page.getByTestId('docx-image-unsupported');
    await expect(unsupported).toHaveCount(1);
    await expect(unsupported).toContainText('그림 · 지원하지 않는 도형(텍스트 상자 등)');
    await expect(unsupported).toHaveAttribute('data-reason', 'unsupportedShape');
    await expect(unsupported).toHaveAttribute('data-doc-name', 'TextBox 1');
    await expect(unsupported.locator('img')).toHaveCount(0);

    // 2) 본문 그림 2개 — Picture 1(PNG) · Picture 2(JPEG)가 정확한 파트로 실렌더링.
    const rendered = page.getByTestId('docx-image');
    await expect(rendered).toHaveCount(2);
    await expect
      .poll(async () =>
        rendered.locator('img').evaluateAll((images) =>
          images.every((image) => (image as HTMLImageElement).complete && (image as HTMLImageElement).naturalWidth > 0),
        ),
      )
      .toBe(true);

    const details = await rendered.evaluateAll((nodes) =>
      nodes.map((node) => {
        const img = node.querySelector('img') as HTMLImageElement | null;
        const src = img?.src ?? '';
        const base64 = src.startsWith('data:') ? src.slice(src.indexOf(',') + 1) : '';
        const head = base64 === '' ? [] : Array.from(atob(base64.slice(0, 16))).slice(0, 8).map((ch) => ch.charCodeAt(0));
        return {
          part: node.getAttribute('data-part'),
          contentType: node.getAttribute('data-content-type'),
          docName: node.getAttribute('data-doc-name'),
          srcPrefix: src.slice(0, 24),
          origin: src.startsWith('data:') ? 'data' : 'other',
          naturalWidth: img?.naturalWidth ?? 0,
          naturalHeight: img?.naturalHeight ?? 0,
          head,
        };
      }),
    );
    expect(details).toHaveLength(2);
    // 이미지 순서·파일·파일 시그니처가 서로 바뀌지 않았다(001 이미지→PNG, 002 이미지→JPEG).
    expect(details[0]).toMatchObject({
      part: 'word/media/image1.png',
      contentType: 'image/png',
      docName: 'Picture 1',
      origin: 'data',
    });
    expect(details[1]).toMatchObject({
      part: 'word/media/image2.jpg',
      contentType: 'image/jpeg',
      docName: 'Picture 2',
      origin: 'data',
    });
    expect(details[0]!.srcPrefix).toContain('data:image/png;base64,');
    expect(details[1]!.srcPrefix).toContain('data:image/jpeg;base64,');
    // PNG 8바이트 시그니처 · JPEG SOI/APP0(FF D8 FF) — 렌더된 바이트가 실제 파일 종류와 일치.
    expect(details[0]!.head.slice(0, 4)).toEqual([0x89, 0x50, 0x4e, 0x47]);
    expect(details[1]!.head.slice(0, 3)).toEqual([0xff, 0xd8, 0xff]);
    expect(details[0]!.naturalWidth).toBeGreaterThan(0);
    expect(details[1]!.naturalWidth).toBeGreaterThan(0);

    // 3) m-4 이미지 경계 — 모든 <img>는 data: URL, 외부 fetch·HTML/개체 렌더(<object>/<iframe>/<embed>) 없음.
    const docxImages = await page
      .getByTestId('docx-preview')
      .locator('img')
      .evaluateAll((images) => images.map((image) => (image as HTMLImageElement).src.startsWith('data:image/')));
    expect(docxImages).toEqual([true, true]);
    await expect(page.getByTestId('docx-preview').locator('object, iframe, embed')).toHaveCount(0);
    expect(externalRequests).toEqual([]);

    await screenshot(page, 'r13_delta_docx_d1');
    expect(errors).toEqual([]);
  });
});

test.describe('R1.3 FINAL delta B — XLSX m-3·m-1 거절 사유 표시', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('m-3: 하이퍼링크·그림 앵커가 걸친 행 삭제는 사유(delete-overlap)를 분명히 표시하고 문서를 바꾸지 않는다', async ({ page }) => {
    test.setTimeout(90_000);
    const errors = await captureErrors(page);
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(FIXTURES.xlsx);
    await expect(page.getByTestId('sheet-grid')).toBeVisible({ timeout: 20_000 });
    await settle(page);

    // 조건부 시트: A2(서울)에 하이퍼링크(location 표!A1). 2행 삭제 → delete-overlap(hyperlinks).
    await expect(page.locator('td[aria-label="A2"]')).toContainText('서울');
    await page.locator('[data-row-header="1"]').click({ button: 'right' });
    await expect(page.getByTestId('grid-context-menu')).toBeVisible();
    await page.getByTestId('sheet-context-row-delete').click();
    const notice = page.getByTestId('status-notice');
    await expect(notice).toHaveAttribute('data-kind', 'error');
    await expect(notice).toContainText('행 삭제 거절');
    await expect(notice).toContainText('하이퍼링크');
    await expect(notice).toContainText('delete-overlap');
    await expect(notice).toContainText('문서는 바뀌지 않았습니다');
    await expect(notice).toContainText('하이퍼링크(A2)');
    // 말줄임에도 전체 문구를 hover title로 확인할 수 있다.
    await expect(notice).toHaveAttribute('title', /하이퍼링크\(A2\)/);
    // 문서 무변경 — 원래 셀 내용 그대로.
    await expect(page.locator('td[aria-label="A2"]')).toContainText('서울');
    await screenshot(page, 'r13_delta_xlsx_m3_hyperlink');

    // 개체 시트: oneCell 앵커(2~9행) 그림 1개. 3행 삽입 → oneCell 내부 삽입 거절(m-1).
    await page.getByTestId('sheet-tab-2').click();
    await expect(page.getByTestId('xlsx-image-anchor')).toHaveCount(1, { timeout: 10_000 });
    await page.locator('[data-row-header="2"]').click({ button: 'right' });
    await page.getByTestId('sheet-context-row-insert').click();
    await expect(notice).toHaveAttribute('data-kind', 'error');
    await expect(notice).toContainText('행 삽입 거절');
    await expect(notice).toContainText('그림(oneCell 앵커)');
    await expect(notice).toContainText('oneCell-anchor-interior-insert');
    await expect(notice).toContainText('문서는 바뀌지 않았습니다');

    // 같은 시트 3행 삭제 → 그림·개체 앵커 delete-overlap(drawing).
    await page.locator('[data-row-header="2"]').click({ button: 'right' });
    await page.getByTestId('sheet-context-row-delete').click();
    await expect(notice).toHaveAttribute('data-kind', 'error');
    await expect(notice).toContainText('행 삭제 거절');
    await expect(notice).toContainText('그림·개체');
    await expect(notice).toContainText('delete-overlap');
    await expect(notice).toContainText('문서는 바뀌지 않았습니다');
    // 그림은 그대로 남아 있다(문서 무변경).
    await expect(page.getByTestId('xlsx-image-anchor')).toHaveCount(1);
    await screenshot(page, 'r13_delta_xlsx_m3_drawing');

    expect(errors).toEqual([]);
  });
});
