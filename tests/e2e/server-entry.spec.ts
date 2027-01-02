/** 서버 배포 빌드(`npm run build:server`) — 에이전트 백엔드가 없어도 문서 화면이 동작한다. */
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';

const FORM = fileURLToPath(new URL('../../fixtures/docx/golden/03-table.docx', import.meta.url));

test('에이전트가 없어도 문서를 열고, 창을 열기 전에는 요청을 보내지 않는다', async ({ page }) => {
  const agentRequests: string[] = [];
  const errors: string[] = [];
  page.on('request', (request) => {
    if (new URL(request.url()).pathname.startsWith('/v1')) agentRequests.push(request.url());
  });
  page.on('pageerror', (error) => errors.push(String(error)));
  await page.goto('http://127.0.0.1:4174/office/');
  await page.getByTestId('file-input').first().setInputFiles(FORM);
  await expect(page.getByText('표 — 병합·음영·정렬').first()).toBeVisible();
  await expect(page.getByTestId('agent-open')).toBeVisible();
  expect(agentRequests).toEqual([]);

  await page.getByTestId('agent-open').click();
  await expect(page.getByText('문서 작업은 계속할 수 있습니다', { exact: false })).toBeVisible();
  await expect(page.getByText('표 — 병합·음영·정렬').first()).toBeVisible();
  await page.getByLabel('에이전트 접기').click();
  await expect(page.getByTestId('agent-open')).toBeVisible();
  expect(errors).toEqual([]);
});

test('공개 빌드에는 에이전트 버튼이 없다', async ({ page }) => {
  await page.goto('./');
  await expect(page.getByTestId('file-input').first()).toBeAttached();
  await expect(page.getByTestId('agent-open')).toHaveCount(0);
});
