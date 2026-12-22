import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Download, Page } from '@playwright/test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { readZipEntries, zipText } from './ooxml-format';

/**
 * R1.2 H-1/H-2/H-3 — Contract v1.2.0 엔진 읽기/편집 표면의 Workbench UI 연동 E2E.
 *
 *  - H-1: `pptx.render.inspect`·`docx.render.inspect`가 돌려주는 런 서식(굵게·기울임·밑줄·색·
 *         글꼴 크기·하이퍼링크)을 미리보기 런에 표시하고, 그룹(p:grpSp) 자식을 엔진이 해석한
 *         `transform.resolved` 좌표로 배치한다(Workbench ZIP/XML 직접 수정 0줄).
 *  - H-2: `xlsx.sheet.rename`의 `rewritten` 보고를 상태 메시지로 노출하고, 저장·재개방 뒤에도
 *         이름과 참조(차트·하이퍼링크)가 유지되는지 다운로드 바이트의 XML로 확인한다.
 *  - H-3: `xlsx.styles.compact`를 탐색기 "스타일 정리" 진입점으로 실행하고, 결과 값·Undo/Redo·
 *         저장·재개방 라운드트립(재호출 No-op)을 확인한다.
 *
 * 일반 사용자 모드(기본값) 그대로 실행한다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const PPTX = resolve(here, '../../fixtures/pptx/complex-deck.pptx');
const PPTX_SHAPES = resolve(here, '../../fixtures/pptx/golden/10-shapes.pptx');
const PPTX_LINKS = resolve(here, '../../fixtures/pptx/golden/13-hyperlinks.pptx');
const DOCX = resolve(here, '../../fixtures/docx/complex-report.docx');
const XLSX_ADVANCED = resolve(here, '../../fixtures/xlsx/advanced-workbook.xlsx');
const XLSX_DEMO = resolve(here, '../../fixtures/xlsx/demo-workbook.xlsx');

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function openBuffer(page: Page, name: string, mimeType: string, bytes: Uint8Array): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({ name, mimeType, buffer: Buffer.from(bytes) });
  await expect(page.getByTestId('status-notice')).toContainText(name, { timeout: 20_000 });
}

async function download(page: Page, trigger: () => Promise<void>): Promise<{ name: string; bytes: Buffer }> {
  const pending = page.waitForEvent('download');
  await trigger();
  const result: Download = await pending;
  const path = await result.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return { name: result.suggestedFilename(), bytes: readFileSync(path) };
}

function saveState(page: Page) {
  return page.getByTestId('save-state');
}

test.describe('R1.2 H-1 — PPTX/DOCX render.inspect 런 서식·그룹 좌표 미리보기', () => {
  test('PPTX 런 서식(굵게·기울임·밑줄·색·크기)과 다중 런을 슬라이드 미리보기에 표시한다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');

    // 슬라이드 1 — 40pt 흰색 굵은 제목 런
    const titleRun = page.getByTestId('slide-item-2').getByTestId('pptx-run').first();
    await expect(titleRun).toHaveText('Office Standalone');
    await expect(titleRun).toHaveAttribute('data-bold', 'true');
    await expect(titleRun).toHaveAttribute('data-italic', 'false');
    await expect(titleRun).toHaveAttribute('data-color', '#FFFFFF');
    await expect(titleRun).toHaveAttribute('data-font-size', '40');
    expect(await titleRun.evaluate((el) => getComputedStyle(el).fontWeight)).toBe('700');
    expect(await titleRun.evaluate((el) => getComputedStyle(el).color)).toBe('rgb(255, 255, 255)');

    // 슬라이드 3 — 한 문단 안 서로 다른 서식의 다중 런
    await page.getByTestId('office-group-3').click();
    const runs = page.getByTestId('slide-item-3').getByTestId('pptx-run');
    await expect(runs).toHaveCount(5);
    await expect(runs.nth(0)).toHaveText('Sprint ');
    await expect(runs.nth(0)).toHaveAttribute('data-bold', 'true');
    await expect(runs.nth(0)).toHaveAttribute('data-color', '#1F4E79');
    await expect(runs.nth(0)).toHaveAttribute('data-font-size', '18');
    await expect(runs.nth(1)).toHaveText('32');
    await expect(runs.nth(1)).toHaveAttribute('data-color', '#C00000');
    await expect(runs.nth(2)).toHaveText(' — OPC layer keeps ');
    await expect(runs.nth(2)).toHaveAttribute('data-bold', 'false');
    await expect(runs.nth(2)).toHaveAttribute('data-color', '#333333');
    await expect(runs.nth(3)).toHaveText('every untouched part');
    await expect(runs.nth(3)).toHaveAttribute('data-italic', 'true');
    await expect(runs.nth(3)).toHaveAttribute('data-underline', 'true');
    await expect(runs.nth(3)).toHaveAttribute('data-color', '#0B1B33');
    expect(await runs.nth(3).evaluate((el) => getComputedStyle(el).fontStyle)).toBe('italic');
    expect(await runs.nth(3).evaluate((el) => getComputedStyle(el).textDecorationLine)).toContain('underline');
    expect(await runs.nth(3).evaluate((el) => parseFloat(getComputedStyle(el).fontSize))).toBeCloseTo(18, 1);
    expect(pageErrors).toEqual([]);
  });

  test('PPTX 그룹(p:grpSp) 자식은 엔진이 해석한 좌표로 배치되고 그룹 배지가 미지원으로 남지 않는다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX_SHAPES);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');

    const group = page.getByTestId('slide-item-7');
    await expect(group).toBeVisible();
    await expect(group).toHaveAttribute('data-kind', 'group');
    await expect(group).toHaveAttribute('data-resolved-geometry', 'true');
    await expect(page.getByTestId('pptx-group-badge-7')).toHaveText('그룹');
    await expect(page.getByTestId('pptx-preview-note')).not.toContainText('그룹 도형');

    const childA = page.getByTestId('slide-item-8');
    const childB = page.getByTestId('slide-item-9');
    await expect(childA).toHaveAttribute('data-group-child', 'true');
    await expect(childA).toHaveAttribute('data-resolved-geometry', 'true');
    await expect(childA.getByTestId('pptx-run').first()).toHaveText('그룹 A');
    await expect(childB).toHaveAttribute('data-group-child', 'true');
    await expect(childB.getByTestId('pptx-run').first()).toHaveText('그룹 B');

    // 자식 두 개가 그룹 틀 안에, 서로 겹치지 않게 나란히 놓인다(해석 좌표 = 원시 좌표인 픽스처).
    const [groupBox, boxA, boxB] = await Promise.all([group.boundingBox(), childA.boundingBox(), childB.boundingBox()]);
    expect(groupBox).not.toBeNull();
    expect(boxA).not.toBeNull();
    expect(boxB).not.toBeNull();
    if (groupBox === null || boxA === null || boxB === null) return;
    expect(boxA.x).toBeGreaterThanOrEqual(groupBox.x - 1);
    expect(boxB.x + boxB.width).toBeLessThanOrEqual(groupBox.x + groupBox.width + 1);
    expect(boxB.x).toBeGreaterThan(boxA.x + boxA.width - 1);
    expect(pageErrors).toEqual([]);
  });

  test('PPTX 하이퍼링크 런은 링크 표시(data-hyperlink·밑줄)로 그린다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX_LINKS);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');
    const links = page.getByTestId('slide-item-3').locator('[data-testid="pptx-run"][data-hyperlink="true"]');
    await expect(links).toHaveCount(3);
    await expect(links.nth(0)).toHaveText('HD2Lab GitHub');
    await expect(links.nth(0)).toHaveClass(/slide__run--link/);
    await expect(links.nth(0)).toHaveAttribute('title', '하이퍼링크 (rId2)');
    await expect(links.nth(1)).toHaveText('OOXML 사양');
    await expect(links.nth(2)).toHaveText('hyperdimensionaldesignlab@gmail.com');
  });

  test('DOCX 문단의 런 서식(굵게·기울임·밑줄·색·크기)과 하이퍼링크를 문서 미리보기에 표시한다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(DOCX);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'docx');

    // 문단 0 — Heading1: 16pt(반포인트 32)·#2E74B5
    const headingRuns = page.getByTestId('docx-paragraph-0').getByTestId('docx-run');
    await expect(headingRuns).toHaveCount(1);
    await expect(headingRuns.first()).toHaveText('Document Engine Preservation Fixture');
    await expect(headingRuns.first()).toHaveAttribute('data-color', '#2E74B5');
    await expect(headingRuns.first()).toHaveAttribute('data-font-size', '16');
    expect(await headingRuns.first().evaluate((el) => getComputedStyle(el).color)).toBe('rgb(46, 116, 181)');

    // 문단 1 — 굵게 / 기울임+색 / 밑줄+하이퍼링크 / REPLACE_ME_DOCX 런
    const paragraph = page.getByTestId('docx-paragraph-1');
    const runs = paragraph.getByTestId('docx-run');
    await expect(runs).toHaveCount(7);
    await expect(runs.nth(0)).toHaveText('This paragraph mixes ');
    await expect(runs.nth(0)).toHaveAttribute('data-bold', 'true');
    await expect(runs.nth(0)).toHaveAttribute('data-font-size', '11');
    await expect(runs.nth(1)).toHaveText('runs with different formats');
    await expect(runs.nth(1)).toHaveAttribute('data-italic', 'true');
    await expect(runs.nth(1)).toHaveAttribute('data-color', '#C00000');
    const link = runs.nth(3);
    await expect(link).toHaveText('external link');
    await expect(link).toHaveAttribute('data-hyperlink', 'true');
    await expect(link).toHaveAttribute('data-underline', 'true');
    await expect(link).toHaveAttribute('data-color', '#0563C1');
    await expect(link).toHaveClass(/docx-run--link/);
    await expect(runs.nth(5)).toHaveText('REPLACE_ME_DOCX');
    await expect(runs.nth(5)).toHaveAttribute('data-bold', 'true');
    await expect(runs.nth(5)).toHaveAttribute('data-underline', 'true');
    expect(await runs.nth(0).evaluate((el) => getComputedStyle(el).fontWeight)).toBe('700');
    expect(await runs.nth(1).evaluate((el) => getComputedStyle(el).fontStyle)).toBe('italic');
    expect(await runs.nth(1).evaluate((el) => getComputedStyle(el).color)).toBe('rgb(192, 0, 0)');
    expect(pageErrors).toEqual([]);
  });
});

test.describe('R1.2 H-2 — xlsx.sheet.rename 참조 재작성(rewritten) 피드백', () => {
  test('시트 이름을 바꾸면 재작성 건수가 상태 메시지에 나오고 저장·재개방에서 이름과 참조가 유지된다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(XLSX_ADVANCED);
    await expect(page.getByTestId('status-notice')).toContainText('advanced-workbook.xlsx', { timeout: 20_000 });
    await expect(page.getByTestId('document-outline')).toContainText('표');

    // 시트 '표' 선택 → 이름 변경
    await page.getByTestId('outline-item-1').click();
    await expect(page.getByTestId('status-bar')).toContainText('시트 2/3');
    await page.getByTestId('tree-rename-sheet').click();
    await expect(page.getByTestId('tree-rename-input')).toHaveValue('표');
    await page.getByTestId('tree-rename-input').fill('표 2');
    await page.getByTestId('tree-rename-apply').click();

    // 엔진의 rewritten 보고(차트 3 + 하이퍼링크 1 = 4건)가 그대로 상태 메시지에 나온다.
    const notice = page.getByTestId('status-notice');
    await expect(notice).toHaveText('시트 "표" → "표 2" · 참조 4건 재작성 (차트 3, 하이퍼링크 1)');
    await expect(notice).toHaveAttribute('data-kind', 'ok');
    await expect(page.getByTestId('document-outline')).toContainText('표 2');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // 저장 → 다운로드 바이트에서 참조 재작성을 직접 확인한다(차트 c:f · 하이퍼링크 location).
    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('advanced-workbook.xlsx');
    expect(zipText(saved.bytes, 'xl/charts/chart1.xml')).toContain("<c:f>'표 2'!$B$1</c:f>");
    expect(zipText(saved.bytes, 'xl/worksheets/sheet1.xml')).toContain('location="\'표 2\'!A1"');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 재개방 — 새 이름과 재작성된 참조가 유지된다.
    await openBuffer(page, 'renamed.xlsx', XLSX_MIME, saved.bytes);
    const outline = page.getByTestId('document-outline');
    await expect(outline).toContainText('표 2');
    await expect(outline.locator('.outline__item', { hasText: /^표$/ })).toHaveCount(0);
    await expect(page.getByTestId('sheet-tab-1')).toContainText('표 2');
    expect(pageErrors).toEqual([]);
  });
});

/** styles.xml의 cellXfs count 속성과 xf 원문 목록. */
function cellXfsOf(stylesXml: string): { count: number; xfs: string[] } {
  const openTag = /<cellXfs\b[^>]*>/.exec(stylesXml)?.[0] ?? '';
  const block = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)?.[1] ?? '';
  return {
    count: Number(/\bcount="(\d+)"/.exec(openTag)?.[1] ?? NaN),
    xfs: [...block.matchAll(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g)].map((match) => match[0]),
  };
}

/**
 * DEMO에서 시트2의 `s="5"` 참조를 떼어 xf 5를 미참조로 만든 문서.
 * M-1(xf 0 항상 유지) 이후에도 `removed`·`kept`가 0이 아닌 문서를 UI로 검증하기 위한 변형이다.
 */
function demoWithUnreferencedXf(): Uint8Array {
  const files = unzipSync(new Uint8Array(readFileSync(XLSX_DEMO)));
  const part = 'xl/worksheets/sheet2.xml';
  const before = strFromU8(files[part]!);
  const next = before.replace(/<c\b[^>]*>/g, (tag) => tag.replace(/\s+s="5"/g, ''));
  if (next === before) throw new Error('sheet2.xml에서 s="5" 참조를 찾지 못했다');
  files[part] = strToU8(next);
  return zipSync(files);
}

test.describe('R1.2 H-3 — xlsx.styles.compact 스타일 정리', () => {
  test('demo-workbook.xlsx는 xf 0 유지(M-1)로 removed 0·kept 11 No-op을 표시하고 저장본이 바이트 그대로다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(XLSX_DEMO);
    await expect(page.getByTestId('status-notice')).toContainText('demo-workbook.xlsx', { timeout: 20_000 });
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 진입점: 탐색기 시트 동작의 "스타일 정리" 버튼 — s 없는 셀 56개의 암묵 기본 서식 xf 0은 유지된다.
    await page.getByTestId('tree-compact-styles').click();
    const notice = page.getByTestId('status-notice');
    await expect(notice).toHaveText('스타일 정리 — 미사용 스타일 없음 (cellXfs 11개 유지)');
    // No-op — 문서가 바뀌지 않았으므로 dirty가 되지 않는다.
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 저장(내보내기) 파트는 원본과 바이트 그대로(No-op)이고 styles.xml cellXfs는 11개(xf 0 포함) 그대로다.
    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('demo-workbook.xlsx');
    const originalParts = readZipEntries(new Uint8Array(readFileSync(XLSX_DEMO)));
    const savedParts = readZipEntries(saved.bytes);
    const fileEntries = (map: Map<string, Uint8Array>): string[] =>
      [...map.keys()].filter((name) => !name.endsWith('/')).sort();
    expect(fileEntries(savedParts)).toEqual(fileEntries(originalParts));
    for (const name of fileEntries(originalParts)) {
      expect(Buffer.compare(Buffer.from(savedParts.get(name)!), Buffer.from(originalParts.get(name)!)), name).toBe(0);
    }
    const { count, xfs } = cellXfsOf(zipText(saved.bytes, 'xl/styles.xml'));
    expect(count).toBe(11);
    expect(xfs).toHaveLength(11);
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 재클릭도 같은 No-op 메시지.
    await page.getByTestId('tree-compact-styles').click();
    await expect(notice).toHaveText('스타일 정리 — 미사용 스타일 없음 (cellXfs 11개 유지)');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    expect(pageErrors).toEqual([]);
  });

  test('미참조 xf가 있는 문서: removed·kept 표시·Undo/Redo·저장·재개방 라운드트립이 맞는다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));
    await page.goto('/');
    const originalXf0 = cellXfsOf(zipText(new Uint8Array(readFileSync(XLSX_DEMO)), 'xl/styles.xml')).xfs[0];
    await openBuffer(page, 'unreferenced-xf.xlsx', XLSX_MIME, demoWithUnreferencedXf());
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 진입점: 탐색기 시트 동작의 "스타일 정리" 버튼 — xf 0은 유지, 미참조 xf 5만 제거(11 → 10, kept 10).
    await page.getByTestId('tree-compact-styles').click();
    const notice = page.getByTestId('status-notice');
    await expect(notice).toHaveText(
      '스타일 정리 — cellXfs 11 → 10 (미사용 1개 제거 · 10개 유지 · 셀 17개 재매핑 · 파트 4개 갱신)',
    );
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // Undo — 엔진 히스토리로 한 단계 되돌리고 저장본과 같은 내용이 된다.
    await page.getByTestId('btn-undo').click();
    await expect(notice).toContainText('실행 취소 — 스타일 정리');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // Redo — 다시 정리 상태.
    await page.getByTestId('btn-redo').click();
    await expect(notice).toContainText('다시 실행 — 스타일 정리');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // 저장 → 다운로드 styles.xml의 cellXfs count=10, xf 10개이고 첫 xf(기본 서식 xf 0)는 원문 그대로다.
    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('unreferenced-xf.xlsx');
    const stylesXml = zipText(saved.bytes, 'xl/styles.xml');
    expect(stylesXml).toMatch(/<cellXfs\b[^>]*\bcount="10"/);
    const { xfs } = cellXfsOf(stylesXml);
    expect(xfs).toHaveLength(10);
    expect(xfs[0]).toBe(originalXf0);
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 재개방 — 정리된 파일은 그대로 열리고, 다시 정리하면 No-op(멱등)이다.
    await openBuffer(page, 'compacted.xlsx', XLSX_MIME, saved.bytes);
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    await page.getByTestId('tree-compact-styles').click();
    await expect(notice).toHaveText('스타일 정리 — 미사용 스타일 없음 (cellXfs 10개 유지)');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    expect(pageErrors).toEqual([]);
  });
});
