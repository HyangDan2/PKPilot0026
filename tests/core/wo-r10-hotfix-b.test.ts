/**
 * WO-R10-HOTFIX-B (PO-PKP0026-WO-R10-HOTFIX-B-REV00) — F1·F2·F4 회귀 검증.
 *
 * 코드·테스트로 증명하는 것:
 *  1. **F1** 런 키가 실제 객체(구역·파트·도형·표 셀·문단·런)를 유일하게 가리키고, 같은 슬라이드의
 *     두 도형/표 셀을 각각 편집해 저장→재개방해도 서로의 텍스트(와 미편집 텍스트)가 그대로다.
 *  2. **F1(DOCX)** 문단·표 셀 편집의 왕복과, 한 셀에 문단이 둘 이상일 때의 셀 순번 환산.
 *  3. **F4** 슬라이드 화면 인덱스(0부터)와 엔진 주소(1부터)가 한 곳에서만 변환되고, 빈/한 장
 *     슬라이드 경계에서도 어긋나지 않는다.
 *  4. **F2** 데스크톱 창 닫기 권한이 최소 권한으로 부여되고, 닫기 실패가 사람이 읽을 수 있는
 *     재시도 가능한 문장으로 드러난다.
 *
 * 실기 Windows/macOS GUI 실행은 이 환경(헤드리스 Linux)에서 불가능하다 — NOT RUN으로 남긴다.
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { createPptx } from '@pkpilot0026/pptx/create';

import { officeRunKey, openOfficeDocument } from '../../apps/workbench/src/lib/office';
import { classifySaveOutcome, shouldClearDirty } from '../../apps/workbench/src/lib/document-guard';
import { createDesktopFileAccess } from '../../apps/workbench/src/lib/platform/file-access';
import type { DesktopBridge } from '../../apps/workbench/src/lib/platform/file-access';
import { closeFailureMessage } from '../../apps/workbench/src/lib/platform/close-guard';
import { refForTarget, slidePositionOf, toolsFor } from '../../apps/workbench/src/lib/object-tools';
import { officeOutline } from '../../apps/workbench/src/lib/outline';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const PPTX = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/pptx/complex-deck.pptx')));
const DOCX = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/docx/complex-report.docx')));

type Request = Record<string, unknown>;

async function openPptx(bytes: Uint8Array = PPTX) {
  return openOfficeDocument(bytes, 'complex-deck.pptx', 'pptx');
}
async function openDocx(bytes: Uint8Array = DOCX) {
  return openOfficeDocument(bytes, 'complex-report.docx', 'docx');
}
const requestOf = (spec: { request: unknown }): Request => spec.request as Request;

describe('F1 — 런 키가 실제 객체를 가리킨다', () => {
  it('같은 구역·파트·문단·런이라도 도형이 다르면 다른 키다', () => {
    const a = officeRunKey(0, 'ppt/slides/slide1.xml', '2', null, 0, 0);
    const b = officeRunKey(0, 'ppt/slides/slide1.xml', '3', null, 0, 0);
    expect(a).not.toBe(b);
  });

  it('같은 도형·문단·런이라도 표 셀이 다르면 다른 키다', () => {
    const first = officeRunKey(1, 'ppt/slides/slide2.xml', '3', { table: 0, row: 0, col: 0 }, 0, 0);
    const second = officeRunKey(1, 'ppt/slides/slide2.xml', '3', { table: 0, row: 0, col: 1 }, 0, 0);
    const plain = officeRunKey(1, 'ppt/slides/slide2.xml', '3', null, 0, 0);
    expect(new Set([first, second, plain]).size).toBe(3);
  });

  it('구역이 다르면 같은 파트·위치라도 다른 키다', () => {
    expect(officeRunKey(0, 'word/document.xml', null, null, 0, 0)).not.toBe(
      officeRunKey(1, 'word/document.xml', null, null, 0, 0),
    );
  });

  it('complex-deck.pptx의 모든 런 키가 문서 안에서 유일하다', async () => {
    const doc = await openPptx();
    const keys = doc.groups().flatMap((group) => doc.runs(group.index).map((run) => run.key));
    expect(keys.length).toBeGreaterThan(20);
    expect(new Set(keys).size).toBe(keys.length);
  });

  it('complex-report.docx의 모든 런 키가 문서 안에서 유일하다', async () => {
    const doc = await openDocx();
    const keys = doc.groups().flatMap((group) => doc.runs(group.index).map((run) => run.key));
    expect(keys.length).toBeGreaterThan(20);
    expect(new Set(keys).size).toBe(keys.length);
  });
});

describe('F1 — PPTX 다중 도형 편집 왕복(complex-deck.pptx)', () => {
  it('슬라이드 1의 두 도형이 같은 문단 0·런 0이어도 서로를 덮어쓰지 않는다', async () => {
    const doc = await openPptx();
    const runs = doc.runs(0);
    expect(runs.length).toBe(2);
    const [title, subtitle] = runs;
    // 두 런은 위치 번호가 완전히 같다 — 이전 키 형식이 충돌하던 바로 그 지점이다.
    expect(title?.paragraphIndex).toBe(0);
    expect(subtitle?.paragraphIndex).toBe(0);
    expect(title?.runIndex).toBe(0);
    expect(subtitle?.runIndex).toBe(0);
    expect(title?.key).not.toBe(subtitle?.key);
    expect(title?.shapeId).not.toBe(subtitle?.shapeId);

    expect((await doc.setText(subtitle!, '부제 — 두 번째 도형')).ok).toBe(true);
    expect((await doc.setText(title!, '표지 — 첫 번째 도형')).ok).toBe(true);

    const reopened = await openPptx(await doc.export());
    const after = reopened.runs(0).map((run) => run.text);
    expect(after).toEqual(['표지 — 첫 번째 도형', '부제 — 두 번째 도형']);

    // 손대지 않은 슬라이드(5)의 텍스트는 그대로다.
    const untouched = reopened.runs(4).map((run) => run.text);
    expect(untouched).toContain('Untouched shape with its own style');
    expect(untouched).toContain('Media & Theme');
  });

  it('같은 슬라이드의 표 셀 두 곳을 각각 편집하고 저장→재개방해도 셀끼리 섞이지 않는다', async () => {
    const doc = await openPptx();
    const tableRuns = doc.runs(1).filter((run) => run.cell !== null);
    expect(tableRuns.length).toBe(15); // 5행 × 3열
    const corner = tableRuns[0]!;
    const centre = tableRuns[4]!;
    expect(corner.cell).toEqual({ table: 0, row: 0, col: 0 });
    expect(corner.text).toBe('Part group');
    expect(centre.cell).toEqual({ table: 0, row: 1, col: 1 });
    expect(centre.text).toBe('5');
    expect(corner.key).not.toBe(centre.key);

    expect((await doc.setText(centre, '다섯')).ok).toBe(true);
    expect((await doc.setText(corner, '구성 요소')).ok).toBe(true);
    // 같은 값('5')을 가진 다른 셀은 그대로다 — 셀 주소가 키에 들어갔기 때문이다.
    expect(tableRuns.find((run) => run.text === '5' && run.cell?.row === 3)).toBeDefined();

    const reopened = await openPptx(await doc.export());
    const cells = reopened.runs(1).filter((run) => run.cell !== null);
    const at = (row: number, col: number): string | undefined =>
      cells.find((run) => run.cell?.row === row && run.cell?.col === col)?.text;
    expect(at(0, 0)).toBe('구성 요소');
    expect(at(1, 1)).toBe('다섯');
    expect(at(3, 1)).toBe('5');
    expect(at(1, 2)).toBe('byte-identical unless targeted');
  });
});

describe('F1 — DOCX 문단·표 셀 편집 왕복(complex-report.docx)', () => {
  it('문단 런과 표 셀 런을 각각 편집하고 재개방해도 다른 텍스트가 보존된다', async () => {
    const doc = await openDocx();
    const runs = doc.runs(0);
    const targetRun = runs.find((run) => run.text === 'REPLACE_ME_DOCX');
    const cellRun = runs.find((run) => run.cell !== null && run.text === 'CELL_TARGET');
    expect(targetRun).toBeDefined();
    expect(cellRun).toBeDefined();
    expect(targetRun!.key).not.toBe(cellRun!.key);

    expect((await doc.setText(targetRun!, '교체된 대상')).ok).toBe(true);
    expect((await doc.setText(cellRun!, '셀 대상 교체')).ok).toBe(true);

    const reopened = await openDocx(await doc.export());
    const after = reopened.runs(0);
    const texts = after.map((run) => run.text);
    expect(texts).toContain('교체된 대상');
    expect(texts).toContain('셀 대상 교체');
    expect(texts).not.toContain('REPLACE_ME_DOCX');
    expect(texts).not.toContain('CELL_TARGET');
    // 미편집 이웃: 같은 문단의 다른 런, 같은 표의 다른 셀, 손대지 않은 문단.
    expect(texts).toContain(' target run.');
    expect(texts).toContain('only targeted run changes');
    expect(texts).toContain('edit target');
    expect(texts.some((text) => text.startsWith('Independent paragraph'))).toBe(true);
  });

  it('한 셀에 문단이 둘 이상이면 셀 안의 런 순번으로 정확히 지정한다', async () => {
    // 합성 픽스처: complex-report.docx의 표 셀 하나에 문단을 하나 더 넣는다.
    // 엔진의 표 셀 주소는 "셀 안의 런 순번"이라, 문단별 runIndex(0)를 그대로 보내면 두 번째
    // 문단이 첫 문단을 가리키거나 STALE_REVISION으로 거절된다 — 어댑터가 순번을 환산해야 한다.
    const archive = unzipSync(DOCX);
    const original = strFromU8(archive['word/document.xml']!);
    const target = '<w:tc><w:p><w:r><w:t xml:space="preserve">edit target</w:t></w:r></w:p></w:tc>';
    expect(original).toContain(target);
    const twoParagraphs =
      '<w:tc><w:p><w:r><w:t xml:space="preserve">edit target</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t xml:space="preserve">SECOND_LINE</w:t></w:r></w:p></w:tc>';
    archive['word/document.xml'] = strToU8(original.replace(target, twoParagraphs));

    const doc = await openDocx(zipSync(archive));
    const cellRuns = doc.runs(0).filter((run) => run.cell?.row === 4 && run.cell?.col === 2);
    expect(cellRuns.map((run) => run.text)).toEqual(['edit target', 'SECOND_LINE']);
    // 같은 셀 안에서 두 문단은 paragraphIndex가 다르지만 runIndex는 둘 다 0이다.
    expect(cellRuns[0]?.runIndex).toBe(0);
    expect(cellRuns[1]?.runIndex).toBe(0);

    const first = requestOf(doc.textRequest(cellRuns[0]!, '첫 문단'));
    const second = requestOf(doc.textRequest(cellRuns[1]!, '둘째 문단'));
    expect(first['runIndex']).toBe(0);
    expect(second['runIndex']).toBe(1);

    expect((await doc.setText(cellRuns[1]!, '둘째 문단')).ok).toBe(true);
    expect((await doc.setText(cellRuns[0]!, '첫 문단')).ok).toBe(true);

    const reopened = await openDocx(await doc.export());
    const after = reopened.runs(0).filter((run) => run.cell?.row === 4 && run.cell?.col === 2);
    expect(after.map((run) => run.text)).toEqual(['첫 문단', '둘째 문단']);
  });
});

describe('F4 — 슬라이드 인덱스(0부터)와 엔진 주소(1부터)', () => {
  it('구역 index는 배열 주소, position은 화면·엔진 번호다', async () => {
    const doc = await openPptx();
    const groups = doc.groups();
    expect(groups.map((group) => group.index)).toEqual([0, 1, 2, 3, 4]);
    expect(groups.map((group) => group.position)).toEqual([1, 2, 3, 4, 5]);
    expect(groups.map((group) => group.label)).toEqual([
      '슬라이드 1',
      '슬라이드 2',
      '슬라이드 3',
      '슬라이드 4',
      '슬라이드 5',
    ]);

    const slides = doc.slides();
    expect(slides[0]?.partName).toBe('ppt/slides/slide1.xml');
    expect(slides[4]?.partName).toBe('ppt/slides/slide5.xml');
    // 화면 인덱스 0 = 첫 슬라이드(예전에는 runs(0)이 TARGET_NOT_FOUND였다).
    expect(doc.runs(0).map((run) => run.text)).toContain('Office Standalone');
    expect(doc.runs(4).map((run) => run.text)).toContain('Media & Theme');
    expect(doc.shapes(4).some((shape) => shape.elementKind === 'picture')).toBe(true);
  });

  it('텍스트 요청은 엔진 주소(1부터)로 나가고, 찾기 결과의 구역도 같은 규칙을 쓴다', async () => {
    const doc = await openPptx();
    expect(requestOf(doc.textRequest(doc.runs(0)[0]!, 'x'))['slideIndex']).toBe(1);
    expect(requestOf(doc.textRequest(doc.runs(2)[0]!, 'x'))['slideIndex']).toBe(3);
    expect(requestOf(doc.textRequest(doc.runs(4)[0]!, 'x'))['slideIndex']).toBe(5);

    const found = doc.findText('Untouched shape');
    expect(found).toHaveLength(1);
    expect(found[0]?.groupIndex).toBe(4);
    expect(requestOf(doc.textRequest(found[0]!, 'y'))['slideIndex']).toBe(5);
  });

  it('일반 모드 문서 목록·객체 도구도 같은 슬라이드를 가리킨다', async () => {
    const doc = await openPptx();
    const outline = officeOutline(doc, 2);
    expect(outline.map((item) => item.active)).toEqual([false, false, true, false, false]);
    expect(outline[2]?.label).toBe('슬라이드 3');

    // 도구의 대상은 엔진 주소(3)로, 참조 조회는 엔진 로케이터(3)로 간다.
    const target = { format: 'pptx', kind: 'slide', index: 2 } as const;
    expect(slidePositionOf(doc, 2)).toBe(3);
    const deleteTool = toolsFor(doc, target).find((tool) => tool.id === 'slide-delete');
    expect(deleteTool?.build({}, null, null)).toEqual({ slideIndex: 3 });
    const ref = refForTarget(doc, target);
    expect(ref).toBe('pkref1:pptx:slide:ppt/slides/slide3.xml?slideIndex=3');
  });

  it('한 장짜리·빈 슬라이드에서도 경계를 넘지 않는다', async () => {
    const single = await openPptx(await createPptx({ title: '한 장', slides: [{}] }));
    expect(single.groups()).toHaveLength(1);
    expect(single.groups()[0]?.index).toBe(0);
    expect(single.groups()[0]?.position).toBe(1);
    expect(single.runs(0)).toEqual([]);
    expect(single.slides()[0]?.position).toBe(1);

    const two = await openPptx(await createPptx({ title: '두 장', slides: [{ title: '첫 장' }, {}] }));
    expect(two.groups()).toHaveLength(2);
    expect(two.groups()[1]?.position).toBe(2);
    // 두 번째(빈) 슬라이드를 열어도 첫 슬라이드를 다시 가리키지 않는다.
    expect(two.runs(1)).toEqual([]);
    expect(two.runs(0).map((run) => run.text)).toContain('첫 장');
  });

  it('DOCX 구역도 index 0부터, position 1부터다', async () => {
    const doc = await openDocx();
    const groups = doc.groups();
    expect(groups.map((group) => group.index)).toEqual([0, 1, 2, 3, 4]);
    expect(groups.map((group) => group.position)).toEqual([1, 2, 3, 4, 5]);
    expect(groups[0]?.partName).toBe('word/document.xml');
    expect(doc.runs(1).map((run) => run.text)).toContain('PKPilot0026 · WO-0000A');
  });
});

describe('F2 — 창 닫기 권한·실패 보고', () => {
  it('메인 창에 닫기/파괴 권한만 최소로 추가되었다', () => {
    const capability = JSON.parse(
      readFileSync(resolve(repoRoot, 'apps/desktop/src-tauri/capabilities/default.json'), 'utf8'),
    ) as { windows: string[]; permissions: unknown[] };
    expect(capability.windows).toEqual(['main']);
    expect(capability.permissions).toContain('core:window:allow-close');
    expect(capability.permissions).toContain('core:window:allow-destroy');
    // 넓은 기본 세트를 통째로 열지 않는다(최소 권한).
    expect(capability.permissions).not.toContain('core:window:default');
    expect(capability.permissions).not.toContain('core:window:allow-set-size');
    expect(capability.permissions).not.toContain('core:window:allow-start-dragging');
    // 기존 대화상자·FS 권한은 그대로다.
    expect(capability.permissions).toContain('dialog:allow-open');
    expect(capability.permissions).toContain('dialog:allow-save');
    expect(capability.permissions).toContain('fs:allow-read-file');
    expect(capability.permissions).toContain('fs:allow-write-file');
  });

  it('닫기 실패 문장은 원인과 재시도 가능성을 함께 남긴다', () => {
    const message = closeFailureMessage(new Error('window.close not allowed'));
    expect(message).toContain('창을 닫지 못했습니다');
    expect(message).toContain('window.close not allowed');
    expect(message).toContain('다시 닫기를 시도');
    expect(closeFailureMessage('boom')).toContain('boom');
  });

  it('데스크톱 저장의 취소·쓰기 실패는 Dirty를 풀지 않아 재시도할 수 있다', async () => {
    // 실기 대화상자는 이 환경에 없다 — 어댑터 경계(대화상자 취소/null, writeFile 예외)를
    // 주입해 **앱이 보는 판정**이 어떻게 나오는지만 확인한다. 실기 실행은 NOT RUN이다.
    const bridge = (mode: 'cancel' | 'throw'): DesktopBridge => ({
      openDialog: async () => null,
      saveDialog: async () => (mode === 'cancel' ? null : '/tmp/a.pptx'),
      readFile: async () => new Uint8Array(),
      writeFile: async () => {
        throw new Error('EACCES');
      },
      basename: (path: string) => path.split('/').pop() ?? path,
      onDropPaths: () => () => undefined,
    });
    const request = { fileName: 'a.pptx', bytes: new Uint8Array([1, 2, 3]), mediaType: 'application/pptx' };

    const canceledOutcome = await createDesktopFileAccess(bridge('cancel')).save(request);
    const canceled = classifySaveOutcome(canceledOutcome);
    expect(canceled.ok).toBe(false);
    if (!canceled.ok) expect(canceled.reason).toBe('canceled');
    expect(shouldClearDirty('ok', canceled)).toBe(false);

    const failedOutcome = await createDesktopFileAccess(bridge('throw')).save(request);
    const failed = classifySaveOutcome(failedOutcome);
    expect(failed.ok).toBe(false);
    if (!failed.ok) {
      expect(failed.reason).toBe('failed');
      expect(failed.message).toContain('EACCES');
    }
    expect(shouldClearDirty('ok', failed)).toBe(false);
  });
});
