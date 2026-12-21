/**
 * R1.1 M-1 / B1 — PPTX 캔버스 직접 편집 순수 계산·엔진 연동 테스트.
 *
 * 드래그 이동/리사이즈/회전 계산, 도형 조작 요청(복제·z-order·삭제), 인라인 텍스트 커밋
 * (`pptx.text.edit` / `pptx.paragraph.insert` / `pptx.paragraph.merge`)을 실제 103함수
 * 엔진(`PptxDocument`)에 걸어 결과를 확인한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { applyOfficeEdit } from '../office-edit';
import { openOfficeDocument } from '../office';
import type { OfficeDocument } from '../office';
import {
  DEFAULT_DUPLICATE_OFFSET_INCH,
  EMU_PER_INCH,
  MIN_SHAPE_INCH,
  deleteOp,
  duplicateOp,
  fromEmu,
  geometryOp,
  moveGeometry,
  normalizeRotation,
  paragraphsOf,
  pointerAngleDeg,
  resizeGeometry,
  rotationFromDrag,
  textCommitOps,
  toEmu,
  zOrderOp,
} from '../pptx-edit';
import type { PptxGeometry } from '../pptx-edit';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const PPTX = fixture('pptx/complex-deck.pptx');

const start: PptxGeometry = { x: 1, y: 1, width: 2, height: 1, rotation: 0 };

async function openDeck(): Promise<OfficeDocument> {
  return openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
}

async function runOp(doc: OfficeDocument, op: { functionId: string; request: unknown; label: string; targetRef?: string; mergeKey?: string }) {
  return applyOfficeEdit(doc, null, op.functionId, op.request, {
    label: op.label,
    ...(op.targetRef === undefined ? {} : { targetRef: op.targetRef }),
    ...(op.mergeKey === undefined ? {} : { mergeKey: op.mergeKey, coalesce: true }),
  });
}

async function undoDepth(doc: OfficeDocument): Promise<number> {
  const state = await doc.execute('pptx.history.state', {});
  if (!state.ok) throw new Error('history.state failed');
  return (state.value as { undoDepth: number }).undoDepth;
}

describe('pptx-edit — 좌표·회전 계산', () => {
  it('EMU 변환과 회전 정규화(−180..180)', () => {
    expect(toEmu(1)).toBe(EMU_PER_INCH);
    expect(fromEmu(EMU_PER_INCH)).toBe(1);
    expect(normalizeRotation(0)).toBe(0);
    expect(normalizeRotation(370)).toBe(10);
    expect(normalizeRotation(-190)).toBe(170);
    expect(normalizeRotation(540)).toBe(180);
  });

  it('8방향 리사이즈 — 반대쪽 변을 고정하고 최소 크기 아래로 줄지 않는다', () => {
    // 남동쪽(se): 왼쪽·위 고정, 너비·높이 증가
    expect(resizeGeometry(start, 'se', 0.5, 0.25)).toEqual({ x: 1, y: 1, width: 2.5, height: 1.25, rotation: 0 });
    // 북서쪽(nw): 오른쪽·아래 고정
    expect(resizeGeometry(start, 'nw', -0.5, -0.25)).toEqual({ x: 0.5, y: 0.75, width: 2.5, height: 1.25, rotation: 0 });
    // 서쪽(w): 오른쪽 고정, 최소 크기
    const clamped = resizeGeometry(start, 'w', 5, 0);
    expect(clamped.width).toBe(MIN_SHAPE_INCH);
    expect(clamped.x + clamped.width).toBeCloseTo(3);
    // 북쪽(n): 아래 고정, 높이 최소
    const north = resizeGeometry(start, 'n', 0, 9);
    expect(north.height).toBe(MIN_SHAPE_INCH);
    expect(north.y + north.height).toBeCloseTo(2);
    // 동쪽(e)·남쪽(s)
    expect(resizeGeometry(start, 'e', 1, 0)).toEqual({ x: 1, y: 1, width: 3, height: 1, rotation: 0 });
    expect(resizeGeometry(start, 's', 0, 1)).toEqual({ x: 1, y: 1, width: 2, height: 2, rotation: 0 });
  });

  it('이동은 슬라이드 안으로 묶는다', () => {
    const slide = { widthIn: 10, heightIn: 5 };
    expect(moveGeometry(start, 1, 0.5, slide)).toEqual({ x: 2, y: 1.5, width: 2, height: 1, rotation: 0 });
    expect(moveGeometry(start, -100, -100, slide)).toMatchObject({ x: 0, y: 0 });
    expect(moveGeometry({ ...start, width: 4 }, 100, 100, slide)).toMatchObject({ x: 6, y: 4 });
  });

  it('회전 드래그 — 시작 각도 차이를 회전에 더한다', () => {
    // 상단(위쪽)에서 오른쪽으로 90도 돌리면 +90도
    const startAngle = pointerAngleDeg(0, 0, 0, -10); // -90
    const endAngle = pointerAngleDeg(0, 0, 10, 0); // 0
    expect(rotationFromDrag(10, startAngle, endAngle)).toBe(100);
    expect(rotationFromDrag(170, startAngle, endAngle)).toBe(-100);
  });

  it('도형 조작 요청 — setGeometry/duplicate/setZOrder/delete', () => {
    expect(geometryOp(1, '2', { x: 0.5, y: 1, width: 2, height: 0.75, rotation: 375 }, '이동')).toEqual({
      functionId: 'pptx.shape.setGeometry',
      request: { slideIndex: 1, shapeId: '2', x: 457200, y: 914400, cx: 1828800, cy: 685800, rotation: 15 },
      label: '이동',
      targetRef: 'pptx:1:2',
    });
    expect(duplicateOp(1, '2')).toEqual({
      functionId: 'pptx.shape.duplicate',
      request: { slideIndex: 1, shapeId: '2', dx: toEmu(DEFAULT_DUPLICATE_OFFSET_INCH), dy: toEmu(DEFAULT_DUPLICATE_OFFSET_INCH) },
      label: '도형 복제',
      targetRef: 'pptx:1:2',
    });
    expect(zOrderOp(1, '2', 'front')).toMatchObject({
      functionId: 'pptx.shape.setZOrder',
      request: { slideIndex: 1, shapeId: '2', order: 'front' },
    });
    expect(deleteOp(1, '2')).toEqual({
      functionId: 'pptx.shape.delete',
      request: { slideIndex: 1, shapeId: '2' },
      label: '도형 삭제',
      targetRef: 'pptx:1:2',
    });
  });
});

describe('textCommitOps — 문단 평문을 계약 함수 열로', () => {
  const target = { slideIndex: 1, shapeId: '2', paragraphCount: 2 };

  it('같은 문단 수 — 바뀐 문단만 pptx.text.edit(문단별 mergeKey)', () => {
    expect(textCommitOps(target, '가\n나', '가\n다라')).toEqual([
      {
        functionId: 'pptx.text.edit',
        request: { slideIndex: 1, shapeId: '2', paragraphIndex: 1, start: 0, end: 1, text: '다라', expectedText: '나' },
        label: '텍스트 편집',
        targetRef: 'pptx:1:2:p:1',
        mergeKey: 'pptx:text:1:2:1',
      },
    ]);
    expect(textCommitOps(target, '가\n나', '가\n나')).toEqual([]);
  });

  it('문단이 늘면 기존 편집 뒤 pptx.paragraph.insert로 추가한다', () => {
    const ops = textCommitOps(target, '가\n나', '가\n나\n셋');
    expect(ops.map((op) => op.functionId)).toEqual(['pptx.paragraph.insert']);
    expect(ops[0]?.request).toEqual({
      slideIndex: 1,
      shapeId: '2',
      paragraphIndex: 2,
      text: '셋',
      templateParagraphIndex: 1,
    });
  });

  it('문단이 줄면 초과 문단을 비우고 합친 뒤 남은 문단을 고친다', () => {
    const ops = textCommitOps({ ...target, paragraphCount: 3 }, '가\n나\n셋', '시작');
    expect(ops.map((op) => op.functionId)).toEqual([
      'pptx.text.edit',
      'pptx.text.edit',
      'pptx.paragraph.merge',
      'pptx.paragraph.merge',
      'pptx.text.edit',
    ]);
    expect(ops[0]?.request).toMatchObject({ paragraphIndex: 1, start: 0, end: 1, text: '', expectedText: '나' });
    expect(ops[1]?.request).toMatchObject({ paragraphIndex: 2, start: 0, end: 1, text: '', expectedText: '셋' });
    expect(ops[2]?.request).toEqual({ slideIndex: 1, shapeId: '2', paragraphIndex: 0 });
    expect(ops[3]?.request).toEqual({ slideIndex: 1, shapeId: '2', paragraphIndex: 0 });
    expect(ops[4]?.request).toMatchObject({ paragraphIndex: 0, start: 0, end: 1, text: '시작', expectedText: '가' });
  });

  it('본문이 없는 도형(paragraphCount 0)은 pptx.shape.setText로 첫 본문을 만든다', () => {
    const ops = textCommitOps({ slideIndex: 1, shapeId: '5', paragraphCount: 0 }, '', '새 텍스트');
    expect(ops).toEqual([
      {
        functionId: 'pptx.shape.setText',
        request: { slideIndex: 1, shapeId: '5', paragraphs: ['새 텍스트'] },
        label: '텍스트 입력',
        targetRef: 'pptx:1:5',
      },
    ]);
    expect(paragraphsOf('가\n나', 3)).toEqual(['가', '나', '']);
  });
});

describe('PPTX 엔진 연동 — 103함수 커널 경유', () => {
  it('드래그 커밋 1회 = setGeometry 1번 = Undo 1단계, undo하면 원래 기하로 돌아간다', async () => {
    const doc = await openDeck();
    const before = doc.shapes(0).find((shape) => shape.shapeId === '2');
    expect(before?.geometry).not.toBeNull();
    const original = before?.geometry;
    if (original === null || original === undefined) throw new Error('shape 2 geometry missing');

    const moved = geometryOp(1, '2', {
      x: fromEmu(original.x) + 0.5,
      y: fromEmu(original.y) + 0.25,
      width: fromEmu(original.width),
      height: fromEmu(original.height),
      rotation: 30,
    });
    const result = await runOp(doc, moved);
    expect(result.ok).toBe(true);
    expect(await undoDepth(doc)).toBe(1);

    const after = doc.shapes(0).find((shape) => shape.shapeId === '2')?.geometry;
    expect(after?.x).toBe(original.x + Math.round(0.5 * EMU_PER_INCH));
    expect(after?.y).toBe(original.y + Math.round(0.25 * EMU_PER_INCH));
    expect(after?.rotation).toBe(30);

    const undone = await doc.execute('pptx.history.undo', {});
    expect(undone.ok).toBe(true);
    const restored = doc.shapes(0).find((shape) => shape.shapeId === '2')?.geometry;
    expect(restored?.x).toBe(original.x);
    expect(restored?.rotation).toBe(original.rotation);
  });

  it('복제 → 새 도형 생성, z-order 이동, 삭제까지 커널 경유로 반영된다', async () => {
    const doc = await openDeck();
    const shapeCount = doc.shapes(0).length;

    const dup = await runOp(doc, duplicateOp(1, '2'));
    expect(dup.ok).toBe(true);
    const newId = dup.ok ? (dup.value as { shapeId: string }).shapeId : '';
    expect(newId).not.toBe('');
    expect(doc.shapes(0)).toHaveLength(shapeCount + 1);
    expect(doc.shapes(0).some((shape) => shape.shapeId === newId)).toBe(true);

    const z = await runOp(doc, zOrderOp(1, newId, 'back'));
    expect(z.ok).toBe(true);

    const del = await runOp(doc, deleteOp(1, newId));
    expect(del.ok).toBe(true);
    expect(doc.shapes(0)).toHaveLength(shapeCount);
    expect(doc.shapes(0).some((shape) => shape.shapeId === newId)).toBe(false);
  });

  it('인라인 텍스트 커밋 — 문단 늘리기(insert)·줄이기(merge) 모두 엔진에 반영된다', async () => {
    const doc = await openDeck();
    const item = { slideIndex: 1, shapeId: '2', paragraphCount: 1 };
    const oldText = 'Office Standalone';

    const grow = textCommitOps(item, oldText, '새 제목\n둘째 문단');
    expect(grow.map((op) => op.functionId)).toEqual(['pptx.text.edit', 'pptx.paragraph.insert']);
    for (const op of grow) {
      const result = await runOp(doc, op);
      expect(result.ok).toBe(true);
    }
    const shape = doc.shapes(0).find((candidate) => candidate.shapeId === '2');
    expect(shape?.text).toBe('새 제목\n둘째 문단');
    expect(shape?.paragraphCount).toBe(2);

    const shrink = textCommitOps({ ...item, paragraphCount: 2 }, '새 제목\n둘째 문단', '합쳐진 제목');
    expect(shrink.map((op) => op.functionId)).toEqual([
      'pptx.text.edit',
      'pptx.paragraph.merge',
      'pptx.text.edit',
    ]);
    for (const op of shrink) {
      const result = await runOp(doc, op);
      expect(result.ok).toBe(true);
    }
    const merged = doc.shapes(0).find((candidate) => candidate.shapeId === '2');
    expect(merged?.text).toBe('합쳐진 제목');
    expect(merged?.paragraphCount).toBe(1);
  });
});
