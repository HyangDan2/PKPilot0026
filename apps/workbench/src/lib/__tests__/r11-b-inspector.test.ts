/**
 * R1.1 Q12 (D4) — 선택이 없을 때 검사기("선택 없음") 회귀 테스트.
 *
 * 이전에는 PPTX/DOCX에서 선택 노드가 없으면 `{format, kind:'slide'}` 가짜 대상을
 * describeTarget에 넘겼고, DOCX는 `partName: ''`을 '이미지 · 파트(빈 값) · 편집 지원하지 않음'으로
 * 표시했다(D4). 이제 선택이 없으면 형식과 무관하게 "선택 없음"만 보여 준다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';
import { cellAddress, workbookSummary } from '@pkpilot0026/xlsx';

import {
  describeTarget,
  emptyInspectorModel,
  inspectorModelForSelection,
  xlsxCellModel,
} from '../inspect';
import type { InspectContext, InspectTarget } from '../inspect';
import { openOfficeDocument } from '../office';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const DOCX = fixture('docx/complex-report.docx');
const PPTX = fixture('pptx/complex-deck.pptx');

function baseContext(doc: InspectContext['doc'], fileName: string): InspectContext {
  const workbook = createDemoWorkbook();
  return {
    workbook,
    summary: workbookSummary(workbook),
    sheet: workbook.sheets[0],
    pkg: null,
    doc,
    fileName,
  };
}

describe('Q12 — 미선택 Inspector는 형식별 가상 대상을 만들지 않는다', () => {
  it('DOCX: 선택이 없으면 "선택 없음"만 보여 준다(이미지·빈 파트 아님)', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const context = baseContext(doc, 'complex-report.docx');

    const model = inspectorModelForSelection({
      context,
      sheet: context.sheet,
      selection: { row: 0, column: 0 },
      cell: undefined,
    });
    expect(model.empty).toBe(true);
    expect(model.title).toBe('선택 없음');
    expect(model.kindLabel).toBe('');
    expect(model.rows).toEqual([]);
    expect(model.tags).toEqual([]);
    expect(model.title).not.toContain('이미지');
  });

  it('DOCX: 이전 기본값({format:"docx", kind:"slide"} 캐스팅)도 빈 파트를 이미지로 그리지 않는다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const context = baseContext(doc, 'complex-report.docx');

    const bogus = { format: 'docx', kind: 'slide', index: 0 } as unknown as InspectTarget;
    const model = describeTarget(bogus, context);
    expect(model.empty).toBe(true);
    expect(model.title).toBe('선택 없음');
    expect(model.kindLabel).not.toBe('이미지');
  });

  it('PPTX: 선택이 없으면 "선택 없음"이고 가짜 런(NaN)을 만들지 않는다', async () => {
    const doc = await openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
    const context = baseContext(doc, 'complex-deck.pptx');

    const model = inspectorModelForSelection({
      context,
      sheet: undefined,
      selection: { row: 0, column: 0 },
      cell: undefined,
    });
    expect(model.empty).toBe(true);
    expect(model.title).toBe('선택 없음');
    expect(JSON.stringify(model)).not.toContain('NaN');
  });

  it('PPTX: 슬라이드를 고르면 실제 대상 모델로 바뀐다', async () => {
    const doc = await openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
    const context = baseContext(doc, 'complex-deck.pptx');
    const model = inspectorModelForSelection({
      target: { format: 'pptx', kind: 'slide', index: 0 },
      context,
      sheet: undefined,
      selection: { row: 0, column: 0 },
      cell: undefined,
    });
    expect(model.empty).toBeUndefined();
    expect(model.kindLabel).toBe('슬라이드');
    expect(model.rows.some((row) => row.testId === 'inspector-slide-number' && row.value === '1')).toBe(true);
  });

  it('DOCX: 실제 파트·문단을 고르면 그 대상 정보를 보여 준다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const context = baseContext(doc, 'complex-report.docx');
    const bodyPart = doc.groups()[0]?.partName ?? '';
    expect(bodyPart).not.toBe('');

    const part = inspectorModelForSelection({
      target: { format: 'docx', kind: 'part', partName: bodyPart },
      context,
      sheet: undefined,
      selection: { row: 0, column: 0 },
      cell: undefined,
    });
    expect(part.empty).toBeUndefined();
    expect(part.kindLabel).toBe('구역');
    expect(part.rows[0]?.value).toBe(bodyPart);

    const paragraph = inspectorModelForSelection({
      target: { format: 'docx', kind: 'paragraph', partName: bodyPart, paragraph: 0 },
      context,
      sheet: undefined,
      selection: { row: 0, column: 0 },
      cell: undefined,
    });
    expect(paragraph.kindLabel).toBe('문단');
  });

  it('XLSX: 시트가 있으면 선택 셀을, 시트 자체가 없으면 "선택 없음"을 보여 준다', () => {
    const workbook = createDemoWorkbook();
    const sheet = workbook.sheets[0];
    expect(sheet).toBeDefined();
    const cell = sheet?.rows[1]?.[5];

    const model = xlsxCellModel(sheet, { row: 1, column: 5 }, cell);
    expect(model.empty).toBeUndefined();
    expect(model.title).toBe('선택 셀');
    expect(model.subtitle).toBe(cellAddress(1, 5));

    const empty = xlsxCellModel(undefined, { row: 0, column: 0 }, undefined);
    expect(empty.empty).toBe(true);
    expect(empty.title).toBe('선택 없음');
  });

  it('emptyInspectorModel은 형식별 Capability를 유지한다(엔진 카드용)', () => {
    for (const format of ['xlsx', 'pptx', 'docx'] as const) {
      const model = emptyInspectorModel(format);
      expect(model.empty).toBe(true);
      expect(model.capabilities.length).toBeGreaterThan(0);
    }
  });
});
