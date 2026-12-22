/**
 * R1.2 B-2 — 미리보기 모델(현 103함수 범위) 회귀.
 *
 * 엔진이 노출하는 범위에서 런 경계·문단 스타일(`w:pStyle`)·표 셀 문단·표 내용이
 * 화면 모델에 보존되는지 실제 픽스처로 확인한다. 런 서식(굵게·글꼴·색)은
 * 계약 v1.2.0 렌더 inspect 표면 전까지 엔진이 노출하지 않는다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { openOfficeDocument } from '../office';
import { buildDocxPreview, buildSlidePreview } from '../preview';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

describe('R1.2 B-2 — DOCX 미리보기 모델', () => {
  it('본문 문단 스타일·런 경계·표 내용을 보존한다', async () => {
    const doc = await openOfficeDocument(fixture('docx/complex-report.docx'), 'complex-report.docx', 'docx');
    const preview = buildDocxPreview(doc, 0);
    const paragraphs = preview.blocks.filter(
      (block): block is Extract<(typeof preview.blocks)[number], { kind: 'paragraph' }> => block.kind === 'paragraph',
    );

    // Heading1 / Callout 같은 w:pStyle 이 화면 모델에 남는다.
    expect(paragraphs[0]?.style).toBe('Heading1');
    expect(paragraphs[3]?.style).toBe('Callout');
    expect(paragraphs[2]?.style).toBeNull();

    // 다중 런 문단 — 엔진 런 경계를 그대로 보존하고 합치면 문단 텍스트와 같다.
    const mixed = paragraphs[1];
    expect(mixed?.runs.length).toBeGreaterThan(1);
    expect(mixed?.runs.join('')).toBe(mixed?.text);
    expect(mixed?.runs.some((run) => run.includes('runs with different formats'))).toBe(true);

    // 표 셀 내용(표는 문단 뒤 블록으로 나온다).
    const tableBlock = preview.blocks.find(
      (block): block is Extract<(typeof preview.blocks)[number], { kind: 'table' }> => block.kind === 'table',
    );
    expect(tableBlock?.table.rows).toBe(5);
    expect(tableBlock?.table.cols).toBe(3);
    expect(tableBlock?.table.cells[0]?.[0]).toBe('Part');
    expect(tableBlock?.table.cells[4]?.[2]).toBe('edit target');
  });
});

describe('R1.2 B-2 — PPTX 미리보기 모델', () => {
  it('문단별 런 경계와 표 셀 그리드를 보존한다', async () => {
    const doc = await openOfficeDocument(fixture('pptx/complex-deck.pptx'), 'complex-deck.pptx', 'pptx');
    // 슬라이드 3(0-based 2) — 도형 3은 한 문단이 5런, 도형 4는 3런이다.
    const slide = buildSlidePreview(doc, 2);
    const multi = slide.items.find((item) => item.shapeId === '3');
    expect(multi?.paragraphs?.[0]?.runs).toHaveLength(5);
    expect(multi?.paragraphs?.[0]?.runs.join('')).toBe(multi?.text);
    const target = slide.items.find((item) => item.shapeId === '4');
    expect(target?.paragraphs?.[0]?.runs).toEqual(['Target run: ', 'REPLACE_ME_RUN', ' (paragraph 1, run 1)']);

    // 슬라이드 2(0-based 1) — 5×3 표의 셀 텍스트.
    const tableSlide = buildSlidePreview(doc, 1);
    const table = tableSlide.items.find((item) => item.kind === 'table');
    expect(table?.table?.rows).toBe(5);
    expect(table?.table?.cols).toBe(3);
    expect(table?.table?.cells[0]).toEqual(['Part group', 'Count', 'Preservation rule']);
    expect(table?.table?.cells[4]?.[2]).toBe('opaque, round-tripped');
  });
});
