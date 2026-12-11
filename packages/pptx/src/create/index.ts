/**
 * PPTX **생성** 경로 — `pptxgenjs@4.0.1` (MIT).
 *
 * 이 모듈은 `@pkpilot0026/pptx` 본 엔트리에서 **분리**되어 있다:
 *  - 생성 라이브러리는 브라우저 번들에서 123.5KB(gzip)를 차지하고, jszip·`https` 스텁을
 *    끌고 온다. 편집만 하는 Workbench 경로에 실을 이유가 없다.
 *  - 가져온 문서의 편집에는 **절대 쓰지 않는다**. 생성 라이브러리는 자기 모델 밖의 객체를
 *    표현할 수 없어 차트·표·이미지·노트가 사라지고, 스키마 결함까지 새로 심는다
 *    (WO-0000A A001/A007 실측: pptxgenjs 산출물 Open XML SDK invalid 3 errors).
 *
 * 사용: 새 문서를 만들고, 이후 편집은 `PptxDocument.open(bytes)`로 이어간다.
 */

import PptxGenJS from 'pptxgenjs';

import { PackageError } from '@pkpilot0026/opc';
import { validateSchema } from '@pkpilot0026/core';

import { PPTX_CREATE_INPUT_SCHEMA } from '../schemas.js';

export interface CreateSlideSpec {
  title?: string;
  bullets?: string[];
  /** 표 데이터. 첫 행은 헤더로 렌더된다(셀 문자열 그대로). */
  table?: string[][];
  /** 발표자 노트 본문. 생성 후에는 읽기 전용으로 보존된다. */
  notes?: string;
}

export interface CreatePptxSpec {
  title?: string;
  author?: string;
  slides?: CreateSlideSpec[];
}

const DEFAULT_SLIDES: CreateSlideSpec[] = [
  { title: '제목 슬라이드', bullets: [] },
  { title: '내용', bullets: ['첫 번째 항목', '두 번째 항목'] },
];

/**
 * 새 PPTX를 만든다. 반환값은 OPC 바이트이며, 이후 모든 편집은 `PptxDocument`가 맡는다.
 * 이 함수는 **입력 문서를 받지 않는다** — 기존 문서 재구성 경로를 만들지 않기 위해서다.
 */
export async function createPptx(spec: CreatePptxSpec = {}): Promise<Uint8Array> {
  // 생성도 계약 함수다 — 라이브러리를 부르기 전에 입력 스키마로 검증한다(A504).
  const validation = validateSchema(spec, PPTX_CREATE_INPUT_SCHEMA);
  if (!validation.ok) {
    throw new PackageError('INVALID_REQUEST', `생성 요청이 스키마를 위반했다: ${validation.violations.map((entry) => `${entry.path} ${entry.message}`).join('; ')}`, {
      details: { violations: validation.violations },
    });
  }
  const deck = new PptxGenJS();
  deck.title = spec.title ?? 'Office Standalone';
  deck.author = spec.author ?? 'HD2Lab';
  const slides = spec.slides && spec.slides.length > 0 ? spec.slides : DEFAULT_SLIDES;

  for (const [index, slideSpec] of slides.entries()) {
    const slide = deck.addSlide();
    if (index === 0 && slideSpec.title) {
      slide.addText(slideSpec.title, {
        x: 0.6,
        y: 2.2,
        w: 8.8,
        h: 1.2,
        fontSize: 34,
        bold: true,
        align: 'center',
      });
      continue;
    }
    if (slideSpec.title) {
      slide.addText(slideSpec.title, { x: 0.6, y: 0.4, w: 8.8, h: 0.8, fontSize: 24, bold: true });
    }
    if (slideSpec.bullets && slideSpec.bullets.length > 0) {
      slide.addText(
        slideSpec.bullets.map((bullet) => ({ text: bullet, options: { bullet: true } })),
        { x: 0.8, y: 1.4, w: 8.4, h: 4 },
      );
    }
    if (slideSpec.table && slideSpec.table.length > 0) {
      const rows = slideSpec.table.map((row, rowIndex) =>
        row.map((cell) => ({
          text: cell,
          options: rowIndex === 0 ? { bold: true, fill: { color: 'E8EDF5' } } : {},
        })),
      );
      slide.addTable(rows, {
        x: 0.6,
        y: 1.4,
        w: 8.8,
        fontSize: 12,
        border: { type: 'solid', color: 'C7CFDB', pt: 1 },
      });
    }
    if (slideSpec.notes) slide.addNotes(slideSpec.notes);
  }

  const output = await deck.write({ outputType: 'uint8array' });
  if (!(output instanceof Uint8Array)) {
    throw new PackageError('INTERNAL', `pptxgenjs가 예상 밖의 출력을 냈다: ${typeof output}`);
  }
  return output;
}
