/**
 * PPTX 함수 카탈로그 — 계약 레지스트리 항목과 입력 스키마.
 *
 * 함수 id 규칙: `<format>.<object>.<verb>`. 여기 없는 id는 실행되지 않는다.
 * 카탈로그는 빌드 타임 메타데이터이고, 실행 바인딩은 `PptxDocument`가 갖는다.
 *
 * WO-0002A에서 슬라이드·도형·표·노트·그림 제어 함수를 추가했다(A204~A207).
 */

import type { FunctionRegistryEntry, JsonSchema } from '@pkpilot0026/contracts';

export const PPTX_TEXT_SET_SCHEMA_ID = 'pptx.text.set/input@1';
export const PPTX_TEXT_SET_BATCH_SCHEMA_ID = 'pptx.text.setBatch/input@1';
export const PPTX_TEXT_FIND_SCHEMA_ID = 'pptx.text.find/input@1';
export const PPTX_TEXT_REPLACE_SCHEMA_ID = 'pptx.text.replace/input@1';
export const PPTX_SLIDE_INSPECT_SCHEMA_ID = 'pptx.slide.inspect/input@1';
export const PPTX_SLIDE_ADD_SCHEMA_ID = 'pptx.slide.add/input@1';
export const PPTX_SLIDE_DUPLICATE_SCHEMA_ID = 'pptx.slide.duplicate/input@1';
export const PPTX_SLIDE_DELETE_SCHEMA_ID = 'pptx.slide.delete/input@1';
export const PPTX_SLIDE_MOVE_SCHEMA_ID = 'pptx.slide.move/input@1';
export const PPTX_SHAPE_ADD_TEXTBOX_SCHEMA_ID = 'pptx.shape.addTextBox/input@1';
export const PPTX_SHAPE_DELETE_SCHEMA_ID = 'pptx.shape.delete/input@1';
export const PPTX_SHAPE_SET_GEOMETRY_SCHEMA_ID = 'pptx.shape.setGeometry/input@1';
export const PPTX_SHAPE_SET_TEXT_SCHEMA_ID = 'pptx.shape.setText/input@1';
export const PPTX_TABLE_SET_CELL_TEXT_SCHEMA_ID = 'pptx.table.setCellText/input@1';
export const PPTX_TABLE_INSERT_ROW_SCHEMA_ID = 'pptx.table.insertRow/input@1';
export const PPTX_TABLE_DELETE_ROW_SCHEMA_ID = 'pptx.table.deleteRow/input@1';
export const PPTX_NOTES_SET_TEXT_SCHEMA_ID = 'pptx.notes.setText/input@1';
export const PPTX_NOTES_INSPECT_SCHEMA_ID = 'pptx.notes.inspect/input@1';
export const PPTX_IMAGE_SET_ALT_TEXT_SCHEMA_ID = 'pptx.image.setAltText/input@1';
export const PPTX_IMAGE_REPLACE_SCHEMA_ID = 'pptx.image.replace/input@1';
export const PPTX_IMAGE_INSERT_SCHEMA_ID = 'pptx.image.insert/input@1';
export const PPTX_LAYOUT_INSPECT_SCHEMA_ID = 'pptx.layout.inspect/input@1';
export const PPTX_CHART_INSPECT_SCHEMA_ID = 'pptx.chart.inspect/input@1';
export const PPTX_CHART_SET_SERIES_SCHEMA_ID = 'pptx.chart.setSeries/input@1';
export const PPTX_CHART_SET_TITLE_SCHEMA_ID = 'pptx.chart.setTitle/input@1';
export const PPTX_CROSS_RUN_REPLACE_SCHEMA_ID = 'pptx.text.replaceCrossRun/input@1';
export const PPTX_TEMPLATE_INSPECT_SCHEMA_ID = 'pptx.template.inspect/input@1';
export const PPTX_TEMPLATE_FILL_SCHEMA_ID = 'pptx.template.fill/input@1';
export const PPTX_BATCH_EXECUTE_SCHEMA_ID = 'pptx.batch.execute/input@1';
export const PPTX_TRANSACTION_APPLY_SCHEMA_ID = 'pptx.transaction.apply/input@1';
export const PPTX_TRANSACTION_ID_SCHEMA_ID = 'pptx.transaction.commit/input@1';
export const PPTX_TRANSACTION_STATUS_SCHEMA_ID = 'pptx.transaction.status/input@1';
export const PPTX_EMPTY_SCHEMA_ID = 'pptx.history.state/input@1';
export const PPTX_REF_CHECK_SCHEMA_ID = 'pptx.ref.check/input@1';
export const PPTX_CAPABILITY_INVENTORY_SCHEMA_ID = 'pptx.capability.inventory/input@1';
export const PPTX_TEXT_EDIT_SCHEMA_ID = 'pptx.text.edit/input@1';
export const PPTX_PARAGRAPH_INSERT_SCHEMA_ID = 'pptx.paragraph.insert/input@1';
export const PPTX_PARAGRAPH_SPLIT_SCHEMA_ID = 'pptx.paragraph.split/input@1';
export const PPTX_PARAGRAPH_MERGE_SCHEMA_ID = 'pptx.paragraph.merge/input@1';
export const PPTX_SHAPE_SET_ZORDER_SCHEMA_ID = 'pptx.shape.setZOrder/input@1';
export const PPTX_SHAPE_DUPLICATE_SCHEMA_ID = 'pptx.shape.duplicate/input@1';
export const PPTX_RENDER_INSPECT_SCHEMA_ID = 'pptx.render.inspect/input@1';
export const PPTX_SHAPE_ADD_SCHEMA_ID = 'pptx.shape.add/input@1';
export const PPTX_SHAPE_SET_FILL_SCHEMA_ID = 'pptx.shape.setFill/input@1';
export const PPTX_SHAPE_SET_LINE_SCHEMA_ID = 'pptx.shape.setLine/input@1';
export const PPTX_TEXT_FORMAT_SCHEMA_ID = 'pptx.text.format/input@1';

export const PPTX_TEXT_SET_OUTPUT_SCHEMA_ID = 'pptx.text.set/output@1';
export const PPTX_TEXT_SET_BATCH_OUTPUT_SCHEMA_ID = 'pptx.text.setBatch/output@1';
export const PPTX_TEXT_FIND_OUTPUT_SCHEMA_ID = 'pptx.text.find/output@1';
export const PPTX_TEXT_REPLACE_OUTPUT_SCHEMA_ID = 'pptx.text.replace/output@1';
export const PPTX_SLIDE_INSPECT_OUTPUT_SCHEMA_ID = 'pptx.slide.inspect/output@1';
export const PPTX_RENDER_INSPECT_OUTPUT_SCHEMA_ID = 'pptx.render.inspect/output@1';
export const PPTX_CREATE_SCHEMA_ID = 'pptx.presentation.create/input@1';
export const PPTX_CREATE_OUTPUT_SCHEMA_ID = 'pptx.presentation.create/output@1';

const SLIDE_INDEX: JsonSchema = {
  type: 'integer',
  minimum: 1,
  title: 'slideIndex',
  description: 'p:sldIdLst 기준 1부터 시작하는 위치',
};

const EMU: JsonSchema = { type: 'integer', minimum: 0, maximum: 2 ** 31 };

/** 대상 지정 — 위치(slideIndex+shapeId) 또는 안정 참조(ref) 중 하나. */
const SHAPE_TARGET_PROPERTIES: Record<string, JsonSchema> = {
  slideIndex: SLIDE_INDEX,
  shapeId: { type: 'string', description: 'p:cNvPr@id' },
  ref: { type: 'string', description: 'Stable Object Reference (pkref1:pptx:shape:…)' },
};

const PARAGRAPHS: JsonSchema = {
  type: 'array',
  minItems: 1,
  maxItems: 1000,
  items: { type: 'string', maxLength: 32767 },
};

/** 런 하나의 텍스트 설정 요청. */
export const SET_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSetTextRequest',
  additionalProperties: false,
  required: ['slideIndex', 'paragraphIndex', 'runIndex', 'text'],
  properties: {
    slideIndex: SLIDE_INDEX,
    shapeId: { type: 'string', description: '감싸는 도형의 p:cNvPr@id' },
    paragraphIndex: { type: 'integer', minimum: 0 },
    runIndex: { type: 'integer', minimum: 0 },
    text: { type: 'string', maxLength: 32767 },
    expectedText: {
      type: 'string',
      description: '낙관적 잠금. 현재 텍스트와 다르면 STALE_REVISION',
    },
  },
};

/** 여러 런을 한 번에(원자적) 설정. */
export const SET_TEXTS_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSetTextsRequest',
  additionalProperties: false,
  required: ['operations'],
  properties: {
    operations: { type: 'array', items: SET_TEXT_INPUT_SCHEMA, minItems: 1 },
    atomicity: { type: 'string', enum: ['all-or-nothing', 'best-effort'] },
  },
};

/** 텍스트 검색 — 읽기 전용. */
export const FIND_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxFindTextRequest',
  additionalProperties: false,
  required: ['text'],
  properties: {
    text: { type: 'string', minLength: 1, maxLength: 32767 },
    exact: { type: 'boolean', description: '런 전체 텍스트와 정확히 일치할 때만 찾는다' },
    caseSensitive: { type: 'boolean', description: '기본 true' },
    slideIndex: SLIDE_INDEX,
    shapeId: { type: 'string' },
    limit: { type: 'integer', minimum: 1, maximum: 5000 },
  },
};

/** 런 내부 텍스트 치환 — 여러 런에 걸친 매치는 서식 보존을 위해 건너뛴다. */
export const REPLACE_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxReplaceTextRequest',
  additionalProperties: false,
  required: ['find', 'replace'],
  properties: {
    find: { type: 'string', minLength: 1, maxLength: 32767 },
    replace: { type: 'string', maxLength: 32767 },
    caseSensitive: { type: 'boolean', description: '기본 true' },
    slideIndex: SLIDE_INDEX,
    shapeId: { type: 'string' },
    maxReplacements: { type: 'integer', minimum: 0 },
    crossRun: { type: 'string', enum: ['skip', 'fail'], description: '기본 skip' },
  },
};

/** 슬라이드·도형 조회 — 읽기 전용. */
export const SLIDE_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSlideInspectRequest',
  additionalProperties: false,
  properties: {
    slideIndex: SLIDE_INDEX,
  },
};

/** 슬라이드 추가. */
export const SLIDE_ADD_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSlideAddRequest',
  additionalProperties: false,
  properties: {
    position: { type: 'integer', minimum: 1, description: '1부터. 없으면 끝에 붙는다' },
    layoutPartName: { type: 'string', pattern: '^ppt/slideLayouts/[^/]+\\.xml$' },
    layoutIndex: { type: 'integer', minimum: 1 },
    title: { type: 'string', maxLength: 32767 },
    materializePlaceholders: { type: 'boolean' },
    includeUtilityPlaceholders: { type: 'boolean' },
  },
};

/** 슬라이드 복제. */
export const SLIDE_DUPLICATE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSlideDuplicateRequest',
  additionalProperties: false,
  required: ['slideIndex'],
  properties: {
    slideIndex: SLIDE_INDEX,
    position: { type: 'integer', minimum: 1, description: '없으면 원본 바로 뒤' },
  },
};

export const SLIDE_DELETE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSlideDeleteRequest',
  additionalProperties: false,
  required: ['slideIndex'],
  properties: { slideIndex: SLIDE_INDEX },
};

export const SLIDE_MOVE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSlideMoveRequest',
  additionalProperties: false,
  required: ['slideIndex', 'toIndex'],
  properties: { slideIndex: SLIDE_INDEX, toIndex: { type: 'integer', minimum: 1 } },
};

/** 텍스트 상자 추가. 좌표·크기는 EMU. */
export const SHAPE_ADD_TEXTBOX_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeAddTextBoxRequest',
  additionalProperties: false,
  required: ['slideIndex', 'x', 'y', 'cx', 'cy'],
  properties: {
    slideIndex: SLIDE_INDEX,
    x: { type: 'integer', description: 'a:off@x (EMU)' },
    y: { type: 'integer', description: 'a:off@y (EMU)' },
    cx: EMU,
    cy: EMU,
    rotation: { type: 'number', minimum: -360, maximum: 360, description: '도 단위' },
    text: { type: 'string', maxLength: 32767 },
    paragraphs: PARAGRAPHS,
    name: { type: 'string', maxLength: 255 },
  },
};

export const SHAPE_DELETE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeDeleteRequest',
  additionalProperties: false,
  properties: { ...SHAPE_TARGET_PROPERTIES },
};

export const SHAPE_SET_GEOMETRY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeSetGeometryRequest',
  additionalProperties: false,
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    x: { type: 'integer' },
    y: { type: 'integer' },
    cx: EMU,
    cy: EMU,
    rotation: { type: 'number', minimum: -360, maximum: 360 },
  },
};

export const SHAPE_SET_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeSetTextRequest',
  additionalProperties: false,
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    text: { type: 'string', maxLength: 32767 },
    paragraphs: PARAGRAPHS,
  },
};

const HEX_COLOR: JsonSchema = { type: 'string', pattern: '^#?[0-9A-Fa-f]{6}$' };

/** R1.3 — 기본 도형(사각형·둥근 사각형·타원 등) 추가. 좌표·크기는 EMU. */
export const SHAPE_ADD_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeAddRequest',
  additionalProperties: false,
  required: ['slideIndex', 'prst', 'x', 'y', 'cx', 'cy'],
  properties: {
    slideIndex: SLIDE_INDEX,
    prst: {
      type: 'string',
      enum: ['rect', 'roundRect', 'ellipse', 'triangle', 'diamond', 'pentagon', 'hexagon', 'rightArrow', 'line'],
      description: 'a:prstGeom@prst',
    },
    x: { type: 'integer', description: 'a:off@x (EMU)' },
    y: { type: 'integer', description: 'a:off@y (EMU)' },
    cx: EMU,
    cy: EMU,
    rotation: { type: 'number', minimum: -360, maximum: 360, description: '도 단위' },
    name: { type: 'string', maxLength: 255 },
    text: { type: 'string', maxLength: 32767 },
    paragraphs: PARAGRAPHS,
    fill: { type: 'string', pattern: '^(none|#?[0-9A-Fa-f]{6})$', description: 'solid 색(#RRGGBB) 또는 none' },
    line: {
      type: 'object',
      title: 'PptxLineOptions',
      additionalProperties: false,
      properties: {
        color: HEX_COLOR,
        widthPt: { type: 'number', minimum: 0, maximum: 1584 },
        none: { type: 'boolean' },
      },
    },
  },
};

/** R1.3 — 도형 채우기(단색·없음). */
export const SHAPE_SET_FILL_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeSetFillRequest',
  additionalProperties: false,
  required: ['fill'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    fill: {
      type: 'object',
      title: 'PptxFillSpec',
      additionalProperties: false,
      required: ['kind'],
      properties: {
        kind: { type: 'string', enum: ['solid', 'none'] },
        color: HEX_COLOR,
      },
    },
  },
};

/** R1.3 — 도형 선(색·두께·없음). */
export const SHAPE_SET_LINE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeSetLineRequest',
  additionalProperties: false,
  required: ['line'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    line: {
      type: 'object',
      title: 'PptxLineOptions',
      additionalProperties: false,
      properties: {
        color: HEX_COLOR,
        widthPt: { type: 'number', minimum: 0, maximum: 1584 },
        none: { type: 'boolean' },
      },
    },
  },
};

/** R1.3 — 도형 텍스트 서식(문단 정렬·런 글꼴/굵기/색). */
export const TEXT_FORMAT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTextFormatRequest',
  additionalProperties: false,
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    paragraphIndex: { type: 'integer', minimum: 0 },
    runIndex: { type: 'integer', minimum: 0 },
    align: { type: 'string', enum: ['left', 'center', 'right', 'justify'] },
    fontSizePt: { type: 'number', minimum: 1, maximum: 400 },
    bold: { type: 'boolean' },
    italic: { type: 'boolean' },
    underline: { type: 'boolean' },
    color: HEX_COLOR,
    fontFamily: { type: 'string', minLength: 1, maxLength: 128 },
  },
};

export const TABLE_SET_CELL_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTableSetCellTextRequest',
  additionalProperties: false,
  required: ['row', 'col', 'text'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    table: { type: 'integer', minimum: 0, description: '도형 안 표 순서(기본 0)' },
    row: { type: 'integer', minimum: 0 },
    col: { type: 'integer', minimum: 0 },
    text: { type: 'string', maxLength: 32767 },
  },
};

export const TABLE_INSERT_ROW_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTableInsertRowRequest',
  additionalProperties: false,
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    table: { type: 'integer', minimum: 0 },
    at: { type: 'integer', minimum: 0, description: '이 행 뒤에 넣는다. 없으면 마지막 행 뒤' },
    templateRow: { type: 'integer', minimum: 0, description: '구조를 복제할 행. 없으면 마지막 행' },
  },
};

export const TABLE_DELETE_ROW_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTableDeleteRowRequest',
  additionalProperties: false,
  required: ['row'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    table: { type: 'integer', minimum: 0 },
    row: { type: 'integer', minimum: 0 },
  },
};

export const NOTES_SET_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxNotesSetTextRequest',
  additionalProperties: false,
  required: ['slideIndex'],
  properties: {
    slideIndex: SLIDE_INDEX,
    text: { type: 'string', maxLength: 32767 },
    paragraphs: PARAGRAPHS,
  },
};

export const NOTES_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxNotesInspectRequest',
  additionalProperties: false,
  properties: { slideIndex: SLIDE_INDEX },
};

export const IMAGE_SET_ALT_TEXT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxImageSetAltTextRequest',
  additionalProperties: false,
  required: ['description'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    description: { type: 'string', maxLength: 4096 },
  },
};

export const IMAGE_REPLACE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxImageReplaceRequest',
  additionalProperties: false,
  required: ['dataBase64'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    dataBase64: { type: 'string', minLength: 1, maxLength: 48_000_000 },
  },
};

export const IMAGE_INSERT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxImageInsertRequest',
  additionalProperties: false,
  required: ['slideIndex', 'dataBase64'],
  properties: {
    slideIndex: { type: 'integer', minimum: 1 },
    dataBase64: { type: 'string', minLength: 1, maxLength: 48_000_000 },
    mimeType: { type: 'string', enum: ['image/png', 'image/jpeg'] },
    x: { type: 'integer', minimum: 0 },
    y: { type: 'integer', minimum: 0 },
    cx: { type: 'integer', minimum: 9525 },
    cy: { type: 'integer', minimum: 9525 },
    name: { type: 'string', minLength: 1, maxLength: 128 },
    description: { type: 'string', maxLength: 1024 },
  },
};

export const TEXT_SET_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSetTextValue',
  required: ['partName', 'before', 'after'],
  properties: {
    partName: { type: 'string' },
    before: { type: 'string' },
    after: { type: 'string' },
  },
};

export const TEXT_FIND_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxFindTextValue',
  required: ['matches', 'total'],
  properties: {
    matches: { type: 'array' },
    total: { type: 'integer' },
    truncated: { type: 'boolean' },
  },
};

export const TEXT_REPLACE_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxReplaceTextValue',
  required: ['replacements', 'skipped', 'partsChanged'],
  properties: {
    replacements: { type: 'array' },
    skipped: { type: 'array' },
    partsChanged: { type: 'array' },
  },
};

export const SLIDE_INSPECT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxSlideInspectValue',
  required: ['slides'],
  properties: {
    slides: { type: 'array' },
  },
};

const WHITESPACE = { type: 'string', maxLength: 8 } as const;

/** A301 — 레이아웃·마스터·테마 구조 조회. */
export const LAYOUT_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxLayoutInspectRequest',
  additionalProperties: false,
  properties: {
    slideIndex: SLIDE_INDEX,
    includePlaceholders: { type: 'boolean' },
  },
};

const CHART_TARGET_PROPERTIES: Record<string, JsonSchema> = {
  slideIndex: SLIDE_INDEX,
  shapeId: { type: 'string' },
  ref: { type: 'string' },
};

/** A302 — 차트 조회. */
export const CHART_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxChartInspectRequest',
  additionalProperties: false,
  properties: {
    slideIndex: SLIDE_INDEX,
    shapeId: { type: 'string' },
    ref: { type: 'string' },
  },
};

/** A302 — 시리즈 캐시 편집. */
export const CHART_SET_SERIES_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxChartSetSeriesRequest',
  additionalProperties: false,
  required: ['slideIndex', 'seriesIndex'],
  properties: {
    ...CHART_TARGET_PROPERTIES,
    seriesIndex: { type: 'integer', minimum: 0, maximum: 1000 },
    name: { type: 'string', maxLength: 255 },
    categories: { type: 'array', maxItems: 10000, items: { type: 'string', maxLength: 255 } },
    values: {
      type: 'array',
      maxItems: 10000,
      items: { oneOf: [{ type: 'number' }, { type: 'string', maxLength: 64 }] },
    },
    valueFormat: { type: 'string', maxLength: 64 },
  },
};

/** A302 — 차트 제목. */
export const CHART_SET_TITLE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxChartSetTitleRequest',
  additionalProperties: false,
  required: ['slideIndex', 'title'],
  properties: {
    ...CHART_TARGET_PROPERTIES,
    title: { type: 'string', maxLength: 512 },
  },
};

/** A304 — 문단 안 여러 런에 걸친 치환. */
export const CROSS_RUN_REPLACE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxCrossRunReplaceRequest',
  additionalProperties: false,
  required: ['find', 'replace'],
  properties: {
    find: { type: 'string', minLength: 1, maxLength: 32767 },
    replace: { type: 'string', maxLength: 32767 },
    slideIndex: SLIDE_INDEX,
    shapeId: { type: 'string' },
    caseSensitive: { type: 'boolean' },
    maxReplacements: { type: 'integer', minimum: 1, maximum: 100000 },
  },
};

export const TEMPLATE_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTemplateInspectRequest',
  additionalProperties: false,
  properties: {
    slideIndex: SLIDE_INDEX,
    open: WHITESPACE,
    close: WHITESPACE,
  },
};

/** A304 — `{{key}}` 템플릿 치환. */
export const TEMPLATE_FILL_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTemplateFillRequest',
  additionalProperties: false,
  required: ['values'],
  properties: {
    values: { type: 'object' },
    slideIndex: SLIDE_INDEX,
    open: WHITESPACE,
    close: WHITESPACE,
    missing: { type: 'string', enum: ['keep', 'empty', 'fail'] },
  },
};

const BATCH_OPERATION_SCHEMA: JsonSchema = {
  type: 'object',
  additionalProperties: false,
  required: ['operationId', 'functionId', 'request'],
  properties: {
    operationId: { type: 'string', minLength: 1, maxLength: 128 },
    functionId: { type: 'string', minLength: 3, maxLength: 128 },
    request: { type: 'object' },
    expectedRevision: { type: 'string' },
  },
};

/** A305 — 배치 실행. */
export const BATCH_EXECUTE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxBatchExecuteRequest',
  additionalProperties: false,
  required: ['operations'],
  properties: {
    batchId: { type: 'string', minLength: 1, maxLength: 128 },
    operations: { type: 'array', minItems: 1, maxItems: 1000, items: BATCH_OPERATION_SCHEMA },
    atomicity: { type: 'string', enum: ['all-or-nothing', 'best-effort'] },
    conflictScope: { type: 'string', enum: ['object', 'part'] },
  },
};

/** A306 — 트랜잭션. */
export const TRANSACTION_APPLY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTransactionApplyRequest',
  additionalProperties: false,
  required: ['transactionId', 'functionId', 'request'],
  properties: {
    transactionId: { type: 'string', minLength: 1, maxLength: 128 },
    operationId: { type: 'string', minLength: 1, maxLength: 128 },
    functionId: { type: 'string', minLength: 3, maxLength: 128 },
    request: { type: 'object' },
    expectedRevision: { type: 'string' },
  },
};

export const TRANSACTION_ID_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTransactionIdRequest',
  additionalProperties: false,
  required: ['transactionId'],
  properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
};

export const TRANSACTION_STATUS_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTransactionStatusRequest',
  additionalProperties: false,
  properties: { transactionId: { type: 'string', minLength: 1, maxLength: 128 } },
};

export const EMPTY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxEmptyRequest',
  additionalProperties: false,
  properties: {},
};

/** A307 — 참조 수명주기. */
export const REF_CHECK_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxRefCheckRequest',
  additionalProperties: false,
  required: ['ref'],
  properties: { ref: { type: 'string', minLength: 8, maxLength: 4096 } },
};

export const CAPABILITY_INVENTORY_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxCapabilityInventoryRequest',
  additionalProperties: false,
  properties: {},
};

/* ── R1.1 Contract v1.1.0 신규 6함수 ─────────────────────────────────── */

export const TEXT_EDIT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTextEditRequest',
  additionalProperties: false,
  required: ['paragraphIndex', 'start', 'end', 'text'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    paragraphIndex: { type: 'integer', minimum: 0, description: 'p:txBody의 a:p 순번(0부터)' },
    start: { type: 'integer', minimum: 0 },
    end: { type: 'integer', minimum: 0 },
    text: { type: 'string', maxLength: 32767 },
    expectedText: { type: 'string', description: '낙관적 잠금 — 현재 문단 평문과 다르면 STALE_REVISION' },
  },
};

export const PARAGRAPH_INSERT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxParagraphInsertRequest',
  additionalProperties: false,
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    paragraphIndex: { type: 'integer', minimum: 0, description: '이 위치 앞에 삽입. 없으면 끝' },
    text: { type: 'string', maxLength: 32767 },
    templateParagraphIndex: { type: 'integer', minimum: 0, description: '서식을 복제할 문단 순번' },
  },
};

export const PARAGRAPH_SPLIT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxParagraphSplitRequest',
  additionalProperties: false,
  required: ['paragraphIndex', 'offset'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    paragraphIndex: { type: 'integer', minimum: 0 },
    offset: { type: 'integer', minimum: 0 },
    expectedText: { type: 'string' },
  },
};

export const PARAGRAPH_MERGE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxParagraphMergeRequest',
  additionalProperties: false,
  required: ['paragraphIndex'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    paragraphIndex: { type: 'integer', minimum: 0, description: '이 문단에 paragraphIndex+1을 병합' },
  },
};

export const SHAPE_SET_ZORDER_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeSetZOrderRequest',
  additionalProperties: false,
  required: ['order'],
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    order: { type: 'string', enum: ['front', 'back', 'forward', 'backward'] },
  },
};

export const SHAPE_DUPLICATE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeDuplicateRequest',
  additionalProperties: false,
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    dx: { type: 'integer', minimum: -2147483648, maximum: 2147483648, description: 'EMU 오프셋(기본 0)' },
    dy: { type: 'integer', minimum: -2147483648, maximum: 2147483648, description: 'EMU 오프셋(기본 0)' },
  },
};

/** R1.2 Contract v1.2.0 — `pptx.render.inspect` 입력(읽기 전용). */
export const RENDER_INSPECT_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxRenderInspectRequest',
  additionalProperties: false,
  properties: {
    ...SHAPE_TARGET_PROPERTIES,
    include: {
      type: 'array',
      uniqueItems: true,
      items: {
        type: 'string',
        enum: ['theme', 'transform', 'fill', 'line', 'text', 'table', 'picture', 'placeholder'],
      },
    },
    limit: { type: 'integer', minimum: 1, maximum: 5000, description: '반환 shapes 최대 개수(초과 시 문서 순 절단 + truncated:true)' },
  },
};

export const RENDER_INSPECT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxRenderInspectValue',
  required: ['format', 'units', 'presentation', 'theme', 'slides', 'truncated'],
  properties: {
    format: { type: 'string', enum: ['pptx'] },
    units: { type: 'string', enum: ['emu'] },
    presentation: { type: 'object' },
    theme: { type: 'object' },
    slides: { type: 'array', items: { type: 'object' } },
    truncated: { type: 'boolean' },
  },
};

export const TEXT_EDIT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxTextEditValue',
  required: ['partName', 'slideIndex', 'shapeId', 'paragraphIndex', 'before', 'after'],
  properties: {
    partName: { type: 'string' },
    slideIndex: { type: 'integer', minimum: 1 },
    shapeId: { type: 'string' },
    paragraphIndex: { type: 'integer', minimum: 0 },
    before: { type: 'string' },
    after: { type: 'string' },
  },
};

export const PARAGRAPH_INSERT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxParagraphInsertValue',
  required: ['partName', 'slideIndex', 'shapeId', 'paragraphIndex', 'paragraphCount'],
  properties: {
    partName: { type: 'string' },
    slideIndex: { type: 'integer', minimum: 1 },
    shapeId: { type: 'string' },
    paragraphIndex: { type: 'integer', minimum: 0 },
    paragraphCount: { type: 'integer', minimum: 0 },
  },
};

export const PARAGRAPH_SPLIT_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxParagraphSplitValue',
  required: ['partName', 'slideIndex', 'shapeId', 'paragraphIndex', 'before', 'left', 'right'],
  properties: {
    partName: { type: 'string' },
    slideIndex: { type: 'integer', minimum: 1 },
    shapeId: { type: 'string' },
    paragraphIndex: { type: 'integer', minimum: 0 },
    before: { type: 'string' },
    left: { type: 'string' },
    right: { type: 'string' },
  },
};

export const PARAGRAPH_MERGE_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxParagraphMergeValue',
  required: ['partName', 'slideIndex', 'shapeId', 'paragraphIndex', 'beforeLeft', 'beforeRight', 'after'],
  properties: {
    partName: { type: 'string' },
    slideIndex: { type: 'integer', minimum: 1 },
    shapeId: { type: 'string' },
    paragraphIndex: { type: 'integer', minimum: 0 },
    beforeLeft: { type: 'string' },
    beforeRight: { type: 'string' },
    after: { type: 'string' },
  },
};

export const SHAPE_SET_ZORDER_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeSetZOrderValue',
  required: ['partName', 'slideIndex', 'shapeId', 'ref', 'order', 'zIndexBefore', 'zIndexAfter', 'siblingCount'],
  properties: {
    partName: { type: 'string' },
    slideIndex: { type: 'integer', minimum: 1 },
    shapeId: { type: 'string' },
    ref: { type: 'string' },
    order: { type: 'string', enum: ['front', 'back', 'forward', 'backward'] },
    zIndexBefore: { type: 'integer', minimum: 0 },
    zIndexAfter: { type: 'integer', minimum: 0 },
    siblingCount: { type: 'integer', minimum: 0 },
  },
};

export const SHAPE_DUPLICATE_OUTPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'PptxShapeDuplicateValue',
  required: ['partName', 'slideIndex', 'sourceShapeId', 'shapeId', 'ref', 'geometry'],
  properties: {
    partName: { type: 'string' },
    slideIndex: { type: 'integer', minimum: 1 },
    sourceShapeId: { type: 'string' },
    shapeId: { type: 'string' },
    ref: { type: 'string' },
    geometry: {
      oneOf: [
        { type: 'null' },
        {
          type: 'object',
          properties: {
            x: { type: 'number' },
            y: { type: 'number' },
            cx: { type: 'number' },
            cy: { type: 'number' },
            rotation: { type: 'number' },
            flipH: { type: 'boolean' },
            flipV: { type: 'boolean' },
          },
        },
      ],
    },
  },
};

const ERROR_CODES = [
  'INVALID_PACKAGE',
  'INVALID_REQUEST',
  'PART_NOT_FOUND',
  'TARGET_NOT_FOUND',
  'AMBIGUOUS_TARGET',
  'UNSUPPORTED_VALUE',
  'UNSUPPORTED_FEATURE',
  'BATCH_CONFLICT',
  'STALE_REVISION',
  'LIMIT_EXCEEDED',
  'INTERNAL',
] as const;

const NAMESPACE = 'pkpilot.core.pptx';

const EDIT_EVIDENCE = [
  'packages/pptx/test/structure.test.ts',
  'packages/pptx/test/object-control.test.ts',
];

const ADVANCED_EVIDENCE = ['packages/pptx/test/advanced.test.ts'];

const TRANSACTION_EVIDENCE = ['tests/core/transaction.test.ts', 'tests/core/gate-a3.test.ts'];

function output(schemaId: string): string {
  return schemaId.replace('/input@1', '/output@1');
}

function entry(
  functionId: string,
  ko: string,
  en: string,
  inputSchemaId: string,
  outputSchemaId: string,
  evidence: string[],
  options: { creates?: boolean; preservation?: 'byte-preserving' | 'part-preserving' | 'semantic' } = {},
): FunctionRegistryEntry {
  return {
    identity: { functionId, version: '1.0.0', namespace: NAMESPACE, displayName: { en, ko } },
    documentFormats: ['pptx'],
    inputSchemaId,
    outputSchemaId,
    errorCodes: [...ERROR_CODES],
    preservation: options.preservation ?? 'byte-preserving',
    creates: options.creates ?? false,
    evidence,
  };
}

export const PPTX_FUNCTIONS: FunctionRegistryEntry[] = [
  entry(
    'pptx.text.set',
    '런 텍스트 설정',
    'Set run text',
    PPTX_TEXT_SET_SCHEMA_ID,
    PPTX_TEXT_SET_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/preservation.test.ts', 'packages/pptx/test/export-reopen.test.ts'],
  ),
  entry(
    'pptx.text.setBatch',
    '여러 런 텍스트 설정',
    'Set text of several runs',
    PPTX_TEXT_SET_BATCH_SCHEMA_ID,
    PPTX_TEXT_SET_BATCH_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/preservation.test.ts'],
  ),
  entry(
    'pptx.text.find',
    '텍스트 검색',
    'Find text',
    PPTX_TEXT_FIND_SCHEMA_ID,
    PPTX_TEXT_FIND_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/text-replace.test.ts'],
  ),
  entry(
    'pptx.text.replace',
    '텍스트 치환',
    'Replace text',
    PPTX_TEXT_REPLACE_SCHEMA_ID,
    PPTX_TEXT_REPLACE_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/text-replace.test.ts'],
  ),
  entry(
    'pptx.slide.inspect',
    '슬라이드·도형 조회',
    'Inspect slides and shapes',
    PPTX_SLIDE_INSPECT_SCHEMA_ID,
    PPTX_SLIDE_INSPECT_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/inventory.test.ts'],
  ),
  entry(
    'pptx.slide.add',
    '슬라이드 추가',
    'Add slide',
    PPTX_SLIDE_ADD_SCHEMA_ID,
    PPTX_SLIDE_ADD_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.slide.duplicate',
    '슬라이드 복제',
    'Duplicate slide',
    PPTX_SLIDE_DUPLICATE_SCHEMA_ID,
    PPTX_SLIDE_DUPLICATE_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.slide.delete',
    '슬라이드 삭제',
    'Delete slide',
    PPTX_SLIDE_DELETE_SCHEMA_ID,
    PPTX_SLIDE_DELETE_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.slide.move',
    '슬라이드 순서 변경',
    'Move slide',
    PPTX_SLIDE_MOVE_SCHEMA_ID,
    PPTX_SLIDE_MOVE_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.shape.addTextBox',
    '텍스트 상자 추가',
    'Add text box',
    PPTX_SHAPE_ADD_TEXTBOX_SCHEMA_ID,
    PPTX_SHAPE_ADD_TEXTBOX_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
    { creates: false },
  ),
  entry(
    'pptx.shape.delete',
    '도형 삭제',
    'Delete shape',
    PPTX_SHAPE_DELETE_SCHEMA_ID,
    PPTX_SHAPE_DELETE_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.shape.setGeometry',
    '도형 위치·크기·회전',
    'Set shape geometry',
    PPTX_SHAPE_SET_GEOMETRY_SCHEMA_ID,
    PPTX_SHAPE_SET_GEOMETRY_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.shape.setText',
    '도형 텍스트 설정',
    'Set shape text',
    PPTX_SHAPE_SET_TEXT_SCHEMA_ID,
    PPTX_SHAPE_SET_TEXT_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.table.setCellText',
    '표 셀 텍스트 설정',
    'Set table cell text',
    PPTX_TABLE_SET_CELL_TEXT_SCHEMA_ID,
    PPTX_TABLE_SET_CELL_TEXT_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.table.insertRow',
    '표 행 추가',
    'Insert table row',
    PPTX_TABLE_INSERT_ROW_SCHEMA_ID,
    PPTX_TABLE_INSERT_ROW_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.table.deleteRow',
    '표 행 삭제',
    'Delete table row',
    PPTX_TABLE_DELETE_ROW_SCHEMA_ID,
    PPTX_TABLE_DELETE_ROW_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.notes.setText',
    '발표자 노트 설정',
    'Set speaker notes',
    PPTX_NOTES_SET_TEXT_SCHEMA_ID,
    PPTX_NOTES_SET_TEXT_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.notes.inspect',
    '발표자 노트 조회',
    'Inspect speaker notes',
    PPTX_NOTES_INSPECT_SCHEMA_ID,
    PPTX_NOTES_INSPECT_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.image.setAltText',
    '그림 대체 텍스트',
    'Set image alt text',
    PPTX_IMAGE_SET_ALT_TEXT_SCHEMA_ID,
    PPTX_IMAGE_SET_ALT_TEXT_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.image.replace',
    '그림 데이터 교체',
    'Replace image data',
    PPTX_IMAGE_REPLACE_SCHEMA_ID,
    PPTX_IMAGE_REPLACE_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.image.insert',
    '슬라이드 그림 삽입',
    'Insert slide image',
    PPTX_IMAGE_INSERT_SCHEMA_ID,
    PPTX_IMAGE_INSERT_SCHEMA_ID.replace('/input@1', '/output@1'),
    EDIT_EVIDENCE,
  ),
  entry(
    'pptx.layout.inspect',
    '레이아웃·마스터·테마 조회',
    'Inspect layouts, masters and themes',
    PPTX_LAYOUT_INSPECT_SCHEMA_ID,
    output(PPTX_LAYOUT_INSPECT_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'pptx.chart.inspect',
    '차트 조회',
    'Inspect charts',
    PPTX_CHART_INSPECT_SCHEMA_ID,
    output(PPTX_CHART_INSPECT_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'pptx.chart.setSeries',
    '차트 시리즈 설정',
    'Set chart series data',
    PPTX_CHART_SET_SERIES_SCHEMA_ID,
    output(PPTX_CHART_SET_SERIES_SCHEMA_ID),
    ADVANCED_EVIDENCE,
    { preservation: 'part-preserving' },
  ),
  entry(
    'pptx.chart.setTitle',
    '차트 제목 설정',
    'Set chart title',
    PPTX_CHART_SET_TITLE_SCHEMA_ID,
    output(PPTX_CHART_SET_TITLE_SCHEMA_ID),
    ADVANCED_EVIDENCE,
    { preservation: 'part-preserving' },
  ),
  entry(
    'pptx.text.replaceCrossRun',
    '런 경계 텍스트 치환',
    'Replace text across runs',
    PPTX_CROSS_RUN_REPLACE_SCHEMA_ID,
    output(PPTX_CROSS_RUN_REPLACE_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'pptx.template.inspect',
    '템플릿 토큰 조회',
    'Inspect template tokens',
    PPTX_TEMPLATE_INSPECT_SCHEMA_ID,
    output(PPTX_TEMPLATE_INSPECT_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'pptx.template.fill',
    '템플릿 토큰 치환',
    'Fill template tokens',
    PPTX_TEMPLATE_FILL_SCHEMA_ID,
    output(PPTX_TEMPLATE_FILL_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'pptx.batch.execute',
    '배치 실행',
    'Execute a batch',
    PPTX_BATCH_EXECUTE_SCHEMA_ID,
    output(PPTX_BATCH_EXECUTE_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.transaction.begin',
    '트랜잭션 시작',
    'Begin transaction',
    PPTX_EMPTY_SCHEMA_ID,
    output(PPTX_EMPTY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.transaction.apply',
    '트랜잭션 적용',
    'Apply within transaction',
    PPTX_TRANSACTION_APPLY_SCHEMA_ID,
    output(PPTX_TRANSACTION_APPLY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.transaction.commit',
    '트랜잭션 커밋',
    'Commit transaction',
    PPTX_TRANSACTION_ID_SCHEMA_ID,
    output(PPTX_TRANSACTION_ID_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.transaction.abort',
    '트랜잭션 중단',
    'Abort transaction',
    PPTX_TRANSACTION_ID_SCHEMA_ID,
    output(PPTX_TRANSACTION_ID_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.transaction.status',
    '트랜잭션 상태',
    'Transaction status',
    PPTX_TRANSACTION_STATUS_SCHEMA_ID,
    output(PPTX_TRANSACTION_STATUS_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.history.undo',
    '되돌리기',
    'Undo',
    PPTX_EMPTY_SCHEMA_ID,
    output(PPTX_EMPTY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.history.redo',
    '다시하기',
    'Redo',
    PPTX_EMPTY_SCHEMA_ID,
    output(PPTX_EMPTY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.history.state',
    '히스토리 상태',
    'History state',
    PPTX_EMPTY_SCHEMA_ID,
    output(PPTX_EMPTY_SCHEMA_ID),
    TRANSACTION_EVIDENCE,
  ),
  entry(
    'pptx.ref.check',
    '참조 수명주기 확인',
    'Check object reference',
    PPTX_REF_CHECK_SCHEMA_ID,
    output(PPTX_REF_CHECK_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'pptx.ref.refresh',
    '참조 갱신',
    'Refresh object reference',
    PPTX_REF_CHECK_SCHEMA_ID,
    output(PPTX_REF_CHECK_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  entry(
    'pptx.capability.inventory',
    'Capability 인벤토리',
    'Capability inventory',
    PPTX_CAPABILITY_INVENTORY_SCHEMA_ID,
    output(PPTX_CAPABILITY_INVENTORY_SCHEMA_ID),
    ADVANCED_EVIDENCE,
  ),
  {
    identity: {
      functionId: 'pptx.presentation.create',
      version: '1.0.0',
      namespace: 'pkpilot.core.pptx.create',
      displayName: { en: 'Create presentation', ko: '프레젠테이션 생성' },
    },
    documentFormats: ['pptx'],
    inputSchemaId: PPTX_CREATE_SCHEMA_ID,
    outputSchemaId: PPTX_CREATE_OUTPUT_SCHEMA_ID,
    errorCodes: ['INVALID_REQUEST', 'UNSUPPORTED_VALUE', 'INTERNAL'],
    preservation: 'semantic',
    creates: true,
    evidence: ['packages/pptx/test/create.test.ts', 'packages/pptx/test/export-reopen.test.ts'],
  },
  entry(
    'pptx.text.edit',
    '문단 문자 범위 편집',
    'Edit paragraph text range',
    PPTX_TEXT_EDIT_SCHEMA_ID,
    PPTX_TEXT_EDIT_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/text-edit-preservation.test.ts'],
  ),
  entry(
    'pptx.paragraph.insert',
    '문단 삽입',
    'Insert paragraph',
    PPTX_PARAGRAPH_INSERT_SCHEMA_ID,
    PPTX_PARAGRAPH_INSERT_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/text-edit-preservation.test.ts'],
  ),
  entry(
    'pptx.paragraph.split',
    '문단 분할',
    'Split paragraph',
    PPTX_PARAGRAPH_SPLIT_SCHEMA_ID,
    PPTX_PARAGRAPH_SPLIT_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/text-edit-preservation.test.ts'],
  ),
  entry(
    'pptx.paragraph.merge',
    '문단 병합',
    'Merge paragraphs',
    PPTX_PARAGRAPH_MERGE_SCHEMA_ID,
    PPTX_PARAGRAPH_MERGE_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/text-edit-preservation.test.ts'],
  ),
  entry(
    'pptx.shape.setZOrder',
    '도형 z-order 조정',
    'Set shape z-order',
    PPTX_SHAPE_SET_ZORDER_SCHEMA_ID,
    PPTX_SHAPE_SET_ZORDER_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/zorder-duplicate.test.ts'],
  ),
  entry(
    'pptx.shape.duplicate',
    '도형 복제',
    'Duplicate shape',
    PPTX_SHAPE_DUPLICATE_SCHEMA_ID,
    PPTX_SHAPE_DUPLICATE_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/zorder-duplicate.test.ts'],
  ),
  entry(
    'pptx.render.inspect',
    '슬라이드 렌더 속성 조회',
    'Inspect slide render properties',
    PPTX_RENDER_INSPECT_SCHEMA_ID,
    PPTX_RENDER_INSPECT_OUTPUT_SCHEMA_ID,
    ['packages/pptx/test/render-inspect.test.ts'],
  ),
  entry(
    'pptx.shape.add',
    '기본 도형 추가',
    'Add a basic shape',
    PPTX_SHAPE_ADD_SCHEMA_ID,
    PPTX_SHAPE_ADD_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/r13-shape-format.test.ts'],
  ),
  entry(
    'pptx.shape.setFill',
    '도형 채우기 설정',
    'Set shape fill',
    PPTX_SHAPE_SET_FILL_SCHEMA_ID,
    PPTX_SHAPE_SET_FILL_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/r13-shape-format.test.ts'],
  ),
  entry(
    'pptx.shape.setLine',
    '도형 선 설정',
    'Set shape line',
    PPTX_SHAPE_SET_LINE_SCHEMA_ID,
    PPTX_SHAPE_SET_LINE_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/r13-shape-format.test.ts'],
  ),
  entry(
    'pptx.text.format',
    '도형 텍스트 서식 설정',
    'Format shape text',
    PPTX_TEXT_FORMAT_SCHEMA_ID,
    PPTX_TEXT_FORMAT_SCHEMA_ID.replace('/input@1', '/output@1'),
    ['packages/pptx/test/r13-shape-format.test.ts'],
  ),
];


/**
 * 생성 요청 스키마 (A504) — 생성 경로도 계약 함수이므로 입력 스키마를 갖는다.
 * `createPptx()`가 이 스키마로 검증한 뒤에만 라이브러리를 부른다.
 */
export const PPTX_CREATE_INPUT_SCHEMA: JsonSchema = {
  type: 'object',
  title: 'CreatePptxRequest',
  additionalProperties: false,
  properties: {
    title: { type: 'string', maxLength: 200 },
    author: { type: 'string', maxLength: 200 },
    slides: {
      type: 'array',
      maxItems: 200,
      items: {
        type: 'object',
        title: 'CreateSlideSpec',
        additionalProperties: false,
        properties: {
          title: { type: 'string', maxLength: 500 },
          bullets: { type: 'array', maxItems: 200, items: { type: 'string', maxLength: 2000 } },
          table: { type: 'array', maxItems: 200, items: { type: 'array', items: { type: 'string', maxLength: 2000 } } },
          notes: { type: 'string', maxLength: 20000 },
        },
      },
    },
  },
};

/**
 * 입력 스키마 레지스트리 — 카탈로그의 `inputSchemaId`를 실제 스키마 객체로 푼다.
 *
 * 엔진이 실행 시 검증에 쓰는 **그 객체**를 그대로 담는다(별도 사본을 만들지 않는다).
 * A504 manifest는 이 레지스트리에서 스키마를 가져오므로, 엔진과 export가 갈라질 수 없다.
 */
export const PPTX_INPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = {
  'pptx.text.set/input@1': SET_TEXT_INPUT_SCHEMA,
  'pptx.text.setBatch/input@1': SET_TEXTS_INPUT_SCHEMA,
  'pptx.text.find/input@1': FIND_TEXT_INPUT_SCHEMA,
  'pptx.text.replace/input@1': REPLACE_TEXT_INPUT_SCHEMA,
  'pptx.slide.inspect/input@1': SLIDE_INSPECT_INPUT_SCHEMA,
  'pptx.slide.add/input@1': SLIDE_ADD_INPUT_SCHEMA,
  'pptx.slide.duplicate/input@1': SLIDE_DUPLICATE_INPUT_SCHEMA,
  'pptx.slide.delete/input@1': SLIDE_DELETE_INPUT_SCHEMA,
  'pptx.slide.move/input@1': SLIDE_MOVE_INPUT_SCHEMA,
  'pptx.shape.addTextBox/input@1': SHAPE_ADD_TEXTBOX_INPUT_SCHEMA,
  'pptx.shape.delete/input@1': SHAPE_DELETE_INPUT_SCHEMA,
  'pptx.shape.setGeometry/input@1': SHAPE_SET_GEOMETRY_INPUT_SCHEMA,
  'pptx.shape.setText/input@1': SHAPE_SET_TEXT_INPUT_SCHEMA,
  'pptx.table.setCellText/input@1': TABLE_SET_CELL_TEXT_INPUT_SCHEMA,
  'pptx.table.insertRow/input@1': TABLE_INSERT_ROW_INPUT_SCHEMA,
  'pptx.table.deleteRow/input@1': TABLE_DELETE_ROW_INPUT_SCHEMA,
  'pptx.notes.setText/input@1': NOTES_SET_TEXT_INPUT_SCHEMA,
  'pptx.notes.inspect/input@1': NOTES_INSPECT_INPUT_SCHEMA,
  'pptx.image.setAltText/input@1': IMAGE_SET_ALT_TEXT_INPUT_SCHEMA,
  'pptx.image.replace/input@1': IMAGE_REPLACE_INPUT_SCHEMA,
  'pptx.image.insert/input@1': IMAGE_INSERT_INPUT_SCHEMA,
  'pptx.layout.inspect/input@1': LAYOUT_INSPECT_INPUT_SCHEMA,
  'pptx.chart.inspect/input@1': CHART_INSPECT_INPUT_SCHEMA,
  'pptx.chart.setSeries/input@1': CHART_SET_SERIES_INPUT_SCHEMA,
  'pptx.chart.setTitle/input@1': CHART_SET_TITLE_INPUT_SCHEMA,
  'pptx.text.replaceCrossRun/input@1': CROSS_RUN_REPLACE_INPUT_SCHEMA,
  'pptx.template.inspect/input@1': TEMPLATE_INSPECT_INPUT_SCHEMA,
  'pptx.template.fill/input@1': TEMPLATE_FILL_INPUT_SCHEMA,
  'pptx.batch.execute/input@1': BATCH_EXECUTE_INPUT_SCHEMA,
  'pptx.history.state/input@1': EMPTY_INPUT_SCHEMA,
  'pptx.transaction.apply/input@1': TRANSACTION_APPLY_INPUT_SCHEMA,
  'pptx.transaction.commit/input@1': TRANSACTION_ID_INPUT_SCHEMA,
  'pptx.transaction.status/input@1': TRANSACTION_STATUS_INPUT_SCHEMA,
  'pptx.ref.check/input@1': REF_CHECK_INPUT_SCHEMA,
  'pptx.capability.inventory/input@1': CAPABILITY_INVENTORY_INPUT_SCHEMA,
  'pptx.text.edit/input@1': TEXT_EDIT_INPUT_SCHEMA,
  'pptx.paragraph.insert/input@1': PARAGRAPH_INSERT_INPUT_SCHEMA,
  'pptx.paragraph.split/input@1': PARAGRAPH_SPLIT_INPUT_SCHEMA,
  'pptx.paragraph.merge/input@1': PARAGRAPH_MERGE_INPUT_SCHEMA,
  'pptx.shape.setZOrder/input@1': SHAPE_SET_ZORDER_INPUT_SCHEMA,
  'pptx.shape.duplicate/input@1': SHAPE_DUPLICATE_INPUT_SCHEMA,
  [PPTX_RENDER_INSPECT_SCHEMA_ID]: RENDER_INSPECT_INPUT_SCHEMA,
  [PPTX_SHAPE_ADD_SCHEMA_ID]: SHAPE_ADD_INPUT_SCHEMA,
  [PPTX_SHAPE_SET_FILL_SCHEMA_ID]: SHAPE_SET_FILL_INPUT_SCHEMA,
  [PPTX_SHAPE_SET_LINE_SCHEMA_ID]: SHAPE_SET_LINE_INPUT_SCHEMA,
  [PPTX_TEXT_FORMAT_SCHEMA_ID]: TEXT_FORMAT_INPUT_SCHEMA,
  [PPTX_CREATE_SCHEMA_ID]: PPTX_CREATE_INPUT_SCHEMA,
};

/** 값 스키마가 물질화된 출력들 — manifest가 `materialized:true`로 표시한다. */
export const PPTX_OUTPUT_SCHEMAS: Readonly<Record<string, JsonSchema>> = {
  [PPTX_TEXT_SET_OUTPUT_SCHEMA_ID]: TEXT_SET_OUTPUT_SCHEMA,
  [PPTX_TEXT_FIND_OUTPUT_SCHEMA_ID]: TEXT_FIND_OUTPUT_SCHEMA,
  [PPTX_TEXT_REPLACE_OUTPUT_SCHEMA_ID]: TEXT_REPLACE_OUTPUT_SCHEMA,
  [PPTX_SLIDE_INSPECT_OUTPUT_SCHEMA_ID]: SLIDE_INSPECT_OUTPUT_SCHEMA,
  'pptx.text.edit/output@1': TEXT_EDIT_OUTPUT_SCHEMA,
  'pptx.paragraph.insert/output@1': PARAGRAPH_INSERT_OUTPUT_SCHEMA,
  'pptx.paragraph.split/output@1': PARAGRAPH_SPLIT_OUTPUT_SCHEMA,
  'pptx.paragraph.merge/output@1': PARAGRAPH_MERGE_OUTPUT_SCHEMA,
  'pptx.shape.setZOrder/output@1': SHAPE_SET_ZORDER_OUTPUT_SCHEMA,
  'pptx.shape.duplicate/output@1': SHAPE_DUPLICATE_OUTPUT_SCHEMA,
  [PPTX_RENDER_INSPECT_OUTPUT_SCHEMA_ID]: RENDER_INSPECT_OUTPUT_SCHEMA,
};

/** CLI·Workbench가 함수 목록을 읽는 단일 지점. */
export const PPTX_FUNCTION_IDS = PPTX_FUNCTIONS.map((entryValue) => entryValue.identity.functionId);
