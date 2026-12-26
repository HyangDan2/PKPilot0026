/**
 * 양방향 교차 문서 결정적 액추에이터(Deterministic Actuators).
 *
 * `docx.table.fillRows`와 같은 방식으로, 모델이 고수준 의도를 단일 변경 항목으로 보내면
 * 이 계층이 원자적 엔진 연산 목록으로 펼쳐 단일 트랜잭션(Undo 1단계)으로 실행한다.
 * 도메인별 하드코딩은 일절 두지 않으며, 문서 구조·참조·미디어 파트를 동적으로 조회한다.
 */
import type { CellValue } from '@pkpilot0026/contracts';

import type { HostDocument } from '../lib/document-host';
import type { EngineOp } from './fill-rows';

export const XLSX_RANGE_FILL = 'xlsx.range.fill';
export const PPTX_TABLE_FILL_ROWS = 'pptx.table.fillRows';
export const OFFICE_MEDIA_COPY = 'office.media.copy';

const MAX_FILL_ROWS = 5000;
const MAX_FILL_COLS = 200;
const MAX_PPTX_TABLE_ROWS = 200;

export class ActuatorError extends Error {
  readonly code: string;
  constructor(message: string, code = 'INVALID_REQUEST') {
    super(message);
    this.code = code;
  }
}

/* ── 스키마 ─────────────────────────────────────────────────────────── */

export const XLSX_RANGE_FILL_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['sheet', 'startCell', 'values'],
  properties: {
    sheet: { type: 'string', minLength: 1, description: '대상 시트 이름.' },
    startCell: { type: 'string', pattern: '^\\$?[A-Za-z]{1,3}\\$?[1-9][0-9]{0,6}$', description: '시작 셀 주소(예: A1).' },
    values: {
      type: 'array',
      minItems: 1,
      maxItems: MAX_FILL_ROWS,
      items: {
        type: 'array',
        minItems: 1,
        maxItems: MAX_FILL_COLS,
        items: { type: ['string', 'number', 'boolean', 'null'] },
      },
      description: '2차원 값 배열. "="로 시작하는 문자열은 수식, null/""는 빈 셀로 기록하고 재계산한다.',
    },
  },
} as const;

export const PPTX_TABLE_FILL_ROWS_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['rows'],
  properties: {
    ref: { type: 'string', description: '대상 표 도형의 ref(pkref1:...) 또는 shapeId.' },
    slideIndex: { type: 'integer', minimum: 1, description: '슬라이드 번호(1부터, ref 미지정 시).' },
    slideNumber: { type: 'integer', minimum: 1, description: 'slideIndex 별칭(1부터).' },
    shapeId: { type: 'string', description: '도형 ID(ref 미지정 시).' },
    table: { type: 'integer', minimum: 0, description: '도형 안 표 순번(기본 0).' },
    startRow: { type: 'integer', minimum: 0, description: '채우기 시작할 행(기본 1, 0행 머리글 다음).' },
    rows: {
      type: 'array',
      minItems: 1,
      maxItems: MAX_PPTX_TABLE_ROWS,
      items: { type: 'array', minItems: 1, items: { type: ['string', 'number'] } },
      description: '행마다 왼쪽 열부터의 셀 문자열 배열. 부족한 행은 마지막 템플릿 행을 복제해 추가한다.',
    },
  },
} as const;

export const OFFICE_MEDIA_COPY_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['sourceDocumentId', 'sourcePartName'],
  properties: {
    sourceDocumentId: { type: 'string', minLength: 1, description: '원본 문서 ID(ref1, ref2 또는 screen).' },
    sourcePartName: { type: 'string', minLength: 1, description: '원본 미디어 파트 경로(예: xl/media/image1.png).' },
    targetRef: { type: 'string', description: '대상 그림 ref 또는 shapeId(PPTX).' },
    targetPartName: { type: 'string', description: '대상 미디어 파트 경로(교체 시).' },
    slideIndex: { type: 'integer', minimum: 1, description: 'PPTX 슬라이드 번호(1부터).' },
    shapeId: { type: 'string', description: 'PPTX 그림 도형 ID.' },
    sheet: { type: 'string', minLength: 1, description: 'XLSX 대상 시트 이름.' },
    cell: { type: 'string', description: 'XLSX 앵커 셀/범위(예: F2 또는 F2:L15).' },
    insert: { type: 'boolean', description: 'true면 기존 그림 교체 대신 새 그림 삽입.' },
  },
} as const;

/* ── 유틸 ───────────────────────────────────────────────────────────── */

function colIndexFromLetters(letters: string): number {
  let index = 0;
  for (const ch of letters.toUpperCase()) {
    index = index * 26 + (ch.charCodeAt(0) - 64);
  }
  return index - 1;
}

function colLettersFromIndex(index: number): string {
  let out = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  }
  return out;
}

function parseA1(address: string): { col: number; row: number } {
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/.exec(address.trim());
  if (match === null) throw new ActuatorError(`startCell 주소가 올바르지 않습니다: ${address}`);
  return {
    col: colIndexFromLetters(match[1]!),
    row: Number(match[2]) - 1,
  };
}

function toCellValue(raw: unknown): CellValue {
  if (raw === null || raw === undefined || raw === '') return { kind: 'empty' };
  if (typeof raw === 'number') {
    if (!Number.isFinite(raw)) throw new ActuatorError(`유효하지 않은 숫자입니다: ${String(raw)}`);
    return { kind: 'number', value: raw };
  }
  if (typeof raw === 'boolean') return { kind: 'boolean', value: raw };
  if (typeof raw === 'string') {
    if (raw.startsWith('=')) {
      const expr = raw.slice(1).trim();
      if (expr === '') return { kind: 'empty' };
      return { kind: 'formula', formula: expr };
    }
    const trimmed = raw.trim();
    // Deterministically coerce plain/comma-grouped numeric strings (excluding leading-zero codes like "00123")
    if (/^-?(?:0|[1-9][0-9]{0,2}(?:,[0-9]{3})+|[1-9][0-9]*)(?:\.[0-9]+)?$/.test(trimmed)) {
      const parsed = Number(trimmed.replace(/,/g, ''));
      if (Number.isFinite(parsed)) return { kind: 'number', value: parsed };
    }
    return { kind: 'string', value: raw };
  }
  throw new ActuatorError(`셀 값 형식이 올바르지 않습니다: ${typeof raw}`);
}

const isNonNegInt = (v: unknown): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 0;
const isPosInt = (v: unknown): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 1;

/* ── 1. xlsx.range.fill ─────────────────────────────────────────────── */

export function expandXlsxRangeFill(request: unknown): EngineOp[] {
  const req = (request ?? {}) as Record<string, unknown>;
  const { sheet, startCell, values, ...rest } = req;
  if (
    Object.keys(rest).length > 0 ||
    typeof sheet !== 'string' ||
    sheet.trim() === '' ||
    typeof startCell !== 'string' ||
    !Array.isArray(values) ||
    values.length === 0 ||
    values.length > MAX_FILL_ROWS
  ) {
    throw new ActuatorError('입력은 {sheet, startCell, values}이고 values는 1행 이상의 2차원 배열이어야 합니다.');
  }

  let colCount = 0;
  for (const row of values) {
    if (!Array.isArray(row) || row.length === 0 || row.length > MAX_FILL_COLS) {
      throw new ActuatorError('values의 각 행은 1열 이상의 배열이어야 합니다.');
    }
    if (row.length > colCount) colCount = row.length;
  }

  const start = parseA1(startCell);
  const rowCount = values.length;
  const startAddr = `${colLettersFromIndex(start.col)}${start.row + 1}`;
  const endAddr = `${colLettersFromIndex(start.col + colCount - 1)}${start.row + rowCount}`;
  const matrix: CellValue[][] = (values as unknown[][]).map((row) => {
    const out: CellValue[] = [];
    for (let c = 0; c < colCount; c += 1) {
      out.push(toCellValue(row[c]));
    }
    return out;
  });

  // XlsxDocument의 xlsx.range.set은 materialize 시 recalculateWorkbook을 자동 실행해 수식 캐시를 갱신한다.
  return [
    {
      functionId: 'xlsx.range.set',
      request: {
        sheet,
        range: `${startAddr}:${endAddr}`,
        values: matrix,
      },
    },
  ];
}

/* ── 2. pptx.template.fill 정규화 (slideNumber → slideIndex) ────────── */

export function normalizePptxTemplateFill(request: unknown): Record<string, unknown> {
  if (request === null || typeof request !== 'object' || Array.isArray(request)) {
    throw new ActuatorError('pptx.template.fill 입력은 객체여야 합니다.');
  }
  const req = { ...(request as Record<string, unknown>) };
  if (req['slideNumber'] !== undefined) {
    if (req['slideIndex'] !== undefined && req['slideIndex'] !== req['slideNumber']) {
      throw new ActuatorError('slideNumber와 slideIndex가 서로 다릅니다.');
    }
    req['slideIndex'] = req['slideNumber'];
    delete req['slideNumber'];
  }
  if (req['values'] !== null && typeof req['values'] === 'object' && !Array.isArray(req['values'])) {
    const normalizedValues: Record<string, string> = {};
    for (const [key, val] of Object.entries(req['values'] as Record<string, unknown>)) {
      const cleanKey = key.replace(/^\{\{\s*|\s*\}\}$/g, '');
      normalizedValues[cleanKey] = val === null || val === undefined ? '' : String(val);
    }
    req['values'] = normalizedValues;
  }
  return req;
}

/* ── 3. pptx.table.fillRows ─────────────────────────────────────────── */

interface ResolvedPptxShape {
  readonly slideIndex: number; // 1-based
  readonly shapeId: string;
  readonly ref?: string;
}

function resolvePptxShapeTarget(
  doc: HostDocument,
  req: { ref?: unknown; slideIndex?: unknown; slideNumber?: unknown; shapeId?: unknown },
  filterKind: 'table' | 'picture',
): ResolvedPptxShape {
  const office = doc.office;
  if (office === undefined) throw new ActuatorError('PPTX 문서 모델이 없습니다.');

  const explicitSlide = isPosInt(req.slideIndex) ? req.slideIndex : isPosInt(req.slideNumber) ? req.slideNumber : undefined;

  if (typeof req.ref === 'string' && req.ref.trim() !== '') {
    const refStr = req.ref.trim();
    if (refStr.startsWith('pkref1:')) {
      const resolved = office.resolveReference(refStr);
      if (!resolved.found || !isPosInt(resolved.slideIndex) || typeof resolved.shapeId !== 'string' || resolved.shapeId === '') {
        throw new ActuatorError(`참조를 찾지 못했습니다: ${refStr}`, 'TARGET_NOT_FOUND');
      }
      return { slideIndex: resolved.slideIndex, shapeId: resolved.shapeId, ref: refStr };
    }
    // ref에 shapeId가 직접 들어온 경우 슬라이드에서 찾는다.
    const slides = office.slides();
    const candidates = explicitSlide !== undefined ? slides.filter((s) => s.position === explicitSlide) : slides;
    for (const slide of candidates) {
      const found = office.shapes(slide.index).find((s) => s.shapeId === refStr);
      if (found !== undefined) return { slideIndex: slide.position, shapeId: found.shapeId };
    }
    throw new ActuatorError(`도형 "${refStr}"를 찾지 못했습니다.`, 'TARGET_NOT_FOUND');
  }

  if (typeof req.shapeId === 'string' && req.shapeId.trim() !== '') {
    const targetId = req.shapeId.trim();
    const slides = office.slides();
    const candidates = explicitSlide !== undefined ? slides.filter((s) => s.position === explicitSlide) : slides;
    for (const slide of candidates) {
      const found = office.shapes(slide.index).find((s) => s.shapeId === targetId);
      if (found !== undefined) return { slideIndex: slide.position, shapeId: found.shapeId };
    }
    throw new ActuatorError(`도형 shapeId="${targetId}"를 찾지 못했습니다.`, 'TARGET_NOT_FOUND');
  }

  // ref/shapeId가 없고 슬라이드에 대상 종류 도형이 정확히 1개뿐인 경우에도 명시적 지정을 요구하지 않으면 안 되므로
  // 명시적 대상이 없으면 오류를 낸다.
  throw new ActuatorError(
    filterKind === 'table'
      ? '표 대상을 지정하세요(ref 또는 slideIndex+shapeId).'
      : '그림 대상을 지정하세요(targetRef, targetPartName, 또는 slideIndex+shapeId).',
  );
}

export async function expandPptxTableFillRows(doc: HostDocument, request: unknown): Promise<EngineOp[]> {
  const req = (request ?? {}) as Record<string, unknown>;
  const { ref, slideIndex, slideNumber, shapeId, table, startRow, rows, ...rest } = req;
  if (
    Object.keys(rest).length > 0 ||
    (table !== undefined && !isNonNegInt(table)) ||
    (startRow !== undefined && !isNonNegInt(startRow)) ||
    !Array.isArray(rows) ||
    rows.length === 0 ||
    rows.length > MAX_PPTX_TABLE_ROWS ||
    !rows.every((cells) => Array.isArray(cells) && cells.length > 0 && cells.every((c) => typeof c === 'string' || Number.isFinite(c)))
  ) {
    throw new ActuatorError('입력은 {ref, startRow?, rows}이고 rows는 [["칸","칸"],…] 모양이어야 합니다.');
  }

  const office = doc.office;
  if (office === undefined) throw new ActuatorError('PPTX 문서 모델이 없습니다.');

  const target = resolvePptxShapeTarget(doc, { ref, slideIndex, slideNumber, shapeId }, 'table');
  const slide = office.slides().find((s) => s.position === target.slideIndex);
  if (slide === undefined) throw new ActuatorError(`슬라이드 ${target.slideIndex}이 없습니다.`, 'TARGET_NOT_FOUND');
  const shape = office.shapes(slide.index).find((s) => s.shapeId === target.shapeId);
  if (shape === undefined || shape.table === null) {
    throw new ActuatorError(`도형 ${target.shapeId}에 표가 없습니다.`, 'TARGET_NOT_FOUND');
  }

  const rowStart = startRow === undefined ? 1 : startRow;
  if (rowStart > shape.table.rows) {
    throw new ActuatorError(`표는 ${shape.table.rows}행입니다. startRow는 0~${shape.table.rows}이어야 합니다.`);
  }
  const widest = Math.max(...(rows as unknown[][]).map((cells) => cells.length));
  if (widest > shape.table.cols) {
    throw new ActuatorError(`표는 ${shape.table.cols}열인데 ${widest}칸을 적었습니다. ${shape.table.cols}열에 맞춰 입력하세요.`);
  }

  // 병합(hMerge/vMerge/coveredBy) 메타데이터 조회
  const coveredByRow = new Map<number, Set<number>>();
  const inspectRes = await doc.execute('pptx.render.inspect', { slideIndex: target.slideIndex, include: ['table'] });
  if (inspectRes.ok) {
    const inspectVal = inspectRes.value as {
      slides?: Array<{
        shapes?: Array<{
          shapeId?: string;
          table?: {
            cells?: Array<{
              row: number;
              col: number;
              hMerge?: boolean;
              vMerge?: 'restart' | 'continue' | null;
              coveredBy?: { row: number; col: number } | null;
            }>;
          } | null;
        }>;
      }>;
    };
    const inspectedShape = inspectVal.slides?.[0]?.shapes?.find((s) => s.shapeId === target.shapeId);
    for (const cell of inspectedShape?.table?.cells ?? []) {
      if (cell.coveredBy != null || cell.hMerge === true || cell.vMerge === 'continue') {
        let set = coveredByRow.get(cell.row);
        if (set === undefined) {
          set = new Set<number>();
          coveredByRow.set(cell.row, set);
        }
        set.add(cell.col);
      }
    }
  }

  const writableColsFor = (r: number): { writable: number[]; covered: ReadonlySet<number> } => {
    const covered = coveredByRow.get(r) ?? new Set<number>();
    const writable: number[] = [];
    for (let c = 0; c < shape.table!.cols; c += 1) {
      if (!covered.has(c)) writable.push(c);
    }
    return { writable, covered };
  };

  const baseTarget: Record<string, unknown> = {
    slideIndex: target.slideIndex,
    shapeId: target.shapeId,
    ...(table === undefined ? {} : { table }),
  };

  const ops: EngineOp[] = [];
  const needed = rowStart + rows.length - shape.table.rows;
  const templateRow = Math.min(rowStart, shape.table.rows - 1);
  if (needed > 0) {
    for (let i = 0; i < needed; i += 1) {
      ops.push({
        functionId: 'pptx.table.insertRow',
        request: {
          ...baseTarget,
          at: shape.table.rows - 1 + i,
          templateRow,
        },
      });
    }
  }

  const templateSlot = writableColsFor(templateRow);
  (rows as (string | number)[][]).forEach((cells, r) => {
    const targetRow = rowStart + r;
    const slot = targetRow < shape.table!.rows ? writableColsFor(targetRow) : templateSlot;
    if (cells.length === slot.writable.length) {
      cells.forEach((cell, i) => {
        ops.push({
          functionId: 'pptx.table.setCellText',
          request: {
            ...baseTarget,
            row: targetRow,
            col: slot.writable[i]!,
            text: String(cell),
          },
        });
      });
      return;
    }
    cells.forEach((cell, col) => {
      if (slot.covered.has(col)) return;
      ops.push({
        functionId: 'pptx.table.setCellText',
        request: {
          ...baseTarget,
          row: targetRow,
          col,
          text: String(cell),
        },
      });
    });
  });

  return ops;
}

/* ── 4. office.media.copy ───────────────────────────────────────────── */

function mimeMatchesPart(sourceMime: string, targetMime: string | null | undefined): boolean {
  if (!targetMime) return true;
  const norm = (m: string) => (m.toLowerCase() === 'image/jpg' ? 'image/jpeg' : m.toLowerCase());
  return norm(sourceMime) === norm(targetMime);
}

function normalizeRasterMime(mime: string): 'image/png' | 'image/jpeg' | undefined {
  const lower = mime.toLowerCase();
  if (lower === 'image/png') return 'image/png';
  if (lower === 'image/jpeg' || lower === 'image/jpg') return 'image/jpeg';
  return undefined;
}

function parseCellOrRange(cellSpec: string): { fromCol: number; fromRow: number; toCol?: number; toRow?: number } {
  const parts = cellSpec.trim().split(':');
  const from = parseA1(parts[0]!);
  if (parts.length === 1) {
    return { fromCol: from.col, fromRow: from.row };
  }
  if (parts.length === 2) {
    const to = parseA1(parts[1]!);
    return {
      fromCol: Math.min(from.col, to.col),
      fromRow: Math.min(from.row, to.row),
      toCol: Math.max(from.col, to.col),
      toRow: Math.max(from.row, to.row),
    };
  }
  throw new ActuatorError(`cell 주소 형식이 올바르지 않습니다: ${cellSpec}`);
}

export async function expandOfficeMediaCopy(
  screenDoc: HostDocument,
  request: unknown,
  resolveSourceDoc: (id: string) => HostDocument | null,
): Promise<EngineOp[]> {
  if (screenDoc.kind !== 'pptx' && screenDoc.kind !== 'docx' && screenDoc.kind !== 'xlsx') {
    throw new ActuatorError(`${screenDoc.kind} 문서에는 ${OFFICE_MEDIA_COPY}를 쓸 수 없습니다.`);
  }
  const req = (request ?? {}) as Record<string, unknown>;
  const { sourceDocumentId, sourcePartName, targetRef, targetPartName, slideIndex, shapeId, sheet, cell, insert, ...rest } = req;
  if (
    Object.keys(rest).length > 0 ||
    typeof sourceDocumentId !== 'string' ||
    sourceDocumentId.trim() === '' ||
    typeof sourcePartName !== 'string' ||
    sourcePartName.trim() === '' ||
    (insert !== undefined && typeof insert !== 'boolean') ||
    (sheet !== undefined && (typeof sheet !== 'string' || sheet.trim() === '')) ||
    (cell !== undefined && (typeof cell !== 'string' || cell.trim() === ''))
  ) {
    throw new ActuatorError('입력은 {sourceDocumentId, sourcePartName, targetRef?, targetPartName?, sheet?, cell?, insert?}이어야 합니다.');
  }

  const sourceDoc = resolveSourceDoc(sourceDocumentId.trim());
  if (sourceDoc === null) {
    throw new ActuatorError(`원본 문서 "${sourceDocumentId}"를 찾지 못했습니다.`, 'DOCUMENT_NOT_FOUND');
  }
  const readMedia = sourceDoc.readMediaPart ?? sourceDoc.office?.readMediaPart?.bind(sourceDoc.office);
  if (readMedia === undefined) {
    throw new ActuatorError(`원본 문서 "${sourceDocumentId}"에서 미디어 읽기를 지원하지 않습니다.`);
  }
  const mediaResult = await readMedia(sourcePartName.trim());
  if (!mediaResult.ok) {
    throw new ActuatorError(
      `원본 미디어 "${sourcePartName}" 읽기 실패: ${mediaResult.error.message}`,
      mediaResult.error.code,
    );
  }
  const media = mediaResult.value;
  const rasterMime = normalizeRasterMime(media.mimeType);
  const forceInsert = insert === true;

  /* ── XLSX 대상 ────────────────────────────────────────────────────── */
  if (screenDoc.kind === 'xlsx') {
    if (!forceInsert && typeof targetPartName === 'string' && targetPartName.trim() !== '') {
      return [
        {
          functionId: 'xlsx.image.replace',
          request: {
            partName: targetPartName.trim(),
            dataBase64: media.dataBase64,
            ...(rasterMime === undefined ? {} : { mimeType: rasterMime }),
          },
        },
      ];
    }

    if (!forceInsert && typeof targetRef === 'string' && targetRef.trim() !== '' && targetRef.trim().startsWith('xl/media/')) {
      return [
        {
          functionId: 'xlsx.image.replace',
          request: {
            partName: targetRef.trim(),
            dataBase64: media.dataBase64,
            ...(rasterMime === undefined ? {} : { mimeType: rasterMime }),
          },
        },
      ];
    }

    let targetSheet = typeof sheet === 'string' && sheet.trim() !== '' ? sheet.trim() : null;
    if (targetSheet === null) {
      const listRes = await screenDoc.execute('xlsx.sheet.list', {});
      if (!listRes.ok) {
        throw new ActuatorError(`시트 목록 조회 실패: ${listRes.error.message}`, listRes.error.code);
      }
      const sheets = (listRes.value as { sheets?: { sheet: string }[] }).sheets ?? [];
      if (sheets.length === 0) throw new ActuatorError('대상 XLSX 문서에 시트가 없습니다.', 'TARGET_NOT_FOUND');
      targetSheet = sheets[0]!.sheet;
    }

    // 명시적 insert/sheet/cell이 없고 기존 시트에 그림이 1개 있으면 교체, 아니면 삽입
    if (!forceInsert && sheet === undefined && cell === undefined && targetRef === undefined && targetPartName === undefined) {
      const readRes = await screenDoc.execute('xlsx.sheet.read', { sheet: targetSheet });
      if (readRes.ok) {
        const drawings = (readRes.value as { drawings?: { shapes: { kind: string; targetPartName: string | null }[] }[] }).drawings ?? [];
        const pics = drawings.flatMap((d) => d.shapes).filter((s) => s.kind === 'picture' && s.targetPartName !== null);
        if (pics.length === 1) {
          return [
            {
              functionId: 'xlsx.image.replace',
              request: {
                partName: pics[0]!.targetPartName!,
                dataBase64: media.dataBase64,
                ...(rasterMime === undefined ? {} : { mimeType: rasterMime }),
              },
            },
          ];
        }
      }
    }

    const anchor = typeof cell === 'string' && cell.trim() !== '' ? parseCellOrRange(cell) : {};
    return [
      {
        functionId: 'xlsx.image.insert',
        request: {
          sheet: targetSheet,
          dataBase64: media.dataBase64,
          ...(rasterMime === undefined ? {} : { mimeType: rasterMime }),
          ...anchor,
        },
      },
    ];
  }

  /* ── DOCX 대상 ────────────────────────────────────────────────────── */
  if (screenDoc.kind === 'docx') {
    if (!forceInsert) {
      let resolvedPartName = typeof targetPartName === 'string' && targetPartName.trim() !== '' ? targetPartName.trim() : null;
      let targetMime: string | null = null;
      const explicitTarget = resolvedPartName !== null || (typeof targetRef === 'string' && targetRef.trim() !== '');

      const inspectResult = await screenDoc.execute('docx.render.inspect', { include: ['images'] });
      const images = inspectResult.ok
        ? ((inspectResult.value as { images?: { targetPartName?: string | null; contentType?: string | null; docPr?: { name?: string } }[] }).images ?? [])
        : [];

      if (resolvedPartName === null && typeof targetRef === 'string' && targetRef.trim() !== '') {
        const refStr = targetRef.trim();
        const match = images.find((img) => img.targetPartName === refStr || img.docPr?.name === refStr);
        if (match?.targetPartName) {
          resolvedPartName = match.targetPartName;
          targetMime = match.contentType ?? null;
        } else if (refStr.startsWith('word/media/')) {
          resolvedPartName = refStr;
        }
      } else if (resolvedPartName === null && !explicitTarget) {
        const renderablePics = images.filter((img) => typeof img.targetPartName === 'string' && img.targetPartName.startsWith('word/media/'));
        const uniqueTargets = new Set(renderablePics.map((img) => img.targetPartName!));
        if (uniqueTargets.size === 1) {
          resolvedPartName = renderablePics[0]!.targetPartName!;
          targetMime = renderablePics[0]!.contentType ?? null;
        }
      }

      if (resolvedPartName !== null) {
        if (targetMime === null) {
          targetMime = images.find((img) => img.targetPartName === resolvedPartName)?.contentType ?? null;
        }
        if (mimeMatchesPart(media.mimeType, targetMime)) {
          return [
            {
              functionId: 'docx.image.replace',
              request: {
                partName: resolvedPartName,
                dataBase64: media.dataBase64,
              },
            },
          ];
        }
        if (explicitTarget) {
          throw new ActuatorError(
            `이미지 형식이 일치하지 않습니다(원본 ${media.mimeType}, 대상 ${targetMime}).`,
            'UNSUPPORTED_FEATURE',
          );
        }
      }
    }

    // 기존 그림이 없거나 insert=true인 경우 새 인라인 그림으로 삽입
    return [
      {
        functionId: 'docx.image.insert',
        request: {
          dataBase64: media.dataBase64,
          ...(rasterMime === undefined ? {} : { mimeType: rasterMime }),
        },
      },
    ];
  }

  /* ── PPTX 대상 ────────────────────────────────────────────────────── */
  const targetSlideNum = isPosInt(slideIndex) ? slideIndex : 1;
  if (!forceInsert) {
    let targetSlideIndex: number | undefined;
    let targetShapeId: string | undefined;
    let targetMime: string | null = null;
    const explicitTarget =
      (typeof targetRef === 'string' && targetRef.trim() !== '') ||
      (typeof shapeId === 'string' && shapeId.trim() !== '') ||
      (typeof targetPartName === 'string' && targetPartName.trim() !== '');

    if (
      (typeof targetRef === 'string' && targetRef.trim() !== '') ||
      (typeof shapeId === 'string' && shapeId.trim() !== '')
    ) {
      const target = resolvePptxShapeTarget(screenDoc, { ref: targetRef, slideIndex, shapeId }, 'picture');
      targetSlideIndex = target.slideIndex;
      targetShapeId = target.shapeId;
    } else if (typeof targetPartName === 'string' && targetPartName.trim() !== '') {
      const partNeedle = targetPartName.trim();
      const office = screenDoc.office;
      if (office === undefined) throw new ActuatorError('PPTX 문서 모델이 없습니다.');
      for (const slide of office.slides()) {
        const inspectRes = await screenDoc.execute('pptx.render.inspect', { slideIndex: slide.position });
        if (!inspectRes.ok) continue;
        const slidesView = (inspectRes.value as { slides?: { slideIndex: number; shapes: { shapeId: string; picture?: { targetPartName?: string | null; contentType?: string | null } | null }[] }[] }).slides ?? [];
        for (const s of slidesView) {
          for (const sh of s.shapes) {
            if (sh.picture?.targetPartName === partNeedle) {
              targetSlideIndex = s.slideIndex;
              targetShapeId = sh.shapeId;
              targetMime = sh.picture.contentType ?? null;
              break;
            }
          }
          if (targetShapeId !== undefined) break;
        }
        if (targetShapeId !== undefined) break;
      }
      if (targetSlideIndex === undefined || targetShapeId === undefined) {
        throw new ActuatorError(`PPTX에서 미디어 파트 "${partNeedle}"를 참조하는 그림 도형을 찾지 못했습니다.`, 'TARGET_NOT_FOUND');
      }
    } else {
      // 명시적 대상이 없으면 지정 슬라이드(기본 1)에 기존 그림 도형이 1개 있을 때만 교체
      const inspectRes = await screenDoc.execute('pptx.render.inspect', { slideIndex: targetSlideNum });
      if (inspectRes.ok) {
        const slidesView = (inspectRes.value as { slides?: { slideIndex: number; shapes: { shapeId: string; picture?: { targetPartName?: string | null; contentType?: string | null } | null }[] }[] }).slides ?? [];
        const pics = slidesView.flatMap((s) => s.shapes.filter((sh) => sh.picture?.targetPartName != null).map((sh) => ({ slideIndex: s.slideIndex, shapeId: sh.shapeId, contentType: sh.picture?.contentType ?? null })));
        if (pics.length === 1) {
          targetSlideIndex = pics[0]!.slideIndex;
          targetShapeId = pics[0]!.shapeId;
          targetMime = pics[0]!.contentType;
        }
      }
    }

    if (targetSlideIndex !== undefined && targetShapeId !== undefined) {
      if (targetMime === null) {
        const inspectRes = await screenDoc.execute('pptx.render.inspect', { slideIndex: targetSlideIndex });
        if (inspectRes.ok) {
          const slidesView = (inspectRes.value as { slides?: { shapes: { shapeId: string; picture?: { contentType?: string | null } | null }[] }[] }).slides ?? [];
          for (const s of slidesView) {
            const found = s.shapes.find((sh) => sh.shapeId === targetShapeId);
            if (found?.picture?.contentType) {
              targetMime = found.picture.contentType;
              break;
            }
          }
        }
      }

      if (mimeMatchesPart(media.mimeType, targetMime)) {
        return [
          {
            functionId: 'pptx.image.replace',
            request: {
              slideIndex: targetSlideIndex,
              shapeId: targetShapeId,
              dataBase64: media.dataBase64,
            },
          },
        ];
      }
      if (explicitTarget) {
        throw new ActuatorError(
          `이미지 형식이 일치하지 않습니다(원본 ${media.mimeType}, 대상 ${targetMime}).`,
          'UNSUPPORTED_FEATURE',
        );
      }
    }
  }

  // 기존 그림 도형이 없거나 insert=true인 경우 슬라이드에 새 그림 도형 삽입
  return [
    {
      functionId: 'pptx.image.insert',
      request: {
        slideIndex: targetSlideNum,
        dataBase64: media.dataBase64,
        ...(rasterMime === undefined ? {} : { mimeType: rasterMime }),
      },
    },
  ];
}
