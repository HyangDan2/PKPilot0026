/**
 * 브라우저 XLSX 엔진 진입점 — 열기/저장/검증 (B101~B106).
 *
 * 안전 규약:
 * 1. 열기·저장 모두 입력을 변형하지 않는다(모델은 불변, 새 객체만 만든다).
 * 2. 저장은 `쓰기 → 형식 재검증 → 다시 읽기 → 원본 모델과 비교`까지 통과해야 성공으로 친다.
 * 3. 실패하면 예외를 던지고 원본 바이트/모델은 그대로 둔다(부분 파일을 만들지 않는다).
 * 4. 네트워크 호출이 없다 — 모든 계산은 프로세스(탭) 안에서 끝난다.
 */
import type { CodecCapabilities, XlsxCodec } from '../codec.js';
import { diffWorkbooks, workbookSummary } from '../verify.js';
import type { WorkbookDiff, WorkbookSummary } from '../verify.js';
import type { Workbook } from '../model.js';

import { assertXlsx, probeFormat } from './detect.js';
import type { AssertXlsxOptions, FormatProbe } from './detect.js';
import { recalculateWorkbook } from './formula.js';
import { readXlsxBrowser } from './reader.js';
import { writeXlsxParts } from './writer.js';

/** 브라우저에서 실제로 동작하는 코덱의 역량 선언. */
export const BROWSER_XLSX_CAPABILITIES: CodecCapabilities = {
  name: 'pkpilot0026-browser-xlsx',
  license: 'MIT (fflate) · MIT (fast-xml-parser)',
  formulas: true,
  cachedFormulaResults: true,
  numberFormats: true,
  fillsAndFonts: true,
  merges: true,
  frozenPanes: true,
  columnWidths: true,
  charts: false,
  conditionalFormatting: false,
  images: false,
  browserRuntime: 'bundle',
};

export const ENGINE_VERSION = '0.1.0';
export const ENGINE_DEPENDENCIES = ['fflate@0.8.4', 'fast-xml-parser@5.12.1'] as const;

export class WorkbookOpenError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = 'WorkbookOpenError';
    this.code = code;
  }
}

export class WorkbookExportError extends Error {
  readonly stage: 'write' | 'validate' | 'reread';
  constructor(stage: 'write' | 'validate' | 'reread', message: string) {
    super(message);
    this.name = 'WorkbookExportError';
    this.stage = stage;
  }
}

export interface OpenedWorkbook {
  readonly workbook: Workbook;
  readonly probe: FormatProbe;
  readonly bytes: Uint8Array;
  readonly fileName: string;
  readonly durationMs: number;
}

/** 로컬 파일 바이트를 연다. XLSX가 아니면 `WorkbookOpenError`. */
export async function openWorkbook(
  bytes: Uint8Array,
  fileName: string,
  options: AssertXlsxOptions = {},
): Promise<OpenedWorkbook> {
  if (bytes.byteLength === 0) {
    throw new WorkbookOpenError('empty-file', '파일이 비어 있습니다.');
  }
  const startedAt = Date.now();
  try {
    const probe = assertXlsx(bytes, fileName, options);
    const workbook = await readXlsxBrowser(bytes, {
      fileName,
      ...(options.limits === undefined ? {} : { limits: options.limits }),
      structure: false,
    });
    if (workbook.sheets.length === 0) {
      throw new WorkbookOpenError('no-sheets', '워크북에 시트가 없습니다.');
    }
    return { workbook, probe, bytes, fileName, durationMs: Date.now() - startedAt };
  } catch (cause) {
    if (cause instanceof WorkbookOpenError) throw cause;
    const message = cause instanceof Error ? cause.message : String(cause);
    const raw = typeof cause === 'object' && cause !== null && 'code' in cause ? String(cause.code) : '';
    // 계약 오류 코드로 정규화한다 — 열기 실패는 INVALID_PACKAGE/UNSUPPORTED_FEATURE/LIMIT_EXCEEDED 중 하나다.
    const code =
      raw === 'UNSUPPORTED_FEATURE' || raw === 'LIMIT_EXCEEDED' || raw === 'INVALID_PACKAGE'
        ? raw
        : raw === 'extension-mismatch'
          ? 'extension-mismatch'
          : 'INVALID_PACKAGE';
    throw new WorkbookOpenError(code, message);
  }
}

export interface ExportOptions {
  readonly fileName?: string;
  /** 저장 후 자체 재개방 검증(기본 true). */
  readonly verify?: boolean;
}

export interface ExportReport {
  readonly fileName: string;
  readonly bytes: Uint8Array;
  readonly byteLength: number;
  readonly durationMs: number;
  readonly probe: FormatProbe;
  readonly summary: WorkbookSummary;
  readonly diffs: readonly WorkbookDiff[];
  readonly verified: boolean;
  readonly warnings: readonly string[];
  /** 파트 이름 목록(계약 v0.2 `partName` 표기). */
  readonly partNames: readonly string[];
  readonly sharedStrings: number;
  readonly styles: number;
}

function safeFileBase(workbook: Workbook, fallback: string): string {
  const raw = workbook.meta.title?.trim() || fallback;
  const cleaned = raw.replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
  return cleaned === '' ? fallback : cleaned.slice(0, 80);
}

/** 내보낼 파일명(`제목.xlsx`). */
export function exportFileName(workbook: Workbook, fallback = 'workbook'): string {
  const base = safeFileBase(workbook, fallback);
  return base.toLowerCase().endsWith('.xlsx') ? base : `${base}.xlsx`;
}

/** 메모가 있는 셀 수(저장 시 경고용 — 메모는 Gate B1 범위 밖). */
function countNotes(workbook: Workbook): number {
  let count = 0;
  for (const sheet of workbook.sheets) {
    for (const row of sheet.rows) {
      for (const cell of row) {
        if (cell.note !== undefined) count += 1;
      }
    }
  }
  return count;
}

/**
 * 모델을 실제 `.xlsx`로 저장하고 자기 검증까지 마친다.
 * 검증 실패(형식·재개방)는 예외 — 호출자는 원본을 유지해야 한다.
 */
export async function exportWorkbook(workbook: Workbook, options: ExportOptions = {}): Promise<ExportReport> {
  const startedAt = Date.now();
  const model = recalculateWorkbook(workbook);
  const fileName = options.fileName ?? exportFileName(workbook);

  let written;
  try {
    written = writeXlsxParts(model);
  } catch (cause) {
    throw new WorkbookExportError('write', cause instanceof Error ? cause.message : String(cause));
  }

  let probe: FormatProbe;
  try {
    probe = assertXlsx(written.bytes, fileName);
  } catch (cause) {
    throw new WorkbookExportError('validate', cause instanceof Error ? cause.message : String(cause));
  }

  const warnings: string[] = [];
  let diffs: readonly WorkbookDiff[] = [];
  if (options.verify !== false) {
    let parsed: Workbook;
    try {
      parsed = await readXlsxBrowser(written.bytes);
    } catch (cause) {
      throw new WorkbookExportError('reread', cause instanceof Error ? cause.message : String(cause));
    }
    diffs = diffWorkbooks(model, parsed, { compareFormulaResults: true });
    if (diffs.length > 0) {
      warnings.push(`재개방 검증에서 ${diffs.length}건 차이가 있습니다(아래 목록).`);
    }
  }

  const notes = countNotes(model);
  if (notes > 0) warnings.push(`셀 메모 ${notes}개는 이번 Gate에서 저장하지 않습니다.`);

  return {
    fileName,
    bytes: written.bytes,
    byteLength: written.bytes.byteLength,
    durationMs: Date.now() - startedAt,
    probe,
    summary: workbookSummary(model),
    diffs,
    verified: options.verify !== false && diffs.length === 0,
    warnings,
    partNames: written.partNames,
    sharedStrings: written.sharedStrings,
    styles: written.styles,
  };
}

/** `XlsxCodec` 계약 구현 — 저장 시 캐시 수식을 다시 계산한다. */
export const browserXlsxCodec: XlsxCodec = {
  read: readXlsxBrowser,
  write: async (workbook: Workbook) => writeXlsxParts(recalculateWorkbook(workbook)).bytes,
};

/** 엔진 자기소개(워크벤치 표시용). */
export function engineDescriptor(): {
  readonly name: string;
  readonly version: string;
  readonly dependencies: readonly string[];
  readonly capabilities: CodecCapabilities;
  readonly offline: true;
} {
  return {
    name: BROWSER_XLSX_CAPABILITIES.name,
    version: ENGINE_VERSION,
    dependencies: ENGINE_DEPENDENCIES,
    capabilities: BROWSER_XLSX_CAPABILITIES,
    offline: true,
  };
}

export { probeFormat, readXlsxBrowser };
