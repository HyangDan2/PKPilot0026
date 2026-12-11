/**
 * 명령 실행 계층 — Command Execution Test Panel의 백엔드 (B105).
 *
 * 명령 실행 결과는 공용 실행 결과 구조(`CommandResult`)로 남긴다:
 * id · command · status · startedAt/finishedAt/durationMs · summary · data · warnings · error.
 * Pickle A의 `@pkpilot0026/contracts`가 같은 구조를 정의하면 그 타입으로 교체한다
 * (`docs/engineering-b/wo-0001/HANDOFF_TO_A.md` 3절).
 *
 * 이 파일은 DOM을 모른다 — 파일 다운로드 같은 부수 효과는 호출자(워크벤치)가
 * `artifacts`를 받아 처리한다.
 */
import { workbookSummary } from '../verify.js';
import type { Cell, Workbook, CellValue } from '../model.js';
import { isFormula, cellText } from '../model.js';

import { findSheet, getCell, listCells, setCellInput, addSheet, removeSheet, renameSheet, validateSheetName } from './edit.js';
import { engineDescriptor, exportWorkbook } from './engine.js';
import type { ExportReport } from './engine.js';
import { createSheetContext, evaluateFormula } from './formula.js';
import { readXlsxBrowser } from './reader.js';
import { writeXlsxParts } from './writer.js';
import { probeFormat } from './detect.js';
import type { FormatProbe } from './detect.js';
import { exportWorkbookPackage } from './package.js';
import type { WorkbookPackage } from './package.js';
import { XlsxObjectError, inspectXlsxObjects, listCharts, listTables, setChartTitle, updateTable } from './objects.js';
import {
  RangeInputError,
  clearRange,
  mergeRange,
  parseMatrixText,
  readRange,
  setRangeStyle,
  unmergeRange,
  writeRange,
} from './range.js';
import type { CellStylePatch } from './range.js';

export interface CommandArtifact {
  readonly fileName: string;
  readonly bytes: Uint8Array;
  readonly mediaType: string;
}

export interface CommandResult {
  readonly id: string;
  readonly command: string;
  readonly label: string;
  readonly status: 'ok' | 'error';
  readonly startedAt: string;
  readonly finishedAt: string;
  readonly durationMs: number;
  readonly summary: string;
  readonly data: Record<string, unknown>;
  readonly warnings: readonly string[];
  readonly error?: { readonly code: string; readonly message: string };
}

export interface CommandOutcome {
  readonly result: CommandResult;
  readonly artifacts: readonly CommandArtifact[];
  readonly workbook?: Workbook;
  /** 패키지 상태 교체(표·차트 파트 편집 등 — B301). */
  readonly package?: WorkbookPackage;
  /** 시트 구조 변경 — 호출자(워크벤치)가 패키지 상태에 같은 변경을 적용한다. */
  readonly structure?: StructureOp;
}

/** 시트 구조 변경 요청 — 모델·패키지 두 곳에 같은 변경을 적용하기 위한 서술자. */
export type StructureOp =
  | { readonly kind: 'add'; readonly sheet: string }
  | { readonly kind: 'duplicate'; readonly source: string; readonly sheet: string }
  | { readonly kind: 'delete'; readonly sheet: string }
  | { readonly kind: 'rename'; readonly from: string; readonly to: string };

export interface CommandParam {
  readonly name: string;
  readonly label: string;
  readonly kind: 'text' | 'cell' | 'range' | 'sheet' | 'number' | 'values-one-of';
  readonly placeholder?: string;
  readonly defaultValue?: string;
  /** `values-one-of`일 때 선택지. */
  readonly options?: readonly string[];
}

export interface CommandRunResult {
  readonly summary: string;
  readonly data: Record<string, unknown>;
  readonly warnings?: readonly string[];
  readonly workbook?: Workbook;
  /** 갱신된 패키지 — 호출자가 그대로 보관해야 다음 저장에 반영된다(B301). */
  readonly package?: WorkbookPackage;
  readonly artifacts?: readonly CommandArtifact[];
  readonly structure?: StructureOp;
}

export interface CommandContext {
  readonly workbook: Workbook;
  readonly fileName: string;
  readonly currentSheet: string;
  /** 열 때의 패키지(있으면 저장이 파트 증분 경로를 쓴다). */
  readonly package?: WorkbookPackage;
  /** 테스트에서 시각·id를 고정할 때 쓴다. */
  readonly now?: () => number;
  readonly nextId?: () => string;
}

/** 명령의 실제 지원 상태 — UI가 같을 명확하게 표시한다(B207). */
export type CommandStatus = 'supported' | 'partial' | 'unsupported';

export interface CommandSpec {
  readonly name: string;
  readonly label: string;
  readonly description: string;
  readonly params: readonly CommandParam[];
  /** 이 명령이 대상으로 하는 형식(기본 `['xlsx']`). */
  readonly formats?: readonly ('xlsx' | 'pptx' | 'docx')[];
  /** 실제 구현 상태(기본 `supported`). */
  readonly status?: CommandStatus;
  /** `partial`/`unsupported`인 이유 · 보존 정책. */
  readonly statusNote?: string;
  readonly run?: (context: CommandContext, args: Readonly<Record<string, string>>) => Promise<CommandRunResult> | CommandRunResult;
}

const SHEET_PARAM: CommandParam = {
  name: 'sheet',
  label: '시트',
  kind: 'sheet',
  placeholder: '시트 이름',
};

const CELL_PARAM: CommandParam = {
  name: 'cell',
  label: '셀 주소',
  kind: 'cell',
  placeholder: '예: B2',
  defaultValue: 'A1',
};

const RANGE_PARAM: CommandParam = {
  name: 'range',
  label: '범위',
  kind: 'range',
  placeholder: '예: A1:C3',
  defaultValue: 'A1:C3',
};

function arg(args: Readonly<Record<string, string>>, name: string, fallback = ''): string {
  const value = args[name];
  return value === undefined || value.trim() === '' ? fallback : value.trim();
}

function resolveSheet(context: CommandContext, args: Readonly<Record<string, string>>): string {
  const requested = arg(args, 'sheet');
  if (requested !== '') {
    if (findSheet(context.workbook, requested) === undefined) {
      throw new CommandInputError('no-sheet', `시트가 없습니다: ${requested}`);
    }
    return requested;
  }
  return context.currentSheet;
}

class CommandInputError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = 'CommandInputError';
    this.code = code;
  }
}

function scalarLabel(value: CellValue): unknown {
  if (isFormula(value)) {
    return { formula: value.formula, result: value.result ?? null };
  }
  return value;
}

function describeFormatProbe(probe: FormatProbe): Record<string, unknown> {
  return {
    format: probe.format,
    extension: probe.extension,
    extensionMatches: probe.extensionMatches,
    isZip: probe.isZip,
    hasContentTypes: probe.hasContentTypes,
    mainPart: probe.mainPart,
    contentType: probe.contentType,
    reason: probe.reason,
  };
}

function exportSummary(report: ExportReport): Record<string, unknown> {
  return {
    fileName: report.fileName,
    byteLength: report.byteLength,
    durationMs: report.durationMs,
    verified: report.verified,
    diffs: report.diffs.slice(0, 20),
    partNames: report.partNames,
    sharedStrings: report.sharedStrings,
    styleXfs: report.styles,
    summary: report.summary,
    probe: describeFormatProbe(report.probe),
  };
}

function buildBenchWorkbook(rows: number): Workbook {
  const data: Workbook = {
    meta: { title: `bench-${rows}`, generator: '@pkpilot0026/xlsx browser bench' },
    sheets: [
      {
        name: '벤치',
        rows: [
          ['번호', '항목', '수량', '단가', '금액'].map((value): Cell => ({ value })),
          ...Array.from({ length: rows }, (_, index) => {
            const quantity = (index % 17) + 1;
            const price = 1_000 + (index % 500);
            return [
              { value: index + 1 },
              { value: `항목 ${index + 1}` },
              { value: quantity },
              { value: price },
              { value: { formula: `C${index + 2}*D${index + 2}`, result: quantity * price } },
            ];
          }),
        ],
      },
    ],
  };
  return data;
}

export const COMMAND_SPECS: readonly CommandSpec[] = [
  {
    name: 'describe-engine',
    label: '엔진 정보',
    description: '현재 탭에서 동작하는 XLSX 엔진의 역량·의존성·오프라인 여부를 확인한다.',
    params: [],
    run: (context) => ({
      summary: '브라우저 XLSX 엔진 역량을 확인했습니다.',
      data: {
        engine: engineDescriptor(),
        workbook: workbookSummary(context.workbook),
      },
    }),
  },
  {
    name: 'list-sheets',
    label: '시트 목록',
    description: '워크북의 시트 이름·행/열 수·수식 수를 나열한다.',
    params: [],
    run: (context) => {
      const sheets = context.workbook.sheets.map((sheet, index) => ({
        index,
        name: sheet.name,
        rows: sheet.rows.length,
        columns: sheet.rows.reduce((max, row) => Math.max(max, row.length), 0),
        formulas: sheet.rows.reduce(
          (count, row) => count + row.filter((cell) => isFormula(cell.value)).length,
          0,
        ),
      }));
      return {
        summary: `시트 ${sheets.length}개를 나열했습니다.`,
        data: { sheets },
      };
    },
  },
  {
    name: 'read-cell',
    label: '셀 읽기',
    description: '지정한 셀의 값·수식·서식을 읽는다.',
    params: [SHEET_PARAM, CELL_PARAM],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const reference = arg(args, 'cell', 'A1');
      const cell = getCell(context.workbook, sheetName, reference);
      if (cell === undefined) throw new CommandInputError('no-cell', `셀이 없습니다: ${sheetName}!${reference}`);
      return {
        summary: `${sheetName}!${reference} = ${cellText(cell.value) || '(빈 셀)'}`,
        data: {
          sheet: sheetName,
          address: reference,
          value: scalarLabel(cell.value),
          text: cellText(cell.value),
          formula: isFormula(cell.value) ? cell.value.formula : null,
          style: cell.style ?? null,
        },
      };
    },
  },
  {
    name: 'write-cell',
    label: '셀 쓰기',
    description: '셀에 값 또는 수식(`=`로 시작)을 쓴다. 모델은 새 객체로 교체된다.',
    params: [
      SHEET_PARAM,
      CELL_PARAM,
      { name: 'value', label: '값/수식', kind: 'text', placeholder: '예: 42, 텍스트, =SUM(B2:B5)' },
    ],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const reference = arg(args, 'cell', 'A1');
      const input = args['value'] ?? '';
      const before = getCell(context.workbook, sheetName, reference);
      const { workbook, cell } = setCellInput(context.workbook, sheetName, reference, input);
      return {
        summary: `${sheetName}!${reference} ← ${input === '' ? '(빈 값)' : input}`,
        data: {
          sheet: sheetName,
          address: reference,
          previous: before === undefined ? null : scalarLabel(before.value),
          value: scalarLabel(cell.value),
          text: cellText(cell.value),
        },
        workbook,
      };
    },
  },
  {
    name: 'add-sheet',
    label: '시트 추가',
    description: '빈 시트를 워크북 끝에 추가한다. 실제 시트 파트를 만들고 workbook.xml·관계를 갱신한다.',
    params: [{ name: 'name', label: '시트 이름', kind: 'text', placeholder: '예: 데이터', defaultValue: '새 시트' }],
    run: (context, args) => {
      const name = arg(args, 'name', '새 시트');
      const workbook = addSheet(context.workbook, name);
      const added = workbook.sheets[workbook.sheets.length - 1]?.name ?? name;
      return {
        summary: `시트 "${added}"를 추가했습니다.`,
        data: { added, sheets: workbook.sheets.map((sheet) => sheet.name), part: 'xl/worksheets/sheetN.xml' },
        workbook,
        structure: { kind: 'add', sheet: added },
      };
    },
  },
  {
    name: 'delete-sheet',
    label: '시트 삭제',
    description: '시트와 그 시트 파트를 삭제한다. 마지막 시트는 지울 수 없다.',
    params: [SHEET_PARAM],
    run: (context, args) => {
      const target = resolveSheet(context, args);
      const workbook = removeSheet(context.workbook, target);
      return {
        summary: `시트 "${target}"를 삭제했습니다.`,
        data: { removed: target, sheets: workbook.sheets.map((sheet) => sheet.name) },
        workbook,
        structure: { kind: 'delete', sheet: target },
      };
    },
  },
  {
    name: 'duplicate-sheet',
    label: '시트 복제',
    description: '시트를 복제해 끝에 추가한다. 복제본은 원본 시트 파트 바이트를 그대로 복사한다.',
    params: [
      SHEET_PARAM,
      { name: 'name', label: '새 이름', kind: 'text', placeholder: '비우면 자동', defaultValue: '' },
    ],
    run: (context, args) => {
      const sourceName = resolveSheet(context, args);
      const source = findSheet(context.workbook, sourceName);
      if (source === undefined) throw new CommandInputError('no-sheet', `시트가 없습니다: ${sourceName}`);
      const requested = arg(args, 'name', `${sourceName} 복사본`);
      const withNew = addSheet(context.workbook, requested);
      const added = withNew.sheets[withNew.sheets.length - 1]?.name ?? requested;
      const copy = {
        ...source,
        name: added,
        rows: source.rows.map((row) => row.map((cell) => ({ ...cell }))),
        ...(source.columns === undefined ? {} : { columns: [...source.columns] }),
        ...(source.merges === undefined ? {} : { merges: [...source.merges] }),
      };
      const workbook: Workbook = {
        meta: withNew.meta,
        sheets: withNew.sheets.map((sheet, index) => (index === withNew.sheets.length - 1 ? copy : sheet)),
      };
      return {
        summary: `시트 "${sourceName}"를 "${added}"(으)로 복제했습니다.`,
        data: {
          source: sourceName,
          added,
          rows: copy.rows.length,
          merges: copy.merges ?? [],
          sheets: workbook.sheets.map((sheet) => sheet.name),
        },
        workbook,
        structure: { kind: 'duplicate', source: sourceName, sheet: added },
      };
    },
  },
  {
    name: 'rename-sheet',
    label: '시트 이름 변경',
    description: '시트 파트는 그대로 두고 workbook.xml의 시트 이름만 바꾼다.',
    params: [SHEET_PARAM, { name: 'name', label: '새 이름', kind: 'text', placeholder: '예: 정산' }],
    run: (context, args) => {
      const from = resolveSheet(context, args);
      const to = arg(args, 'name', '');
      if (to === '') throw new CommandInputError('no-name', '새 시트 이름을 입력하세요.');
      const others = context.workbook.sheets.filter((sheet) => sheet.name !== from).map((sheet) => sheet.name);
      const problem = validateSheetName(to, others);
      if (problem !== null) throw new CommandInputError('bad-name', `시트 이름을 쓸 수 없습니다: ${problem}`);
      const workbook = renameSheet(context.workbook, from, to);
      return {
        summary: `시트 "${from}" → "${to}"`,
        data: { from, to, sheets: workbook.sheets.map((sheet) => sheet.name) },
        workbook,
        structure: { kind: 'rename', from, to },
      };
    },
  },
  {
    name: 'read-range',
    label: '범위 읽기',
    description: 'A1 표기 범위의 값·수식·서식을 읽어 행렬로 돌려준다.',
    params: [SHEET_PARAM, RANGE_PARAM],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const result = readRange(context.workbook, sheetName, arg(args, 'range', 'A1'));
      return {
        summary: `${sheetName}!${result.address} · ${result.stats.cells}셀 (값 ${result.stats.filled} · 수식 ${result.stats.formulas})`,
        data: {
          sheet: result.sheet,
          address: result.address,
          stats: result.stats,
          values: result.rows.map((row) => row.map((cell) => cell.text)),
          rows: result.rows.map((row) => row.map((cell) => ({ address: cell.address, value: cell.value, text: cell.text, formula: cell.formula, style: cell.style }))),
        },
      };
    },
  },
  {
    name: 'write-range',
    label: '범위 쓰기',
    description: '줄바꿈·탭으로 구분한 값 행렬을 범위에 쓴다(수식은 `=`). 병합 슬레이브 셀은 건너뛴다.',
    params: [SHEET_PARAM, RANGE_PARAM, { name: 'values', label: '값(줄바꿈)', kind: 'text', placeholder: '10\t20\n30\t40', defaultValue: '10\t20\n30\t40' }],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const matrix = parseMatrixText(args['values'] ?? '');
      const result = writeRange(context.workbook, sheetName, arg(args, 'range', 'A1'), matrix);
      return {
        summary: `${sheetName}!${result.address} ← ${result.written}셀${result.skipped > 0 ? ` (병합 슬레이브 ${result.skipped}건 건너뜀)` : ''}`,
        data: { sheet: sheetName, address: result.address, written: result.written, skipped: result.skipped, matrix },
        workbook: result.workbook,
        warnings: result.skipped > 0 ? ['병합 영역의 슬레이브 셀은 쓰지 않았습니다(엑셀과 같은 동작).'] : [],
      };
    },
  },
  {
    name: 'clear-range',
    label: '범위 지우기',
    description: '범위의 값을 지운다. `keepStyle=true`면 서식은 남긴다.',
    params: [SHEET_PARAM, RANGE_PARAM, { name: 'keepStyle', label: '서식 유지', kind: 'values-one-of', options: ['false', 'true'], defaultValue: 'false' }],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const result = clearRange(context.workbook, sheetName, arg(args, 'range', 'A1'), {
        keepStyle: arg(args, 'keepStyle', 'false') === 'true',
      });
      return {
        summary: `${sheetName}!${result.address} · ${result.cleared}셀 지움`,
        data: { sheet: sheetName, address: result.address, cleared: result.cleared, skipped: result.skipped },
        workbook: result.workbook,
      };
    },
  },
  {
    name: 'style-range',
    label: '범위 서식',
    description: '굵게·기울임·색·채움·표시 형식·정렬을 범위에 적용한다(기존 서식에 병합).',
    params: [
      SHEET_PARAM,
      RANGE_PARAM,
      { name: 'bold', label: '굵게', kind: 'values-one-of', options: ['', 'true', 'false'], defaultValue: '' },
      { name: 'italic', label: '기울임', kind: 'values-one-of', options: ['', 'true', 'false'], defaultValue: '' },
      { name: 'color', label: '글자색', kind: 'text', placeholder: '#RRGGBB' },
      { name: 'fill', label: '채움색', kind: 'text', placeholder: '#RRGGBB' },
      { name: 'numFmt', label: '표시 형식', kind: 'text', placeholder: '예: #,##0, 0.0%' },
      { name: 'align', label: '정렬', kind: 'values-one-of', options: ['', 'left', 'center', 'right', 'general'], defaultValue: '' },
    ],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const patch: CellStylePatch = {
        ...(arg(args, 'bold', '') === '' ? {} : { bold: arg(args, 'bold', '') === 'true' }),
        ...(arg(args, 'italic', '') === '' ? {} : { italic: arg(args, 'italic', '') === 'true' }),
        ...(arg(args, 'color', '') === '' ? {} : { color: arg(args, 'color', '') }),
        ...(arg(args, 'fill', '') === '' ? {} : { fill: arg(args, 'fill', '') }),
        ...(arg(args, 'numFmt', '') === '' ? {} : { numFmt: arg(args, 'numFmt', '') }),
        ...(arg(args, 'align', '') === '' ? {} : { align: arg(args, 'align', '') as CellStylePatch['align'] }),
      };
      if (Object.keys(patch).length === 0) {
        throw new CommandInputError('no-style', '적용할 서식을 하나 이상 지정하세요.');
      }
      const result = setRangeStyle(context.workbook, sheetName, arg(args, 'range', 'A1'), patch);
      return {
        summary: `${sheetName}!${result.address} · 서식 ${result.styled}셀 적용`,
        data: { sheet: sheetName, address: result.address, styled: result.styled, patch },
        workbook: result.workbook,
      };
    },
  },
  {
    name: 'merge-cells',
    label: '셀 병합',
    description: '범위를 하나의 셀로 병합한다. 앵커 값만 남기고 슬레이브 값은 비운다.',
    params: [SHEET_PARAM, RANGE_PARAM],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const result = mergeRange(context.workbook, sheetName, arg(args, 'range', 'A1:B2'));
      return {
        summary: `${sheetName}!${result.address} 병합`,
        data: { sheet: sheetName, address: result.address, merges: result.merges },
        workbook: result.workbook,
      };
    },
  },
  {
    name: 'unmerge-cells',
    label: '병합 해제',
    description: '선택 범위와 겹치는 병합을 모두 해제한다.',
    params: [SHEET_PARAM, RANGE_PARAM],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const result = unmergeRange(context.workbook, sheetName, arg(args, 'range', 'A1:B2'));
      return {
        summary: `${sheetName}!${result.address} 병합 ${(context.workbook.sheets.find((s) => s.name === sheetName)?.merges?.length ?? 0) - result.merges.length}건 해제`,
        data: { sheet: sheetName, address: result.address, merges: result.merges },
        workbook: result.workbook,
      };
    },
  },
  {
    name: 'formula-contract',
    label: '수식 계약',
    description: '이 엔진이 수식을 어떻게 다루는지(계산 범위·캐시 보존·재계산 미지원)를 명시한다.',
    params: [],
    run: (context) => {
      const formulaCells = context.workbook.sheets.reduce(
        (count, sheet) =>
          count + sheet.rows.reduce((sum, row) => sum + row.filter((cell) => isFormula(cell.value)).length, 0),
        0,
      );
      return {
        summary: `수식 ${formulaCells}셀 · 계산 엔진은 부분집합(9개 함수) · 미지원 수식은 캐시값 보존`,
        data: {
          calculator: 'subset',
          supportedFunctions: ['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MIN', 'MAX', 'PRODUCT', 'ABS', 'ROUND'],
          supportedOperators: ['+', '-', '*', '/', '^', '%', '&', '=', '<>', '<', '>', '<=', '>='],
          references: ['A1', '$B$2', 'A1:B3'],
          unsupported: ['배열 수식', '교차 시트 참조', '휘발성 함수(NOW/TODAY/RAND)', '그 외 내장 함수 전부'],
          policy: {
            recalculate: 'partial',
            onUnsupported: 'preserve-cached-value',
            fabricateResult: false,
            note: '계산할 수 없는 수식은 기존 캐시 결과를 그대로 두고, 새 수식은 결과 없이 저장한다(Excel이 열 때 재계산).',
          },
          formulaCells,
        },
      };
    },
  },
  {
    name: 'list-objects',
    label: '객체 목록 (표·차트·개체)',
    description: '시트에 붙은 표·차트·그림·OLE·컨트롤과 조건부 서식·유효성 검사를 해석해 나열한다.',
    params: [],
    run: (context) => {
      if (context.package === undefined) {
        throw new CommandInputError('no-package', '객체 탐색은 실제 .xlsx를 열었을 때만 가능합니다(패키지 없음).');
      }
      const inventory = inspectXlsxObjects(context.package);
      return {
        summary: `객체 ${inventory.objects.length}개 · 표 ${inventory.tables.length} · 차트 ${inventory.charts.length}`,
        data: {
          counts: inventory.counts,
          tables: inventory.tables,
          charts: inventory.charts,
          objects: inventory.objects,
          supportedEdits: inventory.supportedEdits,
          unsupported: inventory.unsupported,
        },
      };
    },
  },
  {
    name: 'table-update',
    label: '표 속성 편집',
    description: '표 이름·표시 이름·머리글/합계 행·스타일을 바꾼다. 표 파트만 고치고 시트는 건드리지 않는다.',
    status: 'partial',
    statusNote: '열 구조(추가·삭제)와 범위 크기 변경은 지원하지 않는다 — 표 정의를 깨지 않기 위해서다.',
    params: [
      {
        name: 'table',
        label: '표(파트 또는 이름)',
        kind: 'text',
        placeholder: '예: Table1 또는 xl/tables/table1.xml',
      },
      { name: 'name', label: '새 이름', kind: 'text', placeholder: '비우면 유지' },
      { name: 'headerRowCount', label: '머리글 행', kind: 'values-one-of', options: ['', '0', '1'], defaultValue: '' },
      { name: 'totalsRowCount', label: '합계 행', kind: 'values-one-of', options: ['', '0', '1'], defaultValue: '' },
      { name: 'styleName', label: '표 스타일', kind: 'text', placeholder: '예: TableStyleMedium2' },
    ],
    run: (context, args) => {
      if (context.package === undefined) {
        throw new CommandInputError('no-package', '표 편집은 실제 .xlsx를 열었을 때만 가능합니다(패키지 없음).');
      }
      const selector = arg(args, 'table', '');
      if (selector === '') throw new CommandInputError('no-table', '표를 지정하세요(이름 또는 파트).');
      const table = listTables(context.package).find(
        (candidate) => candidate.name === selector || candidate.displayName === selector || candidate.partName === selector,
      );
      if (table === undefined) throw new CommandInputError('no-table', `표를 찾을 수 없습니다: ${selector}`);
      const numberFlag = (key: string): number | undefined => {
        const value = arg(args, key, '');
        if (value === '') return undefined;
        const parsed = Number(value);
        if (parsed !== 0 && parsed !== 1) throw new CommandInputError('bad-flag', `${key}는 0 또는 1이어야 합니다.`);
        return parsed;
      };
      const headerRowCount = numberFlag('headerRowCount');
      const totalsRowCount = numberFlag('totalsRowCount');
      const result = updateTable(context.package, table.partName, {
        ...(arg(args, 'name', '') === '' ? {} : { name: arg(args, 'name', '') }),
        ...(arg(args, 'styleName', '') === '' ? {} : { styleName: arg(args, 'styleName', '') }),
        ...(headerRowCount === undefined ? {} : { headerRowCount }),
        ...(totalsRowCount === undefined ? {} : { totalsRowCount }),
      });
      return {
        summary: `표 ${result.before.displayName} → ${result.after.displayName} · ${result.after.ref}${result.after.totalsRowCount > 0 ? ' · 합계 행' : ''}`,
        data: { before: result.before, after: result.after },
        package: result.pkg,
      };
    },
  },
  {
    name: 'chart-title',
    label: '차트 제목 편집',
    description: '차트 XML의 제목만 바꾼다(종류·시리즈·축은 그대로).',
    status: 'partial',
    statusNote: '지원 범위는 제목뿐이다 — 차트 종류·축·데이터 레이블·시리즈 값은 미지원(파트 보존).',
    params: [
      {
        name: 'chart',
        label: '차트(파트 또는 제목)',
        kind: 'text',
        placeholder: '예: xl/charts/chart1.xml',
      },
      { name: 'title', label: '새 제목', kind: 'text' },
    ],
    run: (context, args) => {
      if (context.package === undefined) {
        throw new CommandInputError('no-package', '차트 편집은 실제 .xlsx를 열었을 때만 가능합니다(패키지 없음).');
      }
      const selector = arg(args, 'chart', '');
      const charts = listCharts(context.package);
      const chart = charts.find(
        (candidate) => candidate.partName === selector || candidate.title === selector || (selector === '' && charts.length === 1),
      );
      if (chart === undefined) throw new CommandInputError('no-chart', `차트를 찾을 수 없습니다: ${selector || '(지정 없음)'}`);
      const title = arg(args, 'title', '');
      if (title === '') throw new CommandInputError('empty-title', '새 제목을 입력하세요.');
      const result = setChartTitle(context.package, chart.partName, title);
      return {
        summary: `차트 제목 ${result.before === null ? '(없음)' : `"${result.before}"`} → "${result.after}"`,
        data: { chart: chart.partName, before: result.before, after: result.after },
        package: result.pkg,
      };
    },
  },
  {
    name: 'edit-chart',
    label: '차트 편집(범위 밖)',
    description: '차트 종류·축·시리즈 값 편집은 이 엔진이 지원하지 않는다.',
    status: 'unsupported',
    statusNote: '제목은 `chart-title` 명령으로 바꿀 수 있다. 종류·축·데이터 레이블·시리즈 값은 파트 보존만.',
    params: [],
  },
  {
    name: 'conditional-format',
    label: '조건부 서식 (보존)',
    description: '조건부 서식은 모델링하지 않고 원본 XML 그대로 보존한다(B302).',
    status: 'partial',
    statusNote: '조회·보존은 되지만 규칙 추가·편집 API는 없다 — 시트를 다시 써도 원본 규칙·extLst가 유지된다.',
    params: [],
    run: (context) => {
      if (context.package === undefined) {
        throw new CommandInputError('no-package', '조건부 서식 조회는 실제 .xlsx를 열었을 때만 가능합니다.');
      }
      const inventory = inspectXlsxObjects(context.package);
      return {
        summary: `조건부 서식 ${inventory.counts['conditionalFormatting'] ?? 0}블록 · 데이터 유효성 ${inventory.counts['dataValidation'] ?? 0}개 — 저장 시 원본 유지`,
        data: {
          counts: inventory.counts,
          objects: inventory.objects.filter(
            (entry) => entry.kind === 'conditionalFormatting' || entry.kind === 'dataValidation',
          ),
        },
      };
    },
  },
  {
    name: 'list-cells',
    label: '셀 목록',
    description: '시트에서 값이나 서식이 있는 셀을 나열한다(최대 200개).',
    params: [SHEET_PARAM],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const sheet = findSheet(context.workbook, sheetName);
      if (sheet === undefined) throw new CommandInputError('no-sheet', `시트가 없습니다: ${sheetName}`);
      const cells = listCells(sheet);
      return {
        summary: `${sheetName}: 값/서식이 있는 셀 ${cells.length}개`,
        data: {
          sheet: sheetName,
          total: cells.length,
          cells: cells.slice(0, 200).map((entry) => ({
            address: entry.address,
            value: scalarLabel(entry.cell.value),
            style: entry.cell.style ?? null,
          })),
        },
      };
    },
  },
  {
    name: 'evaluate-formula',
    label: '수식 계산',
    description: '수식식을 현재 시트 기준으로 계산한다(부분집합: SUM/AVERAGE/사칙연산 등).',
    status: 'partial',
    statusNote: '계산 엔진은 9개 함수 부분집합이다. 미지원 수식은 기존 캐시 값을 건드리지 않는다.',
    params: [
      SHEET_PARAM,
      { name: 'formula', label: '수식', kind: 'text', placeholder: '예: =SUM(B2:B5)', defaultValue: '=SUM(B2:B5)' },
    ],
    run: (context, args) => {
      const sheetName = resolveSheet(context, args);
      const sheet = findSheet(context.workbook, sheetName);
      if (sheet === undefined) throw new CommandInputError('no-sheet', `시트가 없습니다: ${sheetName}`);
      const formula = arg(args, 'formula', '');
      if (formula === '') throw new CommandInputError('no-formula', '수식을 입력하세요.');
      const result = evaluateFormula(formula, createSheetContext(sheet));
      return {
        summary: result.ok
          ? `= ${String(result.value)}`
          : `계산할 수 없습니다 (${result.error ?? 'error'}): ${result.message ?? ''}`,
        data: { sheet: sheetName, formula, ok: result.ok, value: result.value, error: result.error ?? null },
        warnings: result.ok ? [] : ['지원하지 않는 수식은 저장 시 기존 캐시 결과를 유지합니다.'],
      };
    },
  },
  {
    name: 'probe-package',
    label: '형식/패키지 검증',
    description: '현재 모델을 실제 XLSX로 직렬화해 ZIP/OPC 내부 구조를 검증한다(파일 저장 없음).',
    params: [],
    run: (context) => {
      const written = writeXlsxParts(context.workbook);
      const probe = probeFormat(written.bytes, 'probe.xlsx');
      return {
        summary: `${probe.format.toUpperCase()} · ${probe.mainPart ?? '주 파트 없음'} · 파트 ${written.partNames.length}개 · ${written.bytes.byteLength.toLocaleString()} bytes`,
        data: {
          probe: describeFormatProbe(probe),
          partNames: written.partNames,
          byteLength: written.bytes.byteLength,
          sharedStrings: written.sharedStrings,
          styleXfs: written.styles,
        },
      };
    },
  },
  {
    name: 'export-xlsx',
    label: 'XLSX 내보내기',
    description:
      '`.xlsx` 바이트를 만들고 재개방 검증까지 수행한다. 원본 패키지가 있으면 바뀐 파트만 다시 쓴다.',
    params: [],
    run: async (context) => {
      if (context.package !== undefined) {
        const report = await exportWorkbookPackage(context.package, context.workbook, { fileName: context.fileName });
        return {
          summary: `"${report.fileName}" ${report.byteLength.toLocaleString()} bytes · 재개방 검증 ${
            report.verified ? '통과' : `차이 ${report.diffs.length}건`
          } · 파트 보존 ${report.preservedSheetParts.length} · 다시 씀 ${report.rewrittenParts.length} · ${report.durationMs} ms`,
          data: {
            fileName: report.fileName,
            byteLength: report.byteLength,
            durationMs: report.durationMs,
            verified: report.verified,
            diffs: report.diffs.slice(0, 20),
            partNames: report.partNames,
            summary: report.summary,
            probe: describeFormatProbe(report.probe),
            preservedSheetParts: report.preservedSheetParts,
            rewrittenParts: report.rewrittenParts,
            createdParts: report.createdParts,
            removedParts: report.removedParts,
            stylesPatched: report.stylesPatched,
            styleAddedXfs: report.styleAddedXfs,
            verification: report.verification,
          },
          warnings: report.warnings,
          artifacts: [
            {
              fileName: report.fileName,
              bytes: report.bytes,
              mediaType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            },
          ],
        };
      }
      const report = await exportWorkbook(context.workbook, { fileName: context.fileName });
      return {
        summary: `"${report.fileName}" ${report.byteLength.toLocaleString()} bytes · 재개방 검증 ${
          report.verified ? '통과' : `차이 ${report.diffs.length}건`
        } · ${report.durationMs} ms`,
        data: exportSummary(report),
        warnings: report.warnings,
        artifacts: [
          {
            fileName: report.fileName,
            bytes: report.bytes,
            mediaType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          },
        ],
      };
    },
  },
  {
    name: 'bench-write-read',
    label: '대량 왕복 벤치',
    description: '지정한 행 수만큼 셀을 만들어 쓰기·읽기 시간과 무손실 여부를 잰다.',
    params: [
      { name: 'rows', label: '행 수', kind: 'number', placeholder: '1000', defaultValue: '1000' },
    ],
    run: async (context, args) => {
      const requested = Number(arg(args, 'rows', '1000'));
      const rows = Number.isFinite(requested) ? Math.min(Math.max(Math.trunc(requested), 1), 20_000) : 1_000;
      const bench = buildBenchWorkbook(rows);
      const startedWrite = nowOf(context);
      const written = writeXlsxParts(bench);
      const writeMs = nowOf(context) - startedWrite;
      const startedRead = nowOf(context);
      const parsed = await readXlsxBrowser(written.bytes);
      const readMs = nowOf(context) - startedRead;
      return {
        summary: `${rows.toLocaleString()}행 · 쓰기 ${writeMs} ms · 읽기 ${readMs} ms · ${written.bytes.byteLength.toLocaleString()} bytes`,
        data: {
          rows,
          writeMs,
          readMs,
          byteLength: written.bytes.byteLength,
          sheetNames: parsed.sheets.map((sheet) => sheet.name),
          parsedRows: parsed.sheets[0]?.rows.length ?? 0,
        },
      };
    },
  },
];

function nowOf(context: CommandContext): number {
  return context.now === undefined ? Date.now() : context.now();
}

let fallbackCounter = 0;

function defaultId(): string {
  fallbackCounter += 1;
  return `cmd-${Date.now().toString(36)}-${fallbackCounter}`;
}

function cloneData(data: Record<string, unknown>): Record<string, unknown> {
  // 표시용으로 안전하게 직렬화되는지 확인한다(순환 참조·바이트 배열 방지).
  try {
    return JSON.parse(JSON.stringify(data)) as Record<string, unknown>;
  } catch {
    return { note: '출력이 너무 크거나 직렬화할 수 없습니다.' };
  }
}

export function findCommand(name: string): CommandSpec | undefined {
  return COMMAND_SPECS.find((spec) => spec.name === name);
}

/** 명령을 실행하고 결과를 정규화한다(예외도 `CommandResult`로). */
export async function runCommand(
  name: string,
  args: Readonly<Record<string, string>>,
  context: CommandContext,
): Promise<CommandOutcome> {
  const spec = findCommand(name);
  const startedAtMs = nowOf(context);
  const startedAt = new Date(startedAtMs).toISOString();
  const id = context.nextId === undefined ? defaultId() : context.nextId();

  if (spec === undefined) {
    const finishedAtMs = nowOf(context);
    return {
      artifacts: [],
      result: {
        id,
        command: name,
        label: name,
        status: 'error',
        startedAt,
        finishedAt: new Date(finishedAtMs).toISOString(),
        durationMs: finishedAtMs - startedAtMs,
        summary: `알 수 없는 명령입니다: ${name}`,
        data: {},
        warnings: [],
        error: { code: 'unknown-command', message: `알 수 없는 명령입니다: ${name}` },
      },
    };
  }

  try {
    if (spec.run === undefined) {
      throw new CommandInputError('unsupported', `${spec.label}은 이 형식에서 지원하지 않습니다. ${spec.statusNote ?? ''}`.trim());
    }
    const outcome = await spec.run(context, args);
    const finishedAtMs = nowOf(context);
    return {
      artifacts: outcome.artifacts ?? [],
      ...(outcome.workbook === undefined ? {} : { workbook: outcome.workbook }),
      ...(outcome.package === undefined ? {} : { package: outcome.package }),
      ...(outcome.structure === undefined ? {} : { structure: outcome.structure }),
      result: {
        id,
        command: spec.name,
        label: spec.label,
        status: 'ok',
        startedAt,
        finishedAt: new Date(finishedAtMs).toISOString(),
        durationMs: finishedAtMs - startedAtMs,
        summary: outcome.summary,
        data: cloneData(outcome.data),
        warnings: outcome.warnings ?? [],
      },
    };
  } catch (cause) {
    const finishedAtMs = nowOf(context);
    const inputError = cause instanceof CommandInputError;
    const rangeError = cause instanceof RangeInputError;
    const objectError = cause instanceof XlsxObjectError;
    const message = cause instanceof Error ? cause.message : String(cause);
    const code = inputError
      ? (cause as CommandInputError).code
      : rangeError
        ? (cause as RangeInputError).code
        : objectError
          ? (cause as XlsxObjectError).code
        : cause instanceof Error
          ? cause.name
          : 'command-failed';
    return {
      artifacts: [],
      result: {
        id,
        command: spec.name,
        label: spec.label,
        status: 'error',
        startedAt,
        finishedAt: new Date(finishedAtMs).toISOString(),
        durationMs: finishedAtMs - startedAtMs,
        summary: `${spec.label} 실패: ${message}`,
        data: {},
        warnings: [],
        error: { code, message },
      },
    };
  }
}

/** 결과 요약 한 줄(이력 목록용). */
export function resultLine(result: CommandResult): string {
  return `${result.status === 'ok' ? '✓' : '✗'} ${result.label} · ${result.durationMs}ms · ${result.summary}`;
}
