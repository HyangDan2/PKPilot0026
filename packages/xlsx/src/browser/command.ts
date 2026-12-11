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

import { findSheet, getCell, listCells, setCellInput, addSheet } from './edit.js';
import { engineDescriptor, exportWorkbook } from './engine.js';
import type { ExportReport } from './engine.js';
import { createSheetContext, evaluateFormula } from './formula.js';
import { readXlsxBrowser } from './reader.js';
import { writeXlsxParts } from './writer.js';
import { probeFormat } from './detect.js';
import type { FormatProbe } from './detect.js';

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
}

export interface CommandParam {
  readonly name: string;
  readonly label: string;
  readonly kind: 'text' | 'cell' | 'sheet' | 'number';
  readonly placeholder?: string;
  readonly defaultValue?: string;
}

export interface CommandRunResult {
  readonly summary: string;
  readonly data: Record<string, unknown>;
  readonly warnings?: readonly string[];
  readonly workbook?: Workbook;
  readonly artifacts?: readonly CommandArtifact[];
}

export interface CommandContext {
  readonly workbook: Workbook;
  readonly fileName: string;
  readonly currentSheet: string;
  /** 테스트에서 시각·id를 고정할 때 쓴다. */
  readonly now?: () => number;
  readonly nextId?: () => string;
}

export interface CommandSpec {
  readonly name: string;
  readonly label: string;
  readonly description: string;
  readonly params: readonly CommandParam[];
  readonly run: (context: CommandContext, args: Readonly<Record<string, string>>) => Promise<CommandRunResult> | CommandRunResult;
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
    description: '빈 시트를 워크북 끝에 추가한다.',
    params: [{ name: 'name', label: '시트 이름', kind: 'text', placeholder: '예: 데이터', defaultValue: '새 시트' }],
    run: (context, args) => {
      const name = arg(args, 'name', '새 시트');
      const workbook = addSheet(context.workbook, name);
      const added = workbook.sheets[workbook.sheets.length - 1]?.name ?? name;
      return {
        summary: `시트 "${added}"를 추가했습니다.`,
        data: { added, sheets: workbook.sheets.map((sheet) => sheet.name) },
        workbook,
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
    description: '`.xlsx` 바이트를 만들고 재개방 검증까지 수행한다. 검증에 실패하면 다운로드하지 않는다.',
    params: [],
    run: async (context) => {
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
    const outcome = await spec.run(context, args);
    const finishedAtMs = nowOf(context);
    return {
      artifacts: outcome.artifacts ?? [],
      ...(outcome.workbook === undefined ? {} : { workbook: outcome.workbook }),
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
    const message = cause instanceof Error ? cause.message : String(cause);
    const code = inputError ? (cause as CommandInputError).code : cause instanceof Error ? cause.name : 'command-failed';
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
