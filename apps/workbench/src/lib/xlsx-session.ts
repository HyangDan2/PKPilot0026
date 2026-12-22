/**
 * XLSX 계약 세션 어댑터 — R1.1 D-1 (Workbench 직접 모델 호출 → `XlsxDocument.execute` 경유).
 *
 * Workbench의 XLSX 편집 명령(명령 패널·배치 패널·빠른 동작)을 **등록된 계약 함수**
 * (`xlsx.*` 20함수)의 요청으로 옮긴다. 이 모듈은 순수 매핑만 맡는다:
 *  - 명령 이름 + 인자 → 계약 함수 op 목록 (`mapXlsxCommand`)
 *  - 셀 입력 텍스트 → 계약 `CellValue` (`xlsxCellValueFromInput`)
 *  - 시트 복제 → 계약 함수 조합(트랜잭션 1 Undo 단위)
 * 실제 실행·상태 동기화(`XlsxDocument.execute`·`sync`)는 `App.tsx`가 맡는다.
 *
 * 직접 모델 편집 함수(`setCellInput`·`addSheet`·`setRangeStyle`… )는 여기서 import하지 않는다 —
 * 입력 문자열 해석(`parseCellInput`·`parseMatrixText`)·주소 계산만 읽기 도구로 쓴다.
 */
import type {
  CellValue as ContractCellValue,
  HistoryOptions,
} from '@pkpilot0026/contracts';
import {
  cellAddress,
  parseCellInput,
  parseMatrixText,
  parseRange,
} from '@pkpilot0026/xlsx';
import type { CellScalar, CellStylePatch, Sheet, Workbook } from '@pkpilot0026/xlsx';
import type { XlsxDocument } from '@pkpilot0026/xlsx/session';

export interface XlsxOp {
  readonly functionId: string;
  readonly request: unknown;
}

export interface XlsxPlanDescription {
  readonly summary: string;
  readonly data: Record<string, unknown>;
  readonly warnings?: readonly string[];
}

export interface XlsxCommandPlan {
  readonly ops: readonly XlsxOp[];
  /** 히스토리 라벨(예: "셀 값 변경"). */
  readonly label: string;
  /** 선택적 Stable Object Reference — 병합 체인·보고용. */
  readonly targetRef: string;
  /** 시트 구조가 바뀌는 명령인가(시트 인덱스 보정용). */
  readonly changesStructure?: boolean;
  readonly describe: (values: readonly unknown[]) => XlsxPlanDescription;
}

export interface XlsxPlanOutcome {
  readonly ok: boolean;
  readonly values: readonly unknown[];
  readonly changedParts: readonly string[];
  readonly undoPointCreated?: boolean;
  readonly error?: { readonly code: string; readonly message: string };
}

/* ── 값 변환 ──────────────────────────────────────────────────────── */

/** 입력 문자열(`=` 수식 포함) → 계약 `CellValue`(태그드). `setCellInput`의 파싱 규칙 그대로다. */
export function xlsxCellValueFromInput(input: string): ContractCellValue {
  const parsed = parseCellInput(input);
  if (parsed === null) return { kind: 'empty' };
  if (typeof parsed === 'string') return { kind: 'string', value: parsed };
  if (typeof parsed === 'number') return { kind: 'number', value: parsed };
  if (typeof parsed === 'boolean') return { kind: 'boolean', value: parsed };
  const formula = parsed.formula;
  return { kind: 'formula', formula, ...(parsed.result === undefined || parsed.result === null ? {} : { result: taggedScalar(parsed.result) }) };
}

function taggedScalar(value: CellScalar): ContractCellValue {
  if (value === null) return { kind: 'empty' };
  if (typeof value === 'string') return { kind: 'string', value };
  if (typeof value === 'number') return { kind: 'number', value };
  return { kind: 'boolean', value };
}

/** 모델 셀 값 → 계약 `CellValue`(태그드). */
export function xlsxCellValueFromModel(value: unknown): ContractCellValue {
  if (value === null || value === undefined) return { kind: 'empty' };
  if (typeof value === 'string') return { kind: 'string', value };
  if (typeof value === 'number') return { kind: 'number', value };
  if (typeof value === 'boolean') return { kind: 'boolean', value };
  const formula = (value as { formula?: unknown }).formula;
  if (typeof formula === 'string') {
    const result = (value as { result?: CellScalar }).result;
    return {
      kind: 'formula',
      formula,
      ...(result === undefined || result === null ? {} : { result: taggedScalar(result) }),
    };
  }
  return { kind: 'empty' };
}

export function xlsxCellTargetRef(sheet: string, address: string): string {
  return `xlsx:${sheet}!${address.toUpperCase()}`;
}

function arg(args: Readonly<Record<string, string>>, name: string, fallback = ''): string {
  const value = args[name];
  return value === undefined || value.trim() === '' ? fallback : value.trim();
}

function resolveSheetName(model: Workbook, args: Readonly<Record<string, string>>, currentSheet: string): string {
  const requested = arg(args, 'sheet');
  if (requested !== '') {
    if (!model.sheets.some((sheet) => sheet.name === requested)) {
      throw new Error(`시트가 없습니다: ${requested}`);
    }
    return requested;
  }
  return currentSheet;
}

/* ── 시트 복제 — 계약 함수 조합(트랜잭션 1 Undo 단위) ─────────────── */

/** `nextSheetName`과 같은 결정적 이름 규칙(빈 이름·중복 → 자동 번호, 금지 문자 정리, 31자 절단). */
export function predictSheetName(model: Workbook, requestedName: string): string {
  const base = requestedName.trim() === '' ? 'Sheet' : requestedName.trim().replace(/[[\]:*?/\\']/g, ' ').trim();
  const safeBase = base === '' ? 'Sheet' : base;
  let name = safeBase.slice(0, 31);
  let counter = 2;
  while (model.sheets.some((sheet) => sheet.name.toLowerCase() === name.toLowerCase())) {
    const suffix = String(counter);
    name = `${safeBase.slice(0, Math.max(1, 31 - suffix.length))}${suffix}`;
    counter += 1;
  }
  return name;
}

/** 스타일이 같은 가로 연속 셀을 한 범위로 묶는다(계약 `xlsx.range.style` 연산 수 절약). */
function styleRangeOps(sheet: Sheet, targetSheet: string, lastRow: number, lastColumn: number): XlsxOp[] {
  const ops: XlsxOp[] = [];
  for (let row = 0; row <= lastRow; row += 1) {
    const cells = sheet.rows[row] ?? [];
    let column = 0;
    while (column <= lastColumn) {
      const style = cells[column]?.style;
      if (style === undefined) {
        column += 1;
        continue;
      }
      const key = JSON.stringify(style);
      let end = column;
      while (end + 1 <= lastColumn) {
        const nextStyle = cells[end + 1]?.style;
        if (nextStyle === undefined || JSON.stringify(nextStyle) !== key) break;
        end += 1;
      }
      ops.push({
        functionId: 'xlsx.range.style',
        request: {
          sheet: targetSheet,
          range: `${cellAddress(row, column)}:${cellAddress(row, end)}`,
          style: { ...style } satisfies CellStylePatch,
        },
      });
      column = end + 1;
    }
  }
  return ops;
}

/**
 * 시트 복제를 계약 함수 op 목록으로 만든다: `xlsx.sheet.add` + `xlsx.range.set`(값·수식) +
 * `xlsx.range.style`(서식) + `xlsx.range.merge`(병합). 계약에 전용 duplicate 함수가 없어
 * 같은 결과를 등록 함수 조합으로 낸다(트랜잭션 하나 = Undo 1단계).
 * 한계: 셀 메모·열 너비·틀 고정은 계약 함수 범위 밖이라 복제하지 않는다(R1.2 후보).
 */
export function duplicateSheetOperations(model: Workbook, sourceName: string, requestedName: string): XlsxOp[] {
  const source = model.sheets.find((sheet) => sheet.name === sourceName);
  if (source === undefined) throw new Error(`시트가 없습니다: ${sourceName}`);
  const newName = predictSheetName(model, requestedName);
  const ops: XlsxOp[] = [{ functionId: 'xlsx.sheet.add', request: { name: newName } }];

  let lastRow = -1;
  let lastColumn = -1;
  source.rows.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (cell.value === null && cell.style === undefined) return;
      lastRow = Math.max(lastRow, rowIndex);
      lastColumn = Math.max(lastColumn, columnIndex);
    });
  });
  if (lastRow >= 0 && lastColumn >= 0) {
    const values: ContractCellValue[][] = [];
    for (let row = 0; row <= lastRow; row += 1) {
      const line: ContractCellValue[] = [];
      for (let column = 0; column <= lastColumn; column += 1) {
        const cell = source.rows[row]?.[column];
        line.push(xlsxCellValueFromModel(cell?.value ?? null));
      }
      values.push(line);
    }
    const range = `${cellAddress(0, 0)}:${cellAddress(lastRow, lastColumn)}`;
    ops.push({ functionId: 'xlsx.range.set', request: { sheet: newName, range, values } });
    ops.push(...styleRangeOps(source, newName, lastRow, lastColumn));
    for (const merge of source.merges ?? []) {
      ops.push({ functionId: 'xlsx.range.merge', request: { sheet: newName, range: merge } });
    }
  }
  return ops;
}

/* ── R1.2 Contract v1.2.0 — rename 참조 재작성 · styles.compact 피드백 ── */

/** `xlsx.sheet.rename`의 선택 출력 `rewritten` (참조 재작성 보고). */
export interface SheetRenameRewritten {
  readonly formulaCells: number;
  readonly definedNames: number;
  readonly charts: number;
  readonly conditionalAndValidation: number;
  readonly hyperlinks: number;
  readonly total: number;
  readonly parts: readonly string[];
  readonly skippedExternal: number;
  readonly outOfScope: {
    readonly total: number;
    readonly parts: readonly string[];
    readonly kinds: readonly string[];
  };
}

export interface SheetRenameValue {
  readonly from?: string;
  readonly sheet?: string;
  readonly sheets?: unknown;
  readonly rewritten?: SheetRenameRewritten;
}

/** `ExecutionResult.meta.unsupported` 항목 가운데 화면이 읽는 필드. */
export interface UnsupportedReportLike {
  readonly feature: string;
  readonly action?: string;
  readonly detail?: string;
}

export interface SheetRenameFeedback {
  readonly text: string;
  /** 재작성하지 못한 참조가 남았다(범위 밖 — 보존하고 경고). */
  readonly warn: boolean;
}

/**
 * `xlsx.sheet.rename` 결과 → 사용자 피드백 문장.
 *
 * `rewritten`(실제 재작성 건수)와 `meta.unsupported`의 `sheet.formulaReference`(범위 밖 참조
 * 보존 경고)를 모두 읽어, 몇 건을 재작성했고 무엇이 미지원으로 남았는지 그대로 알린다.
 */
export function describeSheetRename(
  from: string,
  to: string,
  value: SheetRenameValue,
  unsupported: readonly UnsupportedReportLike[] = [],
): SheetRenameFeedback {
  const actualFrom = value.from ?? from;
  const actualTo = value.sheet ?? to;
  const rewritten = value.rewritten;
  const details: string[] = [];
  let warn = false;
  if (rewritten !== undefined) {
    if (rewritten.total > 0) {
      const kinds: string[] = [];
      if (rewritten.formulaCells > 0) kinds.push(`수식 ${rewritten.formulaCells}`);
      if (rewritten.definedNames > 0) kinds.push(`정의된 이름 ${rewritten.definedNames}`);
      if (rewritten.charts > 0) kinds.push(`차트 ${rewritten.charts}`);
      if (rewritten.conditionalAndValidation > 0) kinds.push(`조건부 서식·유효성 ${rewritten.conditionalAndValidation}`);
      if (rewritten.hyperlinks > 0) kinds.push(`하이퍼링크 ${rewritten.hyperlinks}`);
      details.push(`참조 ${rewritten.total}건 재작성${kinds.length > 0 ? ` (${kinds.join(', ')})` : ''}`);
    }
    if (rewritten.skippedExternal > 0) {
      details.push(`외부 참조 ${rewritten.skippedExternal}건 건너뜀`);
    }
    if (rewritten.outOfScope.total > 0) {
      warn = true;
      const kinds = rewritten.outOfScope.kinds.length > 0 ? rewritten.outOfScope.kinds.join(', ') : '기타';
      details.push(`미지원 — 범위 밖 참조 ${rewritten.outOfScope.total}건 보존 (${kinds})`);
    }
  }
  if (!warn) {
    const report = unsupported.find((entry) => entry.feature === 'sheet.formulaReference');
    if (report !== undefined) {
      warn = true;
      details.push(`미지원 — ${report.detail ?? '시트 참조를 일부 재작성하지 못했습니다'}`);
    }
  }
  return {
    text: `시트 "${actualFrom}" → "${actualTo}"${details.length > 0 ? ` · ${details.join(' · ')}` : ''}`,
    warn,
  };
}

/** `xlsx.styles.compact` 결과 값. */
export interface StylesCompactValue {
  readonly before: number;
  readonly after: number;
  readonly removed: number;
  readonly kept: number;
  readonly remappedCells: number;
  readonly remappedParts: readonly string[];
  readonly changedParts: readonly string[];
}

/**
 * `xlsx.styles.compact` 결과 → 상태 표시 문장.
 *
 * 엔진 값 그대로 `before`·`after`·`removed`·`kept`를 읽는다. `kept`는 정리 뒤 남은 cellXfs 수
 * (기본 서식 xf 0은 `s` 없는 셀의 암묵 기본 서식이라 참조 여부와 관계없이 항상 포함된다).
 * `removed === 0`이면 엔진이 No-op(원문 바이트·리비전 불변)이므로 남은 cellXfs 수만 알린다.
 */
export function describeStylesCompact(value: StylesCompactValue): string {
  if (value.removed === 0) {
    return `스타일 정리 — 미사용 스타일 없음 (cellXfs ${value.kept}개 유지)`;
  }
  const changedParts = value.changedParts.length > 0 ? value.changedParts.length : 1 + value.remappedParts.length;
  return `스타일 정리 — cellXfs ${value.before} → ${value.after} (미사용 ${value.removed}개 제거 · ${value.kept}개 유지 · 셀 ${value.remappedCells}개 재매핑 · 파트 ${changedParts}개 갱신)`;
}

/* ── 명령 이름 → 계약 함수 매핑 ───────────────────────────────────── */

/**
 * 명령 패널·배치 패널의 XLSX 명령 이름 + 인자 → 계약 함수 op 계획.
 * `null`이면 계약 함수로 옮기지 않는 명령(읽기 전용·벤치·패키지 파트 편집) — 호출자는 기존
 * `runCommand` 경로를 쓴다.
 */
export function mapXlsxCommand(
  name: string,
  args: Readonly<Record<string, string>>,
  model: Workbook,
  currentSheet: string,
): XlsxCommandPlan | null {
  switch (name) {
    case 'write-cell': {
      const sheet = resolveSheetName(model, args, currentSheet);
      const cell = arg(args, 'cell', 'A1');
      const input = args['value'] ?? '';
      const address = cell.toUpperCase();
      return {
        ops: [{ functionId: 'xlsx.cell.set', request: { sheet, address: cell, value: xlsxCellValueFromInput(input) } }],
        label: '셀 값 변경',
        targetRef: xlsxCellTargetRef(sheet, address),
        describe: () => ({
          summary: `${sheet}!${cell} ← ${input === '' ? '(빈 값)' : input}`,
          data: { sheet, address, input },
        }),
      };
    }
    case 'write-range': {
      const sheet = resolveSheetName(model, args, currentSheet);
      const rangeText = arg(args, 'range', 'A1');
      const matrix = parseMatrixText(args['values'] ?? '');
      if (matrix.length === 0 || matrix.every((row) => row.length === 0)) {
        throw new Error('쓸 값이 없습니다.');
      }
      const parsed = parseRange(rangeText);
      const rows = matrix.length;
      const cols = matrix.reduce((max, row) => Math.max(max, row.length), 0);
      const single =
        parsed.from.row === parsed.to.row && parsed.from.column === parsed.to.column;
      let to = parsed.to;
      if (single && (rows > 1 || cols > 1)) {
        to = { row: parsed.from.row + rows - 1, column: parsed.from.column + cols - 1 };
      }
      const rangeRows = to.row - parsed.from.row + 1;
      const rangeColumns = to.column - parsed.from.column + 1;
      if (rows > rangeRows || cols > rangeColumns) {
        throw new Error(`값 행렬(${rows}×${cols})이 범위(${rangeRows}×${rangeColumns})보다 큽니다.`);
      }
      const sourceSheet = model.sheets.find((sheetItem) => sheetItem.name === sheet);
      const values: ContractCellValue[][] = [];
      for (let rowOffset = 0; rowOffset < rows; rowOffset += 1) {
        const valueRow = matrix[rowOffset] ?? [];
        const line: ContractCellValue[] = [];
        for (let columnOffset = 0; columnOffset < cols; columnOffset += 1) {
          const text = columnOffset < valueRow.length ? valueRow[columnOffset] : undefined;
          if (text !== undefined) line.push(xlsxCellValueFromInput(text));
          else {
            // 짧은 행의 빈 자리는 기존 값으로 채워 건드리지 않는다(기존 writeRange와 같은 결과).
            const existing = sourceSheet?.rows[parsed.from.row + rowOffset]?.[parsed.from.column + columnOffset];
            line.push(xlsxCellValueFromModel(existing?.value ?? null));
          }
        }
        values.push(line);
      }
      const target = `${cellAddress(parsed.from.row, parsed.from.column)}:${cellAddress(parsed.from.row + rows - 1, parsed.from.column + cols - 1)}`;
      return {
        ops: [{ functionId: 'xlsx.range.set', request: { sheet, range: target, values } }],
        label: '범위 값 설정',
        targetRef: `xlsx:${sheet}!${target}`,
        describe: (results) => {
          const value = (results[0] ?? {}) as { sheet?: string; range?: string; cells?: number; skipped?: number };
          const skipped = value.skipped ?? 0;
          return {
            summary: `${value.sheet ?? sheet}!${value.range ?? target} ← ${value.cells ?? 0}셀${skipped > 0 ? ` (병합 슬레이브 ${skipped}건 건너뜀)` : ''}`,
            data: { sheet, address: value.range ?? target, written: value.cells ?? 0, skipped, matrix },
            warnings: skipped > 0 ? ['병합 영역의 슬레이브 셀은 쓰지 않았습니다(엑셀과 같은 동작).'] : [],
          };
        },
      };
    }
    case 'clear-range': {
      const sheet = resolveSheetName(model, args, currentSheet);
      const rangeText = arg(args, 'range', 'A1');
      const what = arg(args, 'keepStyle', 'false') === 'true' ? 'contents' : 'all';
      return {
        ops: [{ functionId: 'xlsx.range.clear', request: { sheet, range: rangeText, what } }],
        label: '범위 지우기',
        targetRef: `xlsx:${sheet}!${rangeText.toUpperCase()}`,
        describe: (results) => {
          const value = (results[0] ?? {}) as { sheet?: string; range?: string; cells?: number; skipped?: number };
          return {
            summary: `${value.sheet ?? sheet}!${value.range ?? rangeText} · ${value.cells ?? 0}셀 지움`,
            data: { sheet, address: value.range ?? rangeText, cleared: value.cells ?? 0, skipped: value.skipped ?? 0 },
          };
        },
      };
    }
    case 'style-range': {
      const sheet = resolveSheetName(model, args, currentSheet);
      const rangeText = arg(args, 'range', 'A1');
      const patch: CellStylePatch = {
        ...(arg(args, 'bold', '') === '' ? {} : { bold: arg(args, 'bold', '') === 'true' }),
        ...(arg(args, 'italic', '') === '' ? {} : { italic: arg(args, 'italic', '') === 'true' }),
        ...(arg(args, 'color', '') === '' ? {} : { color: arg(args, 'color', '') }),
        ...(arg(args, 'fill', '') === '' ? {} : { fill: arg(args, 'fill', '') }),
        ...(arg(args, 'numFmt', '') === '' ? {} : { numFmt: arg(args, 'numFmt', '') }),
        ...(arg(args, 'align', '') === '' ? {} : { align: arg(args, 'align', '') as CellStylePatch['align'] }),
      };
      if (Object.keys(patch).length === 0) {
        throw new Error('적용할 서식을 하나 이상 지정하세요.');
      }
      return {
        ops: [{ functionId: 'xlsx.range.style', request: { sheet, range: rangeText, style: patch } }],
        label: '범위 서식',
        targetRef: `xlsx:${sheet}!${rangeText.toUpperCase()}`,
        describe: (results) => {
          const value = (results[0] ?? {}) as { sheet?: string; range?: string; cells?: number; skipped?: number };
          const skipped = value.skipped ?? 0;
          return {
            summary: `${value.sheet ?? sheet}!${value.range ?? rangeText} · 서식 ${value.cells ?? 0}셀 적용${skipped > 0 ? ` (병합 슬레이브 ${skipped}건 제외)` : ''}`,
            data: { sheet, address: value.range ?? rangeText, styled: value.cells ?? 0, skipped, patch },
          };
        },
      };
    }
    case 'merge-cells': {
      const sheet = resolveSheetName(model, args, currentSheet);
      const rangeText = arg(args, 'range', 'A1:B2');
      return {
        ops: [{ functionId: 'xlsx.range.merge', request: { sheet, range: rangeText } }],
        label: '셀 병합',
        targetRef: `xlsx:${sheet}!${rangeText.toUpperCase()}`,
        describe: (results) => {
          const value = (results[0] ?? {}) as { sheet?: string; range?: string; merges?: string[] };
          return {
            summary: `${value.sheet ?? sheet}!${value.range ?? rangeText} 병합`,
            data: { sheet, address: value.range ?? rangeText, merges: value.merges ?? [] },
          };
        },
      };
    }
    case 'unmerge-cells': {
      const sheet = resolveSheetName(model, args, currentSheet);
      const rangeText = arg(args, 'range', 'A1:B2');
      return {
        ops: [{ functionId: 'xlsx.range.unmerge', request: { sheet, range: rangeText } }],
        label: '병합 해제',
        targetRef: `xlsx:${sheet}!${rangeText.toUpperCase()}`,
        describe: (results) => {
          const value = (results[0] ?? {}) as { sheet?: string; range?: string; removed?: string[]; merges?: string[] };
          const removed = value.removed ?? [];
          return {
            summary: `${value.sheet ?? sheet}!${value.range ?? rangeText} 병합 ${removed.length}건 해제`,
            data: { sheet, address: value.range ?? rangeText, merges: value.merges ?? [], removed },
          };
        },
      };
    }
    case 'add-sheet': {
      const requested = arg(args, 'name', '새 시트');
      return {
        ops: [{ functionId: 'xlsx.sheet.add', request: { name: requested } }],
        label: '시트 추가',
        targetRef: 'xlsx:workbook',
        changesStructure: true,
        describe: (results) => {
          const value = (results[0] ?? {}) as { sheet?: string; index?: number; sheets?: unknown };
          return {
            summary: `시트 "${value.sheet ?? requested}"를 추가했습니다.`,
            data: { added: value.sheet, index: value.index, sheets: value.sheets },
          };
        },
      };
    }
    case 'delete-sheet': {
      const sheet = resolveSheetName(model, args, currentSheet);
      return {
        ops: [{ functionId: 'xlsx.sheet.remove', request: { sheet } }],
        label: '시트 삭제',
        targetRef: `xlsx:sheet:${sheet}`,
        changesStructure: true,
        describe: (results) => {
          const value = (results[0] ?? {}) as { removed?: string; sheets?: unknown };
          return {
            summary: `시트 "${value.removed ?? sheet}"를 삭제했습니다.`,
            data: { removed: value.removed ?? sheet, sheets: value.sheets },
          };
        },
      };
    }
    case 'rename-sheet': {
      const sheet = resolveSheetName(model, args, currentSheet);
      const to = arg(args, 'name', '');
      if (to === '') throw new Error('새 시트 이름을 입력하세요.');
      return {
        ops: [{ functionId: 'xlsx.sheet.rename', request: { sheet, name: to } }],
        label: '시트 이름 변경',
        targetRef: `xlsx:sheet:${sheet}`,
        changesStructure: true,
        describe: (results) => {
          const value = (results[0] ?? {}) as SheetRenameValue;
          const feedback = describeSheetRename(sheet, to, value);
          return {
            summary: feedback.text,
            data: {
              from: value.from ?? sheet,
              to: value.sheet ?? to,
              sheets: value.sheets,
              ...(value.rewritten === undefined ? {} : { rewritten: value.rewritten }),
            },
            ...(feedback.warn ? { warnings: [feedback.text] } : {}),
          };
        },
      };
    }
    case 'duplicate-sheet': {
      const source = resolveSheetName(model, args, currentSheet);
      const requested = arg(args, 'name', `${source} 복사본`);
      const ops = duplicateSheetOperations(model, source, requested);
      const added = (ops[0]?.request as { name?: string } | undefined)?.name ?? requested;
      return {
        ops,
        label: '시트 복제',
        targetRef: `xlsx:sheet:${source}`,
        changesStructure: true,
        describe: () => ({
          summary: `시트 "${source}"를 "${added}"(으)로 복제했습니다.`,
          data: {
            source,
            added,
            rows: model.sheets.find((sheet) => sheet.name === source)?.rows.length ?? 0,
            merges: model.sheets.find((sheet) => sheet.name === source)?.merges ?? [],
            sheets: [...model.sheets.map((sheet) => sheet.name), added],
          },
        }),
      };
    }
    default:
      return null;
  }
}

/**
 * 계획을 `XlsxDocument`로 실행한다. op가 하나면 그대로, 여러 op면 트랜잭션으로 묶어(1 Undo 단위)
 * 실패 시 `abort`한다.
 */
export async function runXlsxPlan(
  doc: XlsxDocument,
  plan: XlsxCommandPlan,
  history: HistoryOptions,
): Promise<XlsxPlanOutcome> {
  if (plan.ops.length === 1) {
    const op = plan.ops[0] as XlsxOp;
    const result = await doc.execute({ functionId: op.functionId, request: op.request, history });
    if (!result.ok) {
      return {
        ok: false,
        values: [],
        changedParts: result.meta.changedParts,
        error: { code: result.error.code, message: result.error.message },
      };
    }
    return { ok: true, values: [result.value], changedParts: result.meta.changedParts };
  }

  const begin = await doc.execute<{ transactionId: string }>({ functionId: 'xlsx.transaction.begin', request: {} });
  if (!begin.ok) {
    return {
      ok: false,
      values: [],
      changedParts: [],
      error: { code: begin.error.code, message: begin.error.message },
    };
  }
  const transactionId = begin.value.transactionId;
  const values: unknown[] = [];
  const changed = new Set<string>();
  for (const [index, op] of plan.ops.entries()) {
    const applied = await doc.execute<{ result: unknown; changedParts: readonly string[] }>({
      functionId: 'xlsx.transaction.apply',
      request: {
        transactionId,
        operationId: `op-${index + 1}`,
        functionId: op.functionId,
        request: op.request,
      },
    });
    if (!applied.ok) {
      await doc.execute({ functionId: 'xlsx.transaction.abort', request: { transactionId } });
      return {
        ok: false,
        values: [],
        changedParts: [...changed],
        error: { code: applied.error.code, message: applied.error.message },
      };
    }
    values.push(applied.value.result);
    for (const part of applied.value.changedParts ?? []) changed.add(part);
  }
  const commit = await doc.execute<{ ok: boolean; undoPointCreated?: boolean; changedParts?: readonly string[] }>({
    functionId: 'xlsx.transaction.commit',
    request: { transactionId },
    history,
  });
  if (!commit.ok) {
    return {
      ok: false,
      values: [],
      changedParts: [...changed],
      error: { code: commit.error.code, message: commit.error.message },
    };
  }
  return {
    ok: true,
    values,
    changedParts: commit.value.changedParts ?? [...changed],
    ...(commit.value.undoPointCreated === undefined ? {} : { undoPointCreated: commit.value.undoPointCreated }),
  };
}

/** 매핑된 명령 결과를 워크벤치 `CommandResult` 모양으로 바꾼다(명령 패널 표시용). */
export function commandResultFromPlan(input: {
  readonly name: string;
  readonly label: string;
  readonly startedAt: string;
  readonly durationMs: number;
  readonly plan: XlsxCommandPlan;
  readonly outcome: XlsxPlanOutcome;
}): import('@pkpilot0026/xlsx').CommandResult {
  const finishedAt = new Date().toISOString();
  const id = `cmd-${input.name}-${Date.now().toString(36)}`;
  if (!input.outcome.ok) {
    const error = input.outcome.error ?? { code: 'INTERNAL', message: '알 수 없는 오류' };
    return {
      id,
      command: input.name,
      label: input.label,
      status: 'error',
      startedAt: input.startedAt,
      finishedAt,
      durationMs: input.durationMs,
      summary: `${input.name} 실패: ${error.code} — ${error.message}`,
      data: { error },
      warnings: [],
      error,
    };
  }
  const described = input.plan.describe(input.outcome.values);
  return {
    id,
    command: input.name,
    label: input.label,
    status: 'ok',
    startedAt: input.startedAt,
    finishedAt,
    durationMs: input.durationMs,
    summary: described.summary,
    data: { ...described.data, changedParts: [...input.outcome.changedParts] },
    warnings: described.warnings ?? [],
  };
}
