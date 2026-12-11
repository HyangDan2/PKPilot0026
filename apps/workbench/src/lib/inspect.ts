/**
 * 공통 객체 검사기 모델 — B206.
 *
 * 한 컴포넌트가 XLSX 셀·범위·병합·파트, PPTX 슬라이드·도형·런, DOCX 파트·문단·런을
 * 같은 모양(제목·속성 행·태그·실제 Capability)으로 보여 주게 한다.
 */
import {
  BROWSER_XLSX_CAPABILITIES,
  cellAddress,
  cellText,
  isFormula,
  mergesOf,
  rangeAddress,
  readRange,
  styleTags,
} from '@pkpilot0026/xlsx';
import type { Cell, Sheet, Workbook, WorkbookPackage, WorkbookSummary } from '@pkpilot0026/xlsx';

import { formulaDisplay } from './format';
import type { OfficeDocument } from './office';

export type InspectTarget =
  | { readonly format: 'xlsx'; readonly kind: 'workbook' }
  | { readonly format: 'xlsx'; readonly kind: 'sheet'; readonly sheet: string }
  | { readonly format: 'xlsx'; readonly kind: 'range'; readonly sheet: string; readonly address: string }
  | { readonly format: 'xlsx'; readonly kind: 'merge'; readonly sheet: string; readonly address: string }
  | { readonly format: 'xlsx'; readonly kind: 'part'; readonly partName: string; readonly partKind: string }
  | { readonly format: 'pptx'; readonly kind: 'slide'; readonly index: number }
  | { readonly format: 'pptx'; readonly kind: 'shape'; readonly index: number; readonly shapeId: string }
  | { readonly format: 'pptx'; readonly kind: 'run'; readonly index: number; readonly shapeId?: string; readonly paragraph: number; readonly run: number }
  | { readonly format: 'docx'; readonly kind: 'part'; readonly partName: string }
  | { readonly format: 'docx'; readonly kind: 'paragraph'; readonly partName: string; readonly paragraph: number }
  | { readonly format: 'docx'; readonly kind: 'run'; readonly partName: string; readonly paragraph: number; readonly run: number }
  | { readonly format: 'docx'; readonly kind: 'image'; readonly partName: string };

export interface InspectorRow {
  readonly label: string;
  readonly value: string;
  readonly mono?: boolean;
  readonly testId?: string;
}

export type CapabilityState = 'supported' | 'partial' | 'unsupported' | 'preserved';

export interface CapabilityView {
  readonly feature: string;
  readonly state: CapabilityState;
  readonly note?: string;
}

export interface InspectorModel {
  readonly title: string;
  readonly kindLabel: string;
  readonly subtitle?: string;
  readonly rows: readonly InspectorRow[];
  readonly tags: readonly string[];
  readonly capabilities: readonly CapabilityView[];
}

export interface InspectContext {
  readonly workbook: Workbook;
  readonly summary: WorkbookSummary;
  readonly sheet: Sheet | undefined;
  readonly pkg: WorkbookPackage | null;
  readonly doc: OfficeDocument | null;
  readonly fileName: string;
}

const DATA_CAPABILITIES: readonly CapabilityView[] = [
  { feature: '셀 값·수식', state: 'supported' },
  { feature: '표시 형식·글꼴·채움·정렬', state: 'supported' },
  { feature: '범위 읽기/쓰기·지우기', state: 'supported' },
  { feature: '셀 병합/해제', state: 'supported' },
  { feature: '시트 추가·삭제·복제·이름변경', state: 'supported', note: '바뀐 파트만 다시 씀' },
  { feature: '수식 재계산', state: 'partial', note: '9개 함수 부분집합 · 미지원 수식은 캐시 보존' },
  { feature: '차트 제목 편집', state: 'partial', note: '제목만 · 종류·축·시리즈는 보존' },
  { feature: '표·차트·개체 보존', state: 'preserved', note: '다시 쓴 시트에서도 원본 유지' },
  { feature: '조건부 서식·유효성', state: 'preserved', note: '원본 XML 유지(편집 API 없음)' },
];

function sheetSize(sheet: Sheet | undefined): string {
  if (sheet === undefined) return '—';
  const columns = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);
  return `${sheet.rows.length}행 × ${columns}열`;
}

function formulaCount(sheet: Sheet | undefined): number {
  if (sheet === undefined) return 0;
  return sheet.rows.reduce((count, row) => count + row.filter((cell) => isFormula(cell.value)).length, 0);
}

function usedRange(sheet: Sheet): string {
  let lastRow = 0;
  let lastColumn = 0;
  sheet.rows.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (cell.value === null) return;
      lastRow = Math.max(lastRow, rowIndex);
      lastColumn = Math.max(lastColumn, columnIndex);
    });
  });
  if (sheet.rows.length === 0) return 'A1';
  return rangeAddress({ from: { row: 0, column: 0 }, to: { row: lastRow, column: lastColumn } });
}

function cellRows(cell: Cell | undefined, address: string, sheet: Sheet | undefined): InspectorRow[] {
  const formula = cell !== undefined && isFormula(cell.value) ? cell.value.formula : undefined;
  const display = cell === undefined ? { text: '', computed: false } : formulaDisplay(cell, sheet);
  return [
    { label: '주소', value: address, mono: true, testId: 'inspector-address' },
    { label: '값', value: display.text === '' ? '—' : display.text, testId: 'inspector-value' },
    { label: '수식', value: formula === undefined ? '없음' : `=${formula}`, mono: true, testId: 'inspector-formula' },
    { label: '서식', value: styleTags(cell?.style).join(' · ') || '기본' },
  ];
}

function xlsxWorkbook(context: InspectContext): InspectorModel {
  return {
    title: '워크북',
    kindLabel: 'XLSX',
    subtitle: context.workbook.meta.title ?? context.fileName,
    rows: [
      { label: '파일', value: context.fileName, testId: 'inspector-file' },
      { label: '제목', value: context.workbook.meta.title ?? '—' },
      { label: '시트', value: `${context.summary.sheets}개` },
      { label: '셀', value: String(context.summary.cells) },
      { label: '수식', value: String(context.summary.formulas) },
      { label: '병합', value: String(context.summary.merges) },
      { label: '엔진', value: context.workbook.meta.generator ?? '—', mono: true },
      {
        label: '보존 방식',
        value: context.pkg === null ? '모델 전체 재작성(메모리 모델)' : '패키지 증분 — 바뀐 파트만',
      },
    ],
    tags: [],
    capabilities: DATA_CAPABILITIES,
  };
}

function xlsxSheet(context: InspectContext, name: string): InspectorModel {
  const sheet = context.workbook.sheets.find((candidate) => candidate.name === name);
  if (sheet === undefined) {
    return {
      title: name,
      kindLabel: '시트',
      rows: [{ label: '시트', value: `${name} (없음)` }],
      tags: [],
      capabilities: DATA_CAPABILITIES,
    };
  }
  return {
    title: `시트 ${name}`,
    kindLabel: '시트',
    rows: [
      { label: '이름', value: name },
      { label: '크기', value: sheetSize(sheet) },
      { label: '사용 범위', value: usedRange(sheet) },
      { label: '병합', value: sheet.merges?.join(', ') || '없음' },
      { label: '틀 고정', value: sheet.frozen === undefined ? '없음' : `행 ${sheet.frozen.rows} · 열 ${sheet.frozen.columns}` },
      { label: '탭 색', value: sheet.tabColor ?? '기본' },
      { label: '수식', value: `${formulaCount(sheet)}셀` },
    ],
    tags: [
      ...(sheet.merges === undefined ? [] : [`병합 ${sheet.merges.length}`]),
      ...(sheet.frozen === undefined ? [] : ['틀 고정']),
    ],
    capabilities: DATA_CAPABILITIES,
  };
}

function xlsxRange(context: InspectContext, sheetName: string, address: string): InspectorModel {
  try {
    const read = readRange(context.workbook, sheetName, address);
    const preview = read.rows[0]
      ?.slice(0, 6)
      .map((cell) => (cell.text === '' ? '·' : cell.text))
      .join(' | ');
    return {
      title: `${sheetName}!${read.address}`,
      kindLabel: '범위',
      subtitle: `${read.stats.cells}셀`,
      rows: [
        { label: '주소', value: read.address, mono: true, testId: 'inspector-address' },
        { label: '셀', value: `${read.stats.cells}개` },
        { label: '값 있음', value: `${read.stats.filled}개` },
        { label: '수식', value: `${read.stats.formulas}개` },
        { label: '서식', value: `${read.stats.styled}개` },
        { label: '첫 행', value: preview ?? '—' },
      ],
      tags: read.stats.formulas > 0 ? ['수식 포함'] : [],
      capabilities: DATA_CAPABILITIES,
    };
  } catch (cause) {
    return {
      title: address,
      kindLabel: '범위',
      rows: [{ label: '오류', value: cause instanceof Error ? cause.message : String(cause) }],
      tags: [],
      capabilities: DATA_CAPABILITIES,
    };
  }
}

function xlsxMerge(context: InspectContext, sheetName: string, address: string): InspectorModel {
  const sheet = context.workbook.sheets.find((candidate) => candidate.name === sheetName);
  const owner = sheet === undefined ? undefined : mergesOf(sheet).find((merge) => merge.reference === address);
  const anchor = sheet?.rows[owner?.range.from.row ?? 0]?.[owner?.range.from.column ?? 0];
  return {
    title: `${sheetName}!${address}`,
    kindLabel: '병합',
    rows: [
      { label: '범위', value: address, mono: true },
      { label: '크기', value: owner === undefined ? '—' : `${owner.range.to.row - owner.range.from.row + 1}행 × ${owner.range.to.column - owner.range.from.column + 1}열` },
      { label: '앵커', value: anchor === undefined ? '—' : cellText(anchor.value) || '빈 셀' },
    ],
    tags: ['병합'],
    capabilities: DATA_CAPABILITIES,
  };
}

function xlsxPart(context: InspectContext, partName: string, partKind: string): InspectorModel {
  const preserved = context.pkg?.entries.some((entry) => entry.name === partName) ?? false;
  return {
    title: partName.split('/').pop() ?? partName,
    kindLabel: partKind,
    subtitle: partName,
    rows: [
      { label: '파트', value: partName, mono: true },
      { label: '분류', value: partKind },
      { label: '저장', value: preserved ? '원본 바이트 보존(편집 없음)' : '메모리 모델' },
      { label: '편집', value: '이 Gate에서는 읽기 전용' },
    ],
    tags: ['보존'],
    capabilities: [
      { feature: '파트 보존', state: 'preserved', note: '시트를 다시 쓰지 않는 한 바이트 동일' },
      { feature: `${partKind} 편집`, state: 'unsupported', note: 'Gate B3 후보' },
    ],
  };
}

function pptxModel(context: InspectContext, target: Extract<InspectTarget, { format: 'pptx' }>): InspectorModel {
  const doc = context.doc;
  if (doc === null || doc.kind !== 'pptx') {
    return { title: '프레젠테이션', kindLabel: 'PPTX', rows: [], tags: [], capabilities: [] };
  }
  const capabilities: CapabilityView[] = [
    { feature: '텍스트 런 편집', state: 'supported', note: '바뀐 파트만 다시 씀' },
    { feature: '텍스트 찾기/바꾸기', state: 'partial', note: '런 경계를 넘는 매치 제외' },
    { feature: '도형 이동·크기 변경', state: 'unsupported' },
    { feature: '슬라이드 추가·삭제', state: 'unsupported' },
    { feature: '차트·이미지 편집', state: 'unsupported', note: '파트로 보존' },
  ];
  if (target.kind === 'slide') {
    const slide = doc.slides().find((candidate) => candidate.index === target.index);
    return {
      title: slide?.label ?? `슬라이드 ${target.index + 1}`,
      kindLabel: '슬라이드',
      subtitle: slide?.partName,
      rows: [
        { label: '번호', value: String(target.index + 1) },
        { label: '파트', value: slide?.partName ?? '—', mono: true },
        { label: '도형', value: `${slide?.shapeCount ?? 0}개` },
        { label: '텍스트 런', value: `${slide?.runCount ?? 0}개` },
      ],
      tags: [],
      capabilities,
    };
  }
  if (target.kind === 'shape') {
    const shape = doc.shapes(target.index).find((candidate) => candidate.shapeId === target.shapeId);
    const kindLabel =
      shape?.table != null ? '표' : shape?.elementKind === 'picture' ? '그림' : shape?.elementKind === 'graphicFrame' ? '차트/그래픽' : '도형';
    return {
      title: shape?.name ?? `도형 ${target.shapeId}`,
      kindLabel,
      subtitle: `슬라이드 ${target.index + 1}`,
      rows: [
        { label: 'shapeId', value: target.shapeId, mono: true },
        { label: '종류', value: shape?.elementKind ?? '—' },
        { label: '이름', value: shape?.name ?? '—' },
        {
          label: '위치',
          value: shape?.geometry == null
            ? '—'
            : `${shape.geometry.x.toFixed(0)}, ${shape.geometry.y.toFixed(0)} EMU · ${shape.geometry.width.toFixed(0)}×${shape.geometry.height.toFixed(0)}`,
          mono: true,
        },
        { label: '표', value: shape?.table == null ? '—' : `${shape.table.rows}행 × ${shape.table.cols}열` },
        { label: '텍스트', value: shape?.text === undefined || shape.text === '' ? '—' : shape.text.slice(0, 120) },
      ],
      tags: shape?.table == null ? [] : ['표'],
      capabilities,
    };
  }
  return {
    title: `슬라이드 ${target.index + 1} · p${target.paragraph + 1}/r${target.run + 1}`,
    kindLabel: '텍스트 런',
    rows: [
      { label: '슬라이드', value: String(target.index + 1) },
      { label: '문단/런', value: `p${target.paragraph + 1} / r${target.run + 1}` },
      { label: 'shapeId', value: target.shapeId ?? '—', mono: true },
    ],
    tags: [],
    capabilities,
  };
}

function docxModel(context: InspectContext, target: Extract<InspectTarget, { format: 'docx' }>): InspectorModel {
  const doc = context.doc;
  if (doc === null || doc.kind !== 'docx') {
    return { title: '문서', kindLabel: 'DOCX', rows: [], tags: [], capabilities: [] };
  }
  const capabilities: CapabilityView[] = [
    { feature: '텍스트 런 편집', state: 'supported' },
    { feature: '표 셀 텍스트 편집', state: 'supported' },
    { feature: '텍스트 찾기/바꾸기', state: 'partial', note: '런 내부 매치만' },
    { feature: '이미지 삽입·교체', state: 'unsupported', note: '파트로 보존' },
    { feature: '표 구조 추가', state: 'unsupported' },
    { feature: '각주 편집', state: 'unsupported', note: '보존만' },
  ];
  const partName = 'partName' in target ? target.partName : '';
  const groupIndex = partName === '' ? -1 : doc.groups().findIndex((group) => group.partName === partName);
  const runs = groupIndex >= 0 ? doc.runs(groupIndex) : [];
  if (target.kind === 'part') {
    const paragraphs = new Set(runs.map((run) => run.paragraphIndex)).size;
    return {
      title: (partName.split('/').pop() ?? partName) || '본문',
      kindLabel: '구역',
      subtitle: partName,
      rows: [
        { label: '파트', value: partName, mono: true },
        { label: '문단', value: `${paragraphs}개` },
        { label: '텍스트 런', value: `${runs.length}개` },
        { label: '표 셀 런', value: `${runs.filter((run) => run.cell !== null).length}개` },
      ],
      tags: [],
      capabilities,
    };
  }
  if (target.kind === 'paragraph') {
    const paragraphRuns = runs.filter((run) => run.paragraphIndex === target.paragraph);
    return {
      title: `문단 ${target.paragraph + 1}`,
      kindLabel: '문단',
      subtitle: partName,
      rows: [
        { label: '파트', value: partName, mono: true },
        { label: '문단', value: String(target.paragraph + 1) },
        { label: '런', value: `${paragraphRuns.length}개` },
        { label: '텍스트', value: paragraphRuns.map((run) => run.text).join('') || '—' },
      ],
      tags: [],
      capabilities,
    };
  }
  if (target.kind === 'run') {
    const run = runs.find((candidate) => candidate.paragraphIndex === target.paragraph && candidate.runIndex === target.run);
    return {
      title: `문단 ${target.paragraph + 1} · 런 ${target.run + 1}`,
      kindLabel: '텍스트 런',
      rows: [
        { label: '파트', value: partName, mono: true },
        { label: '텍스트', value: run?.text ?? '—' },
        { label: '표 셀', value: run?.cell == null ? '—' : `표 ${run.cell.table + 1} · ${run.cell.row + 1}행 ${run.cell.col + 1}열` },
      ],
      tags: [],
      capabilities,
    };
  }
  return {
    title: partName.split('/').pop() ?? partName,
    kindLabel: '이미지',
    subtitle: partName,
    rows: [
      { label: '파트', value: partName, mono: true },
      { label: '저장', value: '원본 바이트 보존' },
      { label: '편집', value: '지원하지 않음' },
    ],
    tags: ['보존'],
    capabilities,
  };
}

export function describeTarget(target: InspectTarget, context: InspectContext): InspectorModel {
  if (target.format === 'xlsx') {
    switch (target.kind) {
      case 'workbook':
        return xlsxWorkbook(context);
      case 'sheet':
        return xlsxSheet(context, target.sheet);
      case 'range':
        return xlsxRange(context, target.sheet, target.address);
      case 'merge':
        return xlsxMerge(context, target.sheet, target.address);
      case 'part':
        return xlsxPart(context, target.partName, target.partKind);
    }
  }
  if (target.format === 'pptx') return pptxModel(context, target);
  return docxModel(context, target);
}

/** 기본 셀 검사기 — 선택 셀이 있으면 셀, 없으면 시트를 보여 준다. */
export function xlsxCellModel(
  sheet: Sheet | undefined,
  selection: { readonly row: number; readonly column: number },
  cell: Cell | undefined,
): InspectorModel {
  const address = cellAddress(selection.row, selection.column);
  const tags = styleTags(cell?.style);
  return {
    title: '선택 셀',
    kindLabel: sheet?.name ?? '—',
    subtitle: address,
    rows: [
      ...cellRows(cell, address, sheet),
      { label: '시트 병합', value: sheet?.merges?.join(', ') || '없음' },
      {
        label: '틀 고정',
        value:
          sheet?.frozen === undefined
            ? '없음'
            : `행 ${sheet.frozen.rows} · 열 ${sheet.frozen.columns}`,
      },
    ],
    tags,
    capabilities: DATA_CAPABILITIES,
  };
}

export function xlsxEngineCapabilities(): CapabilityView[] {
  return [
    { feature: '수식', state: BROWSER_XLSX_CAPABILITIES.formulas ? 'partial' : 'unsupported', note: '부분집합 계산' },
    { feature: '표시 형식', state: BROWSER_XLSX_CAPABILITIES.numberFormats ? 'supported' : 'unsupported' },
    { feature: '글꼴·채움', state: BROWSER_XLSX_CAPABILITIES.fillsAndFonts ? 'supported' : 'unsupported' },
    { feature: '병합', state: BROWSER_XLSX_CAPABILITIES.merges ? 'supported' : 'unsupported' },
    { feature: '틀 고정', state: BROWSER_XLSX_CAPABILITIES.frozenPanes ? 'supported' : 'unsupported' },
    { feature: '열 너비', state: BROWSER_XLSX_CAPABILITIES.columnWidths ? 'supported' : 'unsupported' },
    { feature: '차트', state: BROWSER_XLSX_CAPABILITIES.charts ? 'partial' : 'unsupported', note: '제목만 편집 · 나머지 보존' },
    { feature: '이미지', state: BROWSER_XLSX_CAPABILITIES.images ? 'preserved' : 'unsupported', note: '파트 보존' },
    {
      feature: '조건부 서식',
      state: BROWSER_XLSX_CAPABILITIES.conditionalFormatting ? 'preserved' : 'unsupported',
      note: '원본 유지',
    },
  ];
}
