import { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from 'react';

import type { HistoryOptions, HistoryState, SheetDrawingAnchorView, UndoRedoResult } from '@pkpilot0026/contracts';
import {
  BROWSER_XLSX_CAPABILITIES,
  cellAddress,
  createWorkbook,
  exportWorkbookPackage,
  inspectXlsxObjects,
  isFormula,
  openWorkbook,
  openWorkbookPackage,
  parseRange,
  probeFormat,
  rangeAddress,
  rangeFromPositions,
  runCommand,
  sheetToCsv,
  withBaseFingerprints,
  workbookSummary,
  writeXlsxBrowser,
} from '@pkpilot0026/xlsx';
import type {
  CellRange,
  CellStylePatch,
  CommandResult,
  WorkbookPackage,
  Workbook,
  XlsxObjectInventory,
} from '@pkpilot0026/xlsx';
import type { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';

import { BatchPanel } from './components/BatchPanel';
import { CommandPanel } from './components/CommandPanel';
import { ContextPanel } from './components/ContextPanel';
import type { ContextSection } from './components/ContextPanel';
import { Explorer } from './components/Explorer';
import type { SheetActions } from './components/Explorer';
import { ExternalOfficeBar } from './components/ExternalOfficeBar';
import { GuardDialog } from './components/GuardDialog';
import { Inspector } from './components/Inspector';
import { ObjectTools } from './components/ObjectTools';
import type { ToolRunResult } from './components/ObjectTools';
import { OfficeDocumentView } from './components/OfficeDocumentView';
import { Preview } from './components/Preview';
import type { XlsxGridEditApi } from './components/Preview';
import { RangeBar } from './components/RangeBar';
import type { BorderLineStyle } from './components/RangeBar';
import { Icon } from './components/Icon';
import type { IconName } from './components/Icon';
import { StructureMenu } from './components/StructureMenu';
import type { ParsedXlsxChart, XlsxChartAnchor, XlsxGridSelectionKind, XlsxImageAnchor } from './components/Preview';
import { SaveAlert } from './components/SaveAlert';
import { Header } from './components/Header';
import { StatusBar } from './components/StatusBar';
import { Toolbar } from './components/Toolbar';
import { TransactionModeDialog } from './components/TransactionModeDialog';
import { stepZoom } from './components/Toolbar';
import type { BatchAtomicity, BatchRunOutcome, BatchStep, BatchStepOutcome } from './lib/batch';
import { argsRecord, parseJsonObject } from './lib/batch';
import { panelCommands, runOfficeCommand } from './lib/commands';
import type { PanelCommand } from './lib/commands';
import { documentIdFor, newDocumentId } from './lib/document-id';
import {
  GUARD_BLOCK_MESSAGE,
  SaveGate,
  classifySaveOutcome,
  evaluateGuard,
} from './lib/document-guard';
import type { GuardActionKind, SaveAttempt } from './lib/document-guard';
import { saveXlsxDocument } from './lib/xlsx-save';
import {
  createLazyDesktopFileAccess,
  createWebFileAccess,
  closeFailureMessage,
  filtersFor,
  isTauriRuntime,
  registerBeforeUnloadGuard,
  registerDesktopCloseGuard,
  requestDesktopClose,
  sha256Hex,
} from './lib/platform';
import type { FileAccessAdapter } from './lib/platform';
import { recordPerf } from './lib/perf';

/** 이 크기(압축 바이트)를 넘는 XLSX는 워커에서 연다 — 작은 파일은 워커 시작 비용이 더 크다. */
const WORKER_OPEN_THRESHOLD = 48 * 1024;
/** 이 행 수를 넘는 워크북의 내보내기는 워커에서 실행한다. */
const WORKER_EXPORT_ROWS = 400;
import { exportWorkbookInWorker, openWorkbookInWorker, workerEnabled } from './lib/xlsx-worker-client';
import { cellInputText, formatBytes } from './lib/format';
import { inspectorModelForSelection, xlsxEngineCapabilities } from './lib/inspect';
import type { InspectContext, InspectTarget } from './lib/inspect';
import type { DocumentHostRef } from './lib/document-host';
import { isTauriDesktop } from './lib/external-office-bridge';
import { useArtifactSession } from './agent/artifact-session';
import { applyOfficeEdit as applyOfficeDocumentEdit, runOfficeOpsWithDocument } from './lib/office-edit';
import type { OfficeOp, RunOfficeOps } from './lib/office-edit';
import { pageMetricsFromSection } from './lib/docx-pages';
import type { DocxPageMetrics } from './lib/docx-pages';
import { describeRangeStyleFailure, describeStructureShiftFailure, suggestSaveAsName } from './lib/r13-g2';
import {
  docxParagraphsByIndex,
  inspectDocxRender,
  inspectPptxRender,
  pptxAlignmentCss,
  pptxShapesById,
} from './lib/render-inspect';
import { isOfficeDirty, markSaved } from './lib/save-state';
import type { OfficeSaveMark } from './lib/save-state';
import { CompositionTracker, isComposingKeyEvent } from './lib/composition';
import type { EngineView, ExportView, GateView } from './lib/inspector-view';
import { emptyHistory } from './lib/history';
import {
  commandResultFromPlan,
  describeSheetRename,
  describeStylesCompact,
  duplicateSheetOperations,
  mapXlsxCommand,
  runXlsxPlan,
  xlsxCellTargetRef,
  xlsxCellValueFromInput,
} from './lib/xlsx-session';
import type { SheetRenameValue, StylesCompactValue, XlsxCommandPlan } from './lib/xlsx-session';
import type { InspectorExtras, ValidationView } from './components/Inspector';
import { createDocument, createPresentation, openOfficeDocument } from './lib/office';
import { readSlideSize } from './lib/preview';
import type { OfficeCommandResult, OfficeDocument, OfficeRunView } from './lib/office';
import { refForTarget, toolsFor } from './lib/object-tools';
import { deleteOp, duplicateOp, zOrderOp } from './lib/pptx-edit';
import type { ToolAction, ToolFile } from './lib/object-tools';
import { buildOfficeTree, buildXlsxTree } from './lib/tree';
import type { TreeNode } from './lib/tree';
import { useTheme } from './lib/theme';
import { officeOutline, xlsxOutline } from './lib/outline';
import type { OutlineItem } from './lib/outline';
import { isEditableTarget, shortcutFor } from './lib/shortcuts';
import { useMediaQuery } from './lib/use-media-query';
import { useUiMode } from './lib/ui-mode';
import type { McpRegisterFileRequest } from './lib/mcp/contract';

/** R2.0 선택 모듈 패널 — 열 때만 지연 로딩해 꺼진 Workbench의 초기 번들을 건드리지 않는다. */
const McpPanel = lazy(async () => {
  const module = await import('./components/McpPanel');
  return { default: module.McpPanel };
});

export type Pane = 'explorer' | 'preview' | 'inspector' | 'context';

export interface Selection {
  readonly row: number;
  readonly column: number;
}

export interface DocxBlockSelection {
  readonly kind: 'paragraph' | 'table';
  readonly index: number;
  readonly style?: string | null;
  readonly text?: string;
  readonly rows?: number;
  readonly cols?: number;
  /** 표에서 클릭한 행(0부터) — 그 행을 기준으로 행 삽입/삭제를 실행한다. */
  readonly row?: number;
  /** 표에서 클릭한 열(0부터) — 그 열을 기준으로 열 삽입/삭제를 실행한다. */
  readonly col?: number;
}

export interface Notice {
  readonly kind: 'ok' | 'error' | 'warn';
  readonly text: string;
}

export interface FileInfo {
  readonly name: string;
  readonly bytes: number;
  readonly openedAt: string;
}

interface TransactionSession {
  readonly id: string;
  readonly staged: number;
}

const PANE_WIDTH_KEY = 'pkpilot0026.pane-widths';
const PANELS_KEY = 'pkpilot0026.panels';
const PANE_LIMITS = { explorer: [168, 420], inspector: [220, 480] } as const;
/** 접힌 패널의 아이콘 레일 폭. */
export const RAIL_WIDTH = 46;

type PanelState = 'open' | 'rail';

/** 툴바 아이콘 버튼 — 모든 action 버튼은 아이콘 + aria-label + title(tooltip)만 표시한다(R1.3 Final B). */
function DocToolButton({
  testId,
  icon,
  label,
  title,
  onClick,
  disabled = false,
  pressed,
  size = 16,
}: {
  readonly testId: string;
  readonly icon: IconName;
  readonly label: string;
  readonly title: string;
  readonly onClick: () => void;
  readonly disabled?: boolean;
  readonly pressed?: boolean;
  readonly size?: number;
}): React.JSX.Element {
  return (
    <button
      type="button"
      className={`icon-btn${pressed === true ? ' icon-btn--on' : ''}`}
      onClick={onClick}
      disabled={disabled}
      aria-label={label}
      aria-pressed={pressed}
      data-testid={testId}
      title={title}
    >
      <Icon name={icon} size={size} />
    </button>
  );
}

function loadPanels(): { left: PanelState; right: PanelState } {
  try {
    const raw = localStorage.getItem(PANELS_KEY);
    if (raw === null) return { left: 'open', right: 'open' };
    const parsed = JSON.parse(raw) as { left?: unknown; right?: unknown };
    const pick = (value: unknown): PanelState => (value === 'rail' ? 'rail' : 'open');
    return { left: pick(parsed.left), right: pick(parsed.right) };
  } catch {
    return { left: 'open', right: 'open' };
  }
}

function loadPaneWidths(): { explorer: number; inspector: number } {
  try {
    const raw = localStorage.getItem(PANE_WIDTH_KEY);
    if (raw === null) return { explorer: 232, inspector: 288 };
    const parsed = JSON.parse(raw) as { explorer?: unknown; inspector?: unknown };
    const clamp = (value: unknown, fallback: number, limits: readonly [number, number]): number =>
      typeof value === 'number' && Number.isFinite(value)
        ? Math.min(Math.max(value, limits[0]), limits[1])
        : fallback;
    return {
      explorer: clamp(parsed.explorer, 232, PANE_LIMITS.explorer),
      inspector: clamp(parsed.inspector, 288, PANE_LIMITS.inspector),
    };
  } catch {
    return { explorer: 232, inspector: 288 };
  }
}

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** R1.3 — 도형 채우기·글자 색 스와치(상단·본문 가독성을 고려한 기본 팔레트). */
const FILL_SWATCHES = [
  { value: '#DDEBF7', label: '하늘' },
  { value: '#D9EAD3', label: '연두' },
  { value: '#FFE699', label: '노랑' },
  { value: '#F8CBAD', label: '주황' },
  { value: '#E4DFEC', label: '연보라' },
  { value: '#E7E6E6', label: '회색' },
] as const;
const LINE_SWATCHES = [
  { value: '#2F5597', label: '파랑' },
  { value: '#1F2937', label: '검정' },
  { value: '#C00000', label: '빨강' },
  { value: '#548235', label: '초록' },
  { value: '#BF9000', label: '금색' },
] as const;
const TEXT_SIZES = [10, 12, 14, 18, 24, 28, 32, 40] as const;
const DOCX_ALIGN_LABELS = [
  ['left', 'align-left', '왼쪽 정렬'],
  ['center', 'align-center', '가운데 정렬'],
  ['right', 'align-right', '오른쪽 정렬'],
  ['both', 'align-justify', '양쪽 정렬'],
] as const;

/** 첫 화면 문서 — fixture와 같은 모델(수식·서식·병합·틀 고정 포함). */
const INITIAL_WORKBOOK: Workbook = createDemoWorkbook();
const INITIAL_SHEET_INDEX = Math.max(
  0,
  INITIAL_WORKBOOK.sheets.findIndex((sheet) => sheet.name === '매출 요약'),
);

const GATES_B3: readonly GateView[] = [
  { id: 'B301', label: '표·차트 객체 조회/편집', state: 'PASS' },
  { id: 'B302', label: '조건부 서식·유효성·extLst 보존', state: 'PASS' },
  { id: 'B303', label: '그림·OLE·컨트롤·관계 보존', state: 'PASS' },
  { id: 'B304', label: 'XLSX 골든 픽스처', state: 'PASS' },
  { id: 'B305', label: 'PPTX 슬라이드 프리뷰', state: 'PASS' },
  { id: 'B306', label: 'XLSX 고밀도 그리드', state: 'PASS' },
  { id: 'B307', label: 'DOCX 문서 프리뷰', state: 'PASS' },
  { id: 'B308', label: 'Object Inspector', state: 'PASS' },
  { id: 'B309', label: '동적 파라미터 폼', state: 'PASS' },
  { id: 'B310', label: '실행 이력', state: 'PASS' },
  { id: 'B311', label: '배치 명령 인터페이스', state: 'PASS' },
  { id: 'B312', label: 'Transaction/Undo/Redo UI', state: 'PASS' },
  { id: 'B313', label: '검증·미지원 명확화', state: 'PASS' },
];

function readWorkbookPartBytes(pkg: WorkbookPackage, partName: string): Uint8Array | null {
  const normalized = partName.replace(/^\/+/, '');
  if (pkg.removed.includes(normalized)) return null;
  const patched = pkg.patched.get(normalized);
  if (patched !== undefined) return patched;
  const created = pkg.created.get(normalized);
  if (created !== undefined) return created;
  const entry = pkg.entries.find((item) => item.name.replace(/^\/+/, '') === normalized);
  return entry?.data ?? null;
}

function readRangeValuesFromWorkbook(workbook: Workbook, formulaRef: string): (string | number)[] {
  const bang = formulaRef.lastIndexOf('!');
  if (bang < 0) return [];
  const rawSheet = formulaRef.slice(0, bang).trim().replace(/^'+|'+$/g, '').replace(/''/g, "'");
  const rawRange = formulaRef.slice(bang + 1).replace(/\$/g, '').trim();
  const targetSheet = workbook.sheets.find((s) => s.name === rawSheet);
  if (targetSheet === undefined) return [];
  try {
    const parsed = parseRange(rawRange);
    const out: (string | number)[] = [];
    for (let r = parsed.from.row; r <= parsed.to.row; r += 1) {
      for (let c = parsed.from.column; c <= parsed.to.column; c += 1) {
        const val = targetSheet.rows[r]?.[c]?.value;
        if (val === null || val === undefined) out.push('');
        else if (isFormula(val)) {
          const res = val.result;
          out.push(typeof res === 'number' || typeof res === 'string' ? res : '');
        } else if (typeof val === 'boolean') {
          out.push(val ? 'TRUE' : 'FALSE');
        } else {
          out.push(val);
        }
      }
    }
    return out;
  } catch {
    return [];
  }
}

function parseOoxmlChartXml(xmlText: string, workbook: Workbook, fallbackTitle: string): ParsedXlsxChart | null {
  if (typeof DOMParser === 'undefined') return null;
  const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length > 0) return null;

  const byLocal = (parent: Document | Element, name: string): Element[] => {
    const all = parent.getElementsByTagName('*');
    const out: Element[] = [];
    for (let i = 0; i < all.length; i += 1) {
      const el = all[i]!;
      if (el.localName === name) out.push(el);
    }
    return out;
  };
  const firstLocal = (parent: Document | Element, name: string): Element | undefined => byLocal(parent, name)[0];

  const barChartEl = firstLocal(doc, 'barChart') ?? firstLocal(doc, 'bar3DChart');
  const lineChartEl = firstLocal(doc, 'lineChart') ?? firstLocal(doc, 'line3DChart');
  const areaChartEl = firstLocal(doc, 'areaChart') ?? firstLocal(doc, 'area3DChart');
  const pieChartEl = firstLocal(doc, 'pieChart') ?? firstLocal(doc, 'pie3DChart');
  const doughnutEl = firstLocal(doc, 'doughnutChart');

  let kind: ParsedXlsxChart['kind'] = 'col';
  let plotContainer: Element | undefined = barChartEl;
  if (barChartEl !== undefined) {
    const dir = firstLocal(barChartEl, 'barDir')?.getAttribute('val');
    kind = dir === 'bar' ? 'bar' : 'col';
    plotContainer = barChartEl;
  } else if (lineChartEl !== undefined) {
    kind = 'line';
    plotContainer = lineChartEl;
  } else if (areaChartEl !== undefined) {
    kind = 'area';
    plotContainer = areaChartEl;
  } else if (doughnutEl !== undefined) {
    kind = 'doughnut';
    plotContainer = doughnutEl;
  } else if (pieChartEl !== undefined) {
    kind = 'pie';
    plotContainer = pieChartEl;
  }
  if (plotContainer === undefined) return null;

  const titleEl = firstLocal(doc, 'title');
  let title = '';
  if (titleEl !== undefined) {
    const tNodes = byLocal(titleEl, 't');
    title = tNodes.map((n) => n.textContent ?? '').join('').trim();
    if (title === '') {
      const vNodes = byLocal(titleEl, 'v');
      title = vNodes.map((n) => n.textContent ?? '').join('').trim();
    }
  }
  if (title === '') title = fallbackTitle;

  const readCachePoints = (container: Element | undefined): string[] => {
    if (container === undefined) return [];
    const pts = byLocal(container, 'pt');
    if (pts.length === 0) return [];
    const pairs = pts
      .map((pt, fallbackIdx) => {
        const idxAttr = pt.getAttribute('idx');
        const idx = idxAttr !== null ? Number.parseInt(idxAttr, 10) : fallbackIdx;
        const text = firstLocal(pt, 'v')?.textContent?.trim() ?? '';
        return { idx: Number.isFinite(idx) ? idx : fallbackIdx, text };
      })
      .sort((a, b) => a.idx - b.idx);
    return pairs.map((p) => p.text);
  };

  const serElements = byLocal(plotContainer, 'ser');
  const series = serElements
    .map((ser, sIdx) => {
      const txEl = firstLocal(ser, 'tx');
      const serName =
        firstLocal(txEl ?? ser, 'v')?.textContent?.trim() ||
        `계열 ${sIdx + 1}`;

      const catEl = firstLocal(ser, 'cat');
      let categories = readCachePoints(catEl);
      if (categories.length === 0 && catEl !== undefined) {
        const ref = firstLocal(catEl, 'f')?.textContent?.trim();
        if (ref !== undefined && ref !== '') {
          categories = readRangeValuesFromWorkbook(workbook, ref).map((v) => String(v));
        }
      }

      const valEl = firstLocal(ser, 'val');
      let rawVals = readCachePoints(valEl).map((t) => Number(t));
      if (rawVals.length === 0 && valEl !== undefined) {
        const ref = firstLocal(valEl, 'f')?.textContent?.trim();
        if (ref !== undefined && ref !== '') {
          rawVals = readRangeValuesFromWorkbook(workbook, ref).map((v) => Number(v));
        }
      }
      const values = rawVals.map((n) => (Number.isFinite(n) ? n : 0));
      return { name: serName, categories, values };
    })
    .filter((s) => s.values.length > 0);

  if (series.length === 0) return null;
  return { kind, title, series };
}

function countFormulas(workbook: Workbook): number {
  let count = 0;
  for (const sheet of workbook.sheets) {
    for (const row of sheet.rows) {
      for (const cell of row) {
        if (isFormula(cell.value)) count += 1;
      }
    }
  }
  return count;
}

function downloadBytes(bytes: Uint8Array, fileName: string, mediaType: string): void {
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  const blob = new Blob([buffer], { type: mediaType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1_000);
}

function exportViewFrom(
  data: Record<string, unknown>,
  fileName: string,
  byteLength: number,
  warnings: readonly string[],
): ExportView {
  const stringArray = (value: unknown): string[] => (Array.isArray(value) ? value.map((entry) => String(entry)) : []);
  const diffs = Array.isArray(data['diffs'])
    ? (data['diffs'] as Array<{ path?: string; expected?: string; actual?: string }>).map((diff) => ({
        path: String(diff.path ?? ''),
        expected: String(diff.expected ?? ''),
        actual: String(diff.actual ?? ''),
      }))
    : [];
  return {
    fileName: String(data['fileName'] ?? fileName),
    byteLength: typeof data['byteLength'] === 'number' ? data['byteLength'] : byteLength,
    durationMs: typeof data['durationMs'] === 'number' ? data['durationMs'] : 0,
    verified: data['verified'] === true,
    diffs,
    partNames: stringArray(data['partNames']),
    warnings: [...warnings],
    ...(data['preservedSheetParts'] === undefined
      ? {}
      : { preservedSheetParts: stringArray(data['preservedSheetParts']) }),
    ...(data['rewrittenParts'] === undefined ? {} : { rewrittenParts: stringArray(data['rewrittenParts']) }),
    ...(data['createdParts'] === undefined ? {} : { createdParts: stringArray(data['createdParts']) }),
    ...(data['removedParts'] === undefined ? {} : { removedParts: stringArray(data['removedParts']) }),
    ...(data['stylesPatched'] === undefined ? {} : { stylesPatched: data['stylesPatched'] === true }),
  };
}

const PlanBXlsxViewer = lazy(() => import('./components/PlanBXlsxViewer'));

export function App({ hostRef }: { readonly hostRef?: DocumentHostRef } = {}): React.JSX.Element {
  const { theme, toggleTheme } = useTheme();
  const { mode, toggle: toggleMode } = useUiMode();
  const isMobile = useMediaQuery('(max-width: 860px)');
  const developer = mode === 'developer';
  const desktop = isTauriDesktop();
  const artifactSession = useArtifactSession(hostRef, { poll: false });
  const [xlsxViewMode, setXlsxViewMode] = useState<'grid' | 'univer'>('grid');
  const lastAutoSyncedDocRef = useRef<string>('');

  const [workbook, setWorkbook] = useState<Workbook>(INITIAL_WORKBOOK);
  const [pkg, setPkg] = useState<WorkbookPackage | null>(null);
  const [fileName, setFileName] = useState('demo-workbook.xlsx');
  const [fileInfo, setFileInfo] = useState<FileInfo | null>(null);
  const [dirty, setDirty] = useState(false);
  const [sheetIndex, setSheetIndex] = useState(INITIAL_SHEET_INDEX);
  const [selection, setSelection] = useState<Selection>({ row: 1, column: 5 });
  const [rangeFocus, setRangeFocus] = useState<Selection | null>(null);
  /** 선택 종류 — 행/열 머리글 클릭으로 전체 행·열을 고른 상태인지(정확한 삽입·삭제 기준). */
  const [selectionKind, setSelectionKind] = useState<XlsxGridSelectionKind>('cell');
  const [zoom, setZoom] = useState(100);
  /** 화면 맞춤 — PPTX/DOCX를 스테이지 폭에 맞춰 줄인다(요구사항 5). */
  const [zoomFit, setZoomFit] = useState(false);
  const [panels, setPanels] = useState(loadPanels);
  const [pane, setPane] = useState<Pane>('preview');
  /** R1.3 Gate 2 — 문서 닫기(파일 메뉴 → 닫기) 상태. true면 열린 문서가 없고 시작 화면을 보여 준다. */
  const [closed, setClosed] = useState(false);
  /** R1.3 — PPTX 도형·텍스트 서식 입력 상태(툴바·컨텍스트 패널). */
  const [pptxPrst, setPptxPrst] = useState('rect');
  const [pptxFillColor, setPptxFillColor] = useState('#DDEBF7');
  const [pptxLineColor, setPptxLineColor] = useState('#2F5597');
  const [pptxLineWidth, setPptxLineWidth] = useState('1.5');
  const [pptxTextSize, setPptxTextSize] = useState('18');
  const [pptxTextColor, setPptxTextColor] = useState('#1F2937');
  /** R1.3 — DOCX 문단 서식 입력 상태. */
  const [docxFontSize, setDocxFontSize] = useState('12');
  const [docxTextColor, setDocxTextColor] = useState('#1F2937');
  /** 선택 도형의 현재 텍스트 서식(읽기 전용 inspect) — 토글 표시용. */
  const [pptxTextState, setPptxTextState] = useState<{
    readonly bold: boolean;
    readonly italic: boolean;
    readonly underline: boolean;
    readonly align: 'left' | 'center' | 'right' | 'justify' | null;
  } | null>(null);
  /** 선택 문단의 현재 서식(읽기 전용 inspect) — 토글 표시용. */
  const [docxParaState, setDocxParaState] = useState<{
    readonly bold: boolean;
    readonly italic: boolean;
    readonly underline: boolean;
    readonly align: string | null;
  } | null>(null);
  /** R1.3 — 일반 모드 컨텍스트 속성 패널(기본 닫힘, 필요할 때만 연다). */
  const [contextOpen, setContextOpen] = useState(false);
  /** R1.3 — DOCX 실제 페이지 지표(`docx.section.inspect`)와 선택 블록. */
  const [docxPage, setDocxPage] = useState<DocxPageMetrics>(() => pageMetricsFromSection(null));
  const [docxBlock, setDocxBlock] = useState<DocxBlockSelection | null>(null);
  /** XLSX 편집 메뉴가 그리드와 같은 클립보드 핸들러를 부르도록 노출된 API. */
  const xlsxEditApiRef = useRef<XlsxGridEditApi | null>(null);
  /** PPTX 도형 인라인 편집 요청(툴바 '텍스트' 버튼) — 비스 상태가 바뀔 때마다 1회 소비. */
  const [pptxEditRequest, setPptxEditRequest] = useState<{ readonly shapeId: string; readonly nonce: number } | null>(null);
  const [editText, setEditText] = useState<string | null>(null);
  const [history, setHistory] = useState<CommandResult[]>([]);
  const [activeResultId, setActiveResultId] = useState<string | null>(null);
  const [lastExport, setLastExport] = useState<ExportView | null>(null);
  const [notice, setNotice] = useState<Notice | null>(null);
  const [commandOpen, setCommandOpen] = useState(false);
  const [dragging, setDragging] = useState(false);
  const [busy, setBusy] = useState(false);
  const [officeDoc, setOfficeDoc] = useState<OfficeDocument | null>(null);
  const [officeGroup, setOfficeGroup] = useState(0);
  /** 마지막으로 저장(또는 열기 직후)한 문서 표식(리비전·내용 지문) — 저장 배지 판정 기준(R1.1 Q11/D3). */
  const [officeSaved, setOfficeSaved] = useState<OfficeSaveMark | null>(null);
  const [officeSourceBytes, setOfficeSourceBytes] = useState(0);
  const [officeTick, setOfficeTick] = useState(0);
  const [selectedNode, setSelectedNode] = useState<{ id: string; target?: InspectTarget } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  /**
   * 플랫폼별 파일 접근 (WO-0005B B505) — 웹(다운로드·input)과 데스크톱(네이티브 대화상자·FS
   * 플러그인)의 **유일한 분기**다. 엔진·UI·명령 실행 경로는 두 런타임이 같다.
   */
  const fileAccess = useMemo<FileAccessAdapter>(() => {
    if (isTauriRuntime()) {
      return createLazyDesktopFileAccess(async () => (await import('./lib/platform/tauri-bridge')).loadTauriFileAccess());
    }
    /*
     * 웹은 기존 사용자 동선 그대로 `<a download>`로 내려보낸다(WO-UI-0001 §7).
     * 이 경로는 저장 성공만 알리고 취소/실패를 알 수 없어 `confirmation: 'download'`로 기록된다.
     * File System Access API(showSaveFilePicker) 경로는 어댑터(`createWebFileAccess({ savePicker })`)에
     * 구현되어 있고 쓰기 완료(`written`)·취소(`canceled`)를 판정하지만, 제품 배선은 웹 저장 의미
     * 자체를 바꾸는 결정(D04 — 원본 덮어쓰기·자동 저장 범위)이라 PO 승인 전에는 켜지 않는다.
     */
    return createWebFileAccess({ download: downloadBytes });
  }, []);

  /* ── WO-0003B 상태 (B305~B313) ─────────────────────────────────── */
  const [paneWidths, setPaneWidths] = useState(loadPaneWidths);
  /* ── R1.1 D-1·D-7: XLSX 계약 세션(XlsxDocument) ───────────────────
   * Workbench의 모든 XLSX 편집은 `XlsxDocument.execute`(등록 함수 20)를 지난다.
   * 세션은 상태(ref)로 들고, 화면 상태(`workbook`·`pkg`)는 실행 뒤 `doc.model()`·
   * `doc.workbookPackage()`로 맞춘다. Undo/Redo·저장 배지는 엔진 히스토리와 커널 리비전
   * (`markSaved`)에서만 파생한다(워크벤치 스냅샷 히스토리 제거).
   */
  const xlsxDocRef = useRef<XlsxDocument | null>(null);
  /** 마지막으로 연 원본 파일 바이트 — 첫 세션을 원본 패키지 그대로 열기 위한 것. */
  const xlsxSourceBytesRef = useRef<Uint8Array | null>(null);
  /** 마지막 저장본 표식(세션 리비전 + 파트 내용 지문) — dirty 판정 기준(Q3·Q11). null이면 아직 저장본이 없다(새 문서). */
  const xlsxSavedMarkRef = useRef<OfficeSaveMark | null>(null);
  /** 다음 XLSX 편집 앞에서 병합 체인을 끊어야 하는가(D-7 종료 조건 5 — 선택·탭·모드·저장 경계). */
  const xlsxBreakChainRef = useRef(true);
  /** 세션을 연 뒤 `runCommand` 레거시 경로가 상태를 바꿨는가 — true면 세션을 현재 상태로 다시 연다. */
  const xlsxStateDirtyRef = useRef(false);
  const xlsxStateRef = useRef({ workbook, pkg, fileName });
  xlsxStateRef.current = { workbook, pkg, fileName };
  const dirtyRef = useRef(dirty);
  dirtyRef.current = dirty;
  const [xlsxHistory, setXlsxHistory] = useState<HistoryState>(emptyHistory());
  const [officeHistory, setOfficeHistory] = useState<HistoryState | null>(null);

  // R1.3 — DOCX 페이지 크기·여백은 엔진 읽기(`docx.section.inspect`)가 정본이다. 편집(리비전)마다 다시 읽는다.
  useEffect(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx') {
      setDocxPage(pageMetricsFromSection(null));
      return;
    }
    let cancelled = false;
    void officeDoc
      .execute('docx.section.inspect', {})
      .then((result) => {
        if (cancelled) return;
        const sections = result.ok ? (result.value as { sections?: ReadonlyArray<{ pageSize: { width: number; height: number; orientation?: string | null } | null; margins: Record<string, number> | null }> }).sections : undefined;
        setDocxPage(pageMetricsFromSection(sections?.[0] ?? null));
      })
      .catch(() => {
        if (!cancelled) setDocxPage(pageMetricsFromSection(null));
      });
    return () => {
      cancelled = true;
    };
  }, [officeDoc, officeGroup, officeTick]);

  /** 레거시 경로가 상태를 바꿨을 때 세션을 버린다 — 다음 보장 시 현재 상태에서 다시 연다. */
  const invalidateXlsxDoc = useCallback(() => {
    xlsxDocRef.current = null;
    xlsxStateDirtyRef.current = true;
  }, []);

  /** 현재 XLSX 문서의 계약 세션 — 없거나 상태와 어긎나면 원본 바이트·현재 상태에서 다시 연다. */
  const ensureXlsxDoc = useCallback(async (): Promise<XlsxDocument> => {
    const current = xlsxStateRef.current;
    const existing = xlsxDocRef.current;
    if (existing !== null && existing.model() === current.workbook) return existing;
    const { XlsxDocument: XlsxSession } = await import('@pkpilot0026/xlsx/session');
    const reuseSource =
      existing === null && !xlsxStateDirtyRef.current && xlsxSourceBytesRef.current !== null;
    let bytes: Uint8Array;
    if (reuseSource && xlsxSourceBytesRef.current !== null) {
      bytes = xlsxSourceBytesRef.current;
    } else if (current.pkg !== null) {
      const report = await exportWorkbookPackage(current.pkg, current.workbook, {
        fileName: current.fileName,
        verify: false,
      });
      bytes = report.bytes;
    } else {
      bytes = writeXlsxBrowser(current.workbook);
    }
    const doc = XlsxSession.open(bytes, { documentId: documentIdFor(current.fileName, bytes) });
    xlsxDocRef.current = doc;
    xlsxStateDirtyRef.current = false;
    // 깨끗한(저장본과 같은) 상태에서 처음 세션을 열면 그 리비전·지문이 저장 기준점이다.
    if (dirtyRef.current === false && xlsxSavedMarkRef.current === null) {
      xlsxSavedMarkRef.current = { revision: doc.revision.revision, digest: doc.contentDigest() };
    }
    return doc;
  }, []);

  /** 세션 실행 결과를 화면 상태로 동기화한다 — dirty는 저장본 리비전·내용 지문과의 비교로만 정한다. */
  const syncXlsxFromDoc = useCallback((doc: XlsxDocument) => {
    const current = xlsxStateRef.current;
    setWorkbook(doc.model());
    setPkg(doc.workbookPackage(current.fileName));
    xlsxStateDirtyRef.current = false;
    const saved = xlsxSavedMarkRef.current;
    setDirty(
      saved === null
        ? true
        : isOfficeDirty({
            currentRevision: doc.revision.revision,
            savedRevision: saved.revision,
            currentDigest: doc.contentDigest(),
            savedDigest: saved.digest,
          }),
    );
  }, []);

  /** `xlsx.history.state`(읽기, D-8 mutates:false)로 히스토리 표시를 맞춘다. */
  const refreshXlsxHistory = useCallback(async (doc: XlsxDocument): Promise<void> => {
    const result = await doc.execute<HistoryState>({ functionId: 'xlsx.history.state', request: {} });
    if (result.ok) setXlsxHistory(result.value);
  }, []);

  /** 포커스·선택·탭·모드 전환 경계 — 다음 편집이 앞 단위와 병합되지 않게 한다(D-7 종료 조건 5). */
  const markXlsxBoundary = useCallback(() => {
    xlsxBreakChainRef.current = true;
  }, []);

  /** 다음 XLSX 편집 명령의 히스토리 힌트 — 경계 뒤 첫 명령에는 breakChain을 싣는다. */
  const takeXlsxHistory = useCallback((label: string, targetRef: string, mergeKey?: string): HistoryOptions => {
    const breakChain = xlsxBreakChainRef.current;
    xlsxBreakChainRef.current = false;
    return {
      label,
      targetRef,
      ...(mergeKey === undefined ? {} : { mergeKey, coalesce: true }),
      ...(breakChain ? { breakChain: true } : {}),
    };
  }, []);
  const [transaction, setTransaction] = useState<TransactionSession | null>(null);
  const [slideSize, setSlideSize] = useState({ widthIn: 12191695 / 914400, heightIn: 6858000 / 914400 });
  const [batchOutcome, setBatchOutcome] = useState<BatchRunOutcome | null>(null);
  const [batchRunning, setBatchRunning] = useState(false);

  /* ── WO-UI-0001 Phase 1: 공통 Document Guard(P0 데이터 손실 방지) ─────
   *
   *  · 네 이탈 경로(새 문서·열기·드롭·닫기)가 같은 판단(`evaluateGuard`)을 쓴다.
   *  · 저장은 `SaveGate`로 한 번에 하나만 돌고, 실패·취소에는 Dirty를 풀지 않는다.
   *  · 실패 알림은 자동 소멸하지 않는 `saveAlert`(상태바 `notice`와 다른 채널)로 띄운다.
   */
  /** PPTX·DOCX 런 입력칸에만 있는(엔진에 아직 반영 안 된) 텍스트 보유 여부. */
  const [officeDraftPending, setOfficeDraftPending] = useState(false);
  /** 다음 PPTX·DOCX 편집 앞에서 병합 체인을 끊어야 하는가(D-7 종료 조건 — 편집 세션·저장 경계). */
  const officeBreakChainRef = useRef(true);
  /** 저장 직전 미적용 런 입력을 반영하는 훅(OfficeDocumentView가 등록). */
  const officeFlushRef = useRef<(() => Promise<boolean>) | null>(null);
  /** 현재 리비전이 마지막 저장본과 다르면 Dirty — 트랜잭션 commit/abort·undo 뒤에도 정확하다. */
  const officeDirty = isOfficeDirty({
    currentRevision: officeDoc === null ? null : officeDoc.revision(),
    savedRevision: officeSaved?.revision ?? null,
    currentDigest: officeDoc === null ? null : officeDoc.contentDigest(),
    savedDigest: officeSaved?.digest ?? null,
    draftPending: officeDraftPending,
  });
  const dirtyNow = closed ? false : officeDoc === null ? dirty : officeDirty;
  const [saving, setSaving] = useState(false);
  const [saveAlert, setSaveAlert] = useState<{ readonly message: string } | null>(null);
  const [guard, setGuard] = useState<{ readonly action: GuardActionKind; readonly error: string | null } | null>(null);
  /**
   * 모드 전환 게이트 — 열린 Transaction을 남긴 채 일반 모드로 넘어가면 제어가 사라져 편집이
   * 갇히고 저장이 막힌다(F3 RC4). 편집을 암묵적으로 커밋·폐기하지 않고 사용자가 고른 종료를
   * 받은 뒤에만 전환한다.
   */
  const [modeGate, setModeGate] = useState<{ readonly error: string | null } | null>(null);
  /** R2.0 선택 모듈 — MCP 연동 설정 패널 열림(기본 꺼짐, 독립 실행과 무관). */
  const [mcpOpen, setMcpOpen] = useState(false);
  /**
   * R2.0 P1-1 — XLSX 원본 바이트의 내용 지문(`sha256:<64hex>`).
   * XLSX 세션(`xlsxDocRef`)은 첫 편집 때 지연 생성되므로, 열기 직후에도 허용 파일 등록에 쓸
   * 내용 지문을 원본 바이트에서 바로 계산해 둔다(호스트의 "사용자가 연 파일" 원장과 같은 값).
   */
  const [xlsxSourceDigest, setXlsxSourceDigest] = useState<string | null>(null);
  useEffect(() => {
    const bytes = xlsxSourceBytesRef.current;
    if (officeDoc !== null || bytes === null) {
      setXlsxSourceDigest(null);
      return;
    }
    let cancelled = false;
    void sha256Hex(bytes).then((hex) => {
      if (!cancelled) setXlsxSourceDigest(`sha256:${hex}`);
    });
    return () => {
      cancelled = true;
    };
  }, [officeDoc, fileName, fileInfo]);
  /* R2.0 선택 모듈 — 세션 파일 등록 후보(현재 열린 문서). 파일 경로·문서 바이트는 넘기지 않는다. */
  const mcpIdentity = officeDoc !== null ? officeDoc.identity : (xlsxDocRef.current?.identity ?? null);
  const mcpRevision =
    officeDoc !== null ? officeDoc.revision() : (xlsxDocRef.current?.revision.revision ?? null);
  const mcpCurrentFile: McpRegisterFileRequest | null = closed
    ? null
    : {
        documentId: mcpIdentity?.documentId ?? null,
        fileName,
        byteLength: mcpIdentity?.byteLength ?? xlsxSourceBytesRef.current?.byteLength ?? fileInfo?.bytes ?? 0,
        revision: mcpRevision,
        originalDigest: mcpIdentity?.contentHash ?? xlsxSourceDigest ?? null,
      };
  const saveGateRef = useRef<SaveGate>(new SaveGate());
  const pendingRef = useRef<{ run: () => void | Promise<void> } | null>(null);
  const closeApprovedRef = useRef(false);
  /* 현재상태 스넵샷 — beforeunload·Tauri close 핸들러가 stale closure 없이 읽는다. */
  const guardStateRef = useRef({ dirty: dirtyNow, saving, transactionActive: transaction !== null });
  guardStateRef.current = { dirty: dirtyNow, saving, transactionActive: transaction !== null };

  const raiseSaveAlert = useCallback((message: string) => setSaveAlert({ message }), []);

  /**
   * 승인된 창 닫기 — 실패하면 **소리 내어** 알리고 다시 시도할 수 있게 승인 플래그를 되돌린다(F2).
   * `close()` 거절을 `void`로 흘리면 창이 닫히지 않은 것을 아무도 모른다.
   * 승인 플래그를 되돌려 두므로 다음 닫기 요청은 다시 3-way 확인을 거친다(그게 재시도 경로다).
   */
  const closeWindow = useCallback(async (): Promise<void> => {
    if (!isTauriRuntime()) return;
    closeApprovedRef.current = true;
    try {
      await requestDesktopClose();
    } catch (cause) {
      closeApprovedRef.current = false;
      setNotice({ kind: 'error', text: closeFailureMessage(cause) });
    }
  }, []);

  /** 이탈 경로 하나를 Guard에 통과시키고, 허용되면 실제 동작을 실행한다. */
  const requestGuarded = useCallback((action: GuardActionKind, run: () => void | Promise<void>): void => {
    const decision = evaluateGuard(guardStateRef.current, action);
    if (decision.kind === 'proceed') {
      void run();
      return;
    }
    if (decision.kind === 'blocked') {
      setNotice({ kind: 'error', text: GUARD_BLOCK_MESSAGE[decision.reason] });
      return;
    }
    pendingRef.current = { run };
    setGuard({ action, error: null });
  }, []);

  // 창 닫기 — 웹은 beforeunload로 이탈만 붙잡고(브라우저가 문구·UI를 쥔다),
  // 데스크톱은 Tauri close event를 막고 앱 안 3-way 다이얼로그로 되돌린다(§7).
  const shouldBlockClose = useCallback(
    () =>
      !closeApprovedRef.current &&
      (guardStateRef.current.dirty || guardStateRef.current.saving || guardStateRef.current.transactionActive),
    [],
  );

  useEffect(() => registerBeforeUnloadGuard(shouldBlockClose), [shouldBlockClose]);

  useEffect(() => {
    let dispose: (() => void) | null = null;
    let cancelled = false;
    void registerDesktopCloseGuard({
      shouldBlock: shouldBlockClose,
      onBlocked: () =>
        requestGuarded('close', async () => {
          await closeWindow();
        }),
    })
      .then((off) => {
        if (cancelled) off();
        else dispose = off;
      })
      .catch((cause: unknown) => {
        /*
         * 구독에 실패하면 창 닫기 보호가 아예 없어진다 — 조용히 삼키면 사용자는 미저장 변경이
         * 있는 채로 창이 그냥 닫히는 것을 경험한다. 실패 자체를 알린다(F2).
         */
        setNotice({
          kind: 'error',
          text: `창 닫기 보호를 시작하지 못했습니다 — 미저장 변경이 있으면 앱에서 먼저 저장하세요(${closeFailureMessage(cause)})`,
        });
      });
    return () => {
      cancelled = true;
      dispose?.();
    };
  }, [closeWindow, requestGuarded, shouldBlockClose]);

  useEffect(() => {
    try {
      localStorage.setItem(PANE_WIDTH_KEY, JSON.stringify(paneWidths));
    } catch {
      /* 저장 불가 환경은 무시 */
    }
  }, [paneWidths]);

  useEffect(() => {
    try {
      localStorage.setItem(PANELS_KEY, JSON.stringify(panels));
    } catch {
      /* 저장 불가 환경은 무시 */
    }
  }, [panels]);

  const sheet = workbook.sheets[sheetIndex] ?? workbook.sheets[0];
  const summary = useMemo(() => workbookSummary(workbook), [workbook]);
  const formulas = useMemo(() => countFormulas(workbook), [workbook]);
  const selectedCell = sheet === undefined ? undefined : sheet.rows[selection.row]?.[selection.column];
  const range: CellRange = useMemo(() => rangeFromPositions(selection, rangeFocus ?? selection), [
    rangeFocus,
    selection,
  ]);
  const rangeText = rangeAddress(range);

  useEffect(() => {
    if (sheetIndex >= workbook.sheets.length) setSheetIndex(Math.max(0, workbook.sheets.length - 1));
  }, [sheetIndex, workbook.sheets.length]);

  // 상태바 알림은 6초 뒤 지운다(오류는 조금 더 오래 남긴다).
  useEffect(() => {
    if (notice === null) return;
    const timer = setTimeout(() => setNotice(null), notice.kind === 'error' ? 12_000 : 6_000);
    return () => clearTimeout(timer);
  }, [notice]);

  const applyWorkbook = useCallback(
    (next: Workbook, options: { markDirty?: boolean; file?: FileInfo; notice?: Notice } = {}) => {
      setWorkbook(next);
      if (options.file !== undefined) setFileInfo(options.file);
      if (options.markDirty === true) setDirty(true);
      if (options.file !== undefined) setDirty(false);
      if (options.notice !== undefined) setNotice(options.notice);
    },
    [],
  );

  /* ── 되돌리기(B312) · 배치(B311) ──────────────────────────────── */

  const readOfficeHistory = useCallback(async (doc: OfficeDocument): Promise<void> => {
    try {
      const result = await doc.execute(`${doc.kind}.history.state`, {});
      if (result.ok) setOfficeHistory(result.value as HistoryState);
    } catch {
      setOfficeHistory(null);
    }
  }, []);

  const applyOfficeEdit = useCallback(
    async (
      functionId: string,
      request: unknown,
      history?: HistoryOptions,
    ): Promise<Awaited<ReturnType<OfficeDocument['execute']>>> => {
      if (officeDoc === null) throw new Error('문서가 열려 있지 않습니다.');
      // 트랜잭션 중이면 스테이징 래퍼를 ExecutionResult로 복원한다(lib/office-edit).
      return applyOfficeDocumentEdit(officeDoc, transaction?.id ?? null, functionId, request, history);
    },
    [officeDoc, transaction],
  );

  /** 편집 세션 경계 — 다음 Office 편집의 Undo 병합 체인을 끊는다(D-7). */
  const markOfficeBoundary = useCallback(() => {
    officeBreakChainRef.current = true;
  }, []);

  /**
   * R1.1 M-1 직접 편집 op 실행기 — PPTX·DOCX 인라인 편집·도형 조작을 한 길로 태운다.
   *
   * R1.1 M-2·M-3 교정: 단일 op(split 1회·merge 1회·text.edit 1회)는 엔진 명령 1회 직접 실행 =
   * Undo 1단계. 복수 op(예: 텍스트 수정 직후 Enter → text.edit + split)는 엔진 트랜잭션으로
   * 원자 실행해 한 동작 = Undo 1단계, 중간 실패 시 abort로 문서 무변경을 보장한다(lib/office-edit).
   * 경계 뒤 첫 op(또는 트랜잭션 커밋)에는 `breakChain`을 실어 지난 편집 단위와 합쳐지지 않게 한다(D-7).
   */
  const runOfficeOps: RunOfficeOps = useCallback(
    async (ops: readonly OfficeOp[]) => {
      if (officeDoc === null) {
        return { ok: false, results: [], error: { code: 'NO_DOCUMENT', message: '문서가 열려 있지 않습니다.' } };
      }
      const breakChain = officeBreakChainRef.current;
      officeBreakChainRef.current = false;
      const outcome = await runOfficeOpsWithDocument(officeDoc, ops, {
        stagedTransactionId: transaction?.id ?? null,
        breakChain,
      });
      // 엔진 상태(성공 반영·중간 실패 abort 복원)를 화면에 다시 읽힌다.
      officeDoc.refresh();
      setOfficeTick((tick) => tick + 1);
      if (!outcome.ok) {
        const error = outcome.error;
        const label = error?.label ?? ops[Math.max(0, outcome.results.length - 1)]?.label ?? ops[ops.length - 1]?.label ?? '편집';
        setNotice({ kind: 'error', text: `${label} 실패: ${error?.message ?? '알 수 없는 오류'}` });
        void readOfficeHistory(officeDoc);
        return outcome;
      }
      if (ops.some((op) => op.functionId === 'pptx.shape.delete')) setSelectedNode(null);
      const label = ops[ops.length - 1]?.label ?? '편집';
      const changedParts = outcome.changedParts?.length ?? 0;
      const revisionAfter = outcome.revisionAfter ?? officeDoc.revision();
      setNotice({
        kind: 'ok',
        text: developer
          ? `${label} · 파트 ${changedParts}개 갱신 · 리비전 ${revisionAfter.slice(0, 22)}…`
          : `${label} 완료`,
      });
      void readOfficeHistory(officeDoc);
      return outcome;
    },
    [developer, officeDoc, readOfficeHistory, transaction],
  );

  const undoAction = useCallback(async (): Promise<void> => {
    if (officeDoc === null) {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<UndoRedoResult>({ functionId: 'xlsx.history.undo', request: {} });
        if (!result.ok) {
          setNotice({ kind: 'error', text: `실행 취소 실패: ${result.error.code} — ${result.error.message}` });
          return;
        }
        const value = result.value;
        setXlsxHistory(value.history);
        if (value.ok) {
          syncXlsxFromDoc(doc);
          setSelectedNode(null);
          markXlsxBoundary();
          setNotice({ kind: 'ok', text: `실행 취소 — ${value.label ?? '변경'}` });
        } else {
          setNotice({ kind: 'error', text: value.error?.message ?? '되돌릴 편집이 없습니다.' });
        }
      } catch (cause) {
        setNotice({ kind: 'error', text: `실행 취소 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
      }
      return;
    }
    setBusy(true);
    try {
      const result = await officeDoc.execute(`${officeDoc.kind}.history.undo`, {});
      if (!result.ok) {
        setNotice({ kind: 'error', text: `실행 취소 실패: ${result.error.code} — ${result.error.message}` });
        return;
      }
      officeDoc.refresh();
      setOfficeTick((tick) => tick + 1);
      setNotice({ kind: 'ok', text: '실행 취소했습니다(엔진 히스토리).' });
      void readOfficeHistory(officeDoc);
    } finally {
      setBusy(false);
    }
  }, [ensureXlsxDoc, markXlsxBoundary, officeDoc, readOfficeHistory, syncXlsxFromDoc]);

  const redoAction = useCallback(async (): Promise<void> => {
    if (officeDoc === null) {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<UndoRedoResult>({ functionId: 'xlsx.history.redo', request: {} });
        if (!result.ok) {
          setNotice({ kind: 'error', text: `다시 실행 실패: ${result.error.code} — ${result.error.message}` });
          return;
        }
        const value = result.value;
        setXlsxHistory(value.history);
        if (value.ok) {
          syncXlsxFromDoc(doc);
          setSelectedNode(null);
          markXlsxBoundary();
          setNotice({ kind: 'ok', text: `다시 실행 — ${value.label ?? '변경'}` });
        } else {
          setNotice({ kind: 'error', text: value.error?.message ?? '다시 실행할 편집이 없습니다.' });
        }
      } catch (cause) {
        setNotice({ kind: 'error', text: `다시 실행 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
      }
      return;
    }
    setBusy(true);
    try {
      const result = await officeDoc.execute(`${officeDoc.kind}.history.redo`, {});
      if (!result.ok) {
        setNotice({ kind: 'error', text: `다시 실행 실패: ${result.error.code} — ${result.error.message}` });
        return;
      }
      officeDoc.refresh();
      setOfficeTick((tick) => tick + 1);
      setNotice({ kind: 'ok', text: '다시 실행했습니다(엔진 히스토리).' });
      void readOfficeHistory(officeDoc);
    } finally {
      setBusy(false);
    }
  }, [ensureXlsxDoc, markXlsxBoundary, officeDoc, readOfficeHistory, syncXlsxFromDoc]);

  const beginTransaction = useCallback(async (): Promise<void> => {
    // 트랜잭션 제어는 개발자 모드 전용이다 — 일반 모드에는 버튼도 없지만, 호출 경로도 닫아 둔다(F3).
    if (officeDoc === null || !developer) return;
    setBusy(true);
    try {
      const result = await officeDoc.execute(`${officeDoc.kind}.transaction.begin`, {});
      if (!result.ok) {
        setNotice({ kind: 'error', text: `트랜잭션 시작 실패: ${result.error.code} — ${result.error.message}` });
        return;
      }
      const status = result.value as { transactionId: string };
      setTransaction({ id: status.transactionId, staged: 0 });
      // 내부 트랜잭션 ID는 화면에 쓰지 않는다 — 모드를 내린 뒤 알림에 남으면 일반 모드에
      // 내부 식별자가 노출된다(WO-R10-HOTFIX-B-RC4-MODE). ID는 상태에만 보관한다.
      setNotice({
        kind: 'ok',
        text: '트랜잭션을 시작했습니다 — 편집을 모아 한 번에 커밋합니다.',
      });
    } finally {
      setBusy(false);
    }
  }, [developer, officeDoc]);

  /**
   * 열린 Transaction을 명시적으로 끝낸다. 반환값은 "끝났는가" — 모드 전환 게이트가 이 값으로
   * 전환 여부를 정한다(실패했는데 모드를 내리면 편집이 다시 갇힌다).
   */
  const finishTransaction = useCallback(
    async (commit: boolean): Promise<boolean> => {
      if (officeDoc === null || transaction === null) return false;
      setBusy(true);
      try {
        const result = await officeDoc.execute(`${officeDoc.kind}.transaction.${commit ? 'commit' : 'abort'}`, {
          transactionId: transaction.id,
        });
        if (!result.ok) {
          setNotice({ kind: 'error', text: `트랜잭션 ${commit ? '커밋' : '취소'} 실패: ${result.error.code} — ${result.error.message}` });
          return false;
        }
        const value = result.value as { operations?: number; undoPointCreated?: boolean; changedParts?: readonly string[] };
        setTransaction(null);
        officeDoc.refresh();
        setOfficeTick((tick) => tick + 1);
        setNotice({
          kind: 'ok',
          text: commit
            ? `트랜잭션 커밋 — ${value.operations ?? 0}개 명령 · ${value.changedParts?.length ?? 0}파트${value.undoPointCreated === false ? ' (변경 없음)' : ' · 되돌리기 1단계'}`
            : '트랜잭션을 취소하고 시작 시점으로 되돌렸습니다.',
        });
        void readOfficeHistory(officeDoc);
        return true;
      } catch (cause) {
        // 예외로 끝나도 "끝났다"고 답하지 않는다 — 게이트가 열린 채로 남아 사용자가 다시 고른다.
        setNotice({ kind: 'error', text: `트랜잭션 ${commit ? '커밋' : '취소'} 중 예외: ${cause instanceof Error ? cause.message : String(cause)}` });
        return false;
      } finally {
        setBusy(false);
      }
    },
    [officeDoc, readOfficeHistory, transaction],
  );

  /**
   * 일반/개발자 모드 전환 요청 — 열린 Transaction이 있으면 전환하지 않고 종료 안내를 띄운다.
   * 개발자 모드 전용 제어(커밋/취소)가 사라진 일반 모드에서 편집이 갇히던 경로를 닫는다.
   */
  const requestModeToggle = useCallback((): void => {
    markXlsxBoundary();
    if (transaction !== null) {
      setModeGate({ error: null });
      return;
    }
    toggleMode();
  }, [markXlsxBoundary, toggleMode, transaction]);

  /** 모드 전환 게이트의 선택 실행 — 사용자가 고른 종료가 성공한 뒤에만 일반 모드로 넘어간다. */
  const resolveModeGate = useCallback(
    async (choice: 'commit' | 'abort' | 'cancel'): Promise<void> => {
      if (choice === 'cancel') {
        setModeGate(null);
        return;
      }
      const commit = choice === 'commit';
      const finished = await finishTransaction(commit);
      if (!finished) {
        setModeGate({
          error: commit
            ? '커밋하지 못했습니다 — 편집 내용은 그대로 남아 있습니다. 다시 시도하거나 되돌리기를 골라 주세요.'
            : '되돌리지 못했습니다 — 편집 내용은 그대로 남아 있습니다. 다시 시도하거나 반영을 골라 주세요.',
        });
        return;
      }
      setModeGate(null);
      // 개발자 모드에서 내려올 때만 토글한다(다른 경로로 일반 모드에 와 있던 경우 되돌리지 않는다).
      if (developer) toggleMode();
      // 일반 모드에서도 읽히는 문장으로 남긴다 — 내부 트랜잭션 용어·ID를 끌고 가지 않는다.
      setNotice({
        kind: 'ok',
        text: commit
          ? '편집 내용을 반영하고 일반 모드로 전환했습니다.'
          : '편집 내용을 시작 시점으로 되돌리고 일반 모드로 전환했습니다.',
      });
    },
    [developer, finishTransaction, toggleMode],
  );

  const startResize = useCallback(
    (side: 'explorer' | 'inspector') => (event: React.PointerEvent<HTMLDivElement>): void => {
      event.preventDefault();
      const startX = event.clientX;
      const startWidth = paneWidths[side];
      const limits = PANE_LIMITS[side];
      const move = (moveEvent: PointerEvent): void => {
        const delta = side === 'explorer' ? moveEvent.clientX - startX : startX - moveEvent.clientX;
        const next = Math.min(Math.max(startWidth + delta, limits[0]), limits[1]);
        setPaneWidths((current) => ({ ...current, [side]: next }));
      };
      const up = (): void => {
        window.removeEventListener('pointermove', move);
        window.removeEventListener('pointerup', up);
      };
      window.addEventListener('pointermove', move);
      window.addEventListener('pointerup', up);
    },
    [paneWidths],
  );

  const runBatch = useCallback(
    async (steps: readonly BatchStep[], atomicity: BatchAtomicity): Promise<void> => {
      setBatchRunning(true);
      try {
        if (officeDoc !== null) {
          const operations = steps.map((step, index) => ({
            operationId: `op-${index + 1}`,
            functionId: step.command.trim(),
            request: parseJsonObject(step.request, `단계 ${index + 1}`),
          }));
          const result = await officeDoc.execute(`${officeDoc.kind}.batch.execute`, {
            operations,
            atomicity,
            conflictScope: 'object',
          });
          if (!result.ok) {
            setBatchOutcome({
              committed: false,
              atomicity,
              summary: `배치 실패 — ${result.error.code}: ${result.error.message}`,
              steps: steps.map((step, index) => ({
                id: step.id,
                label: `${index + 1}. ${step.command}`,
                ok: false,
                skipped: false,
                summary: `${result.error.code}: ${result.error.message}`,
              })),
            });
            return;
          }
          const value = result.value as {
            readonly committed: boolean;
            readonly results: ReadonlyArray<{
              readonly ok: boolean;
              readonly error?: { readonly code: string; readonly message: string };
              readonly meta: { readonly changedParts: readonly string[] };
            }>;
            readonly changedParts: readonly string[];
            readonly revisionAfter: string;
            readonly skipped?: readonly string[];
          };
          const skipped = new Set(value.skipped ?? []);
          officeDoc.refresh();
          setOfficeTick((tick) => tick + 1);
          setBatchOutcome({
            committed: value.committed,
            atomicity,
            revisionAfter: value.revisionAfter,
            summary: `배치 ${value.committed ? '커밋' : '롤백'} · 파트 ${value.changedParts.length}개 · 리비전 ${value.revisionAfter.slice(0, 18)}…`,
            steps: steps.map((step, index) => {
              const entry = value.results[index];
              const wasSkipped = skipped.has(`op-${index + 1}`);
              return {
                id: step.id,
                label: `${index + 1}. ${step.command}`,
                ok: entry?.ok === true,
                skipped: wasSkipped,
                summary: wasSkipped
                  ? '원자성 실패로 실행하지 않음'
                  : entry === undefined
                    ? '결과 없음'
                    : entry.ok
                      ? `파트 ${entry.meta.changedParts.length}개 갱신`
                      : `${entry.error?.code ?? 'ERROR'}: ${entry.error?.message ?? ''}`,
              };
            }),
          });
          void readOfficeHistory(officeDoc);
          return;
        }

        // R1.1 — XLSX 배치도 계약 세션을 지난다: 매핑된 편집은 한 트랜잭션(1 Undo 단위),
        // 읽기 명령은 `runCommand`로 현재 세션 상태를 읽는다. all-or-nothing 실패는 abort로 되돌린다.
        const doc = await ensureXlsxDoc();
        const begin = await doc.execute<{ transactionId: string }>({
          functionId: 'xlsx.transaction.begin',
          request: {},
        });
        if (!begin.ok) {
          setBatchOutcome({
            committed: false,
            atomicity,
            summary: `배치 실패 — ${begin.error.code}: ${begin.error.message}`,
            steps: [],
          });
          return;
        }
        const transactionId = begin.value.transactionId;
        let failed = false;
        const outcomes: BatchStepOutcome[] = [];
        for (const [index, step] of steps.entries()) {
          const label = `${index + 1}. ${step.command}`;
          if (failed && atomicity === 'all-or-nothing') {
            outcomes.push({ id: step.id, label, ok: false, skipped: true, summary: '앞 단계 실패로 실행하지 않음' });
            continue;
          }
          try {
            const args = argsRecord(step);
            const currentSheet = doc.model().sheets[sheetIndex]?.name ?? doc.model().sheets[0]?.name ?? '';
            const plan = mapXlsxCommand(step.command, args, doc.model(), currentSheet);
            if (plan !== null) {
              let stepOk = true;
              let summary = '';
              for (const [opIndex, op] of plan.ops.entries()) {
                const applied = await doc.execute<{ result: unknown }>({
                  functionId: 'xlsx.transaction.apply',
                  request: {
                    transactionId,
                    operationId: `op-${index + 1}-${opIndex + 1}`,
                    functionId: op.functionId,
                    request: op.request,
                  },
                });
                if (!applied.ok) {
                  stepOk = false;
                  summary = `${applied.error.code}: ${applied.error.message}`;
                  break;
                }
                if (opIndex === plan.ops.length - 1) summary = plan.describe([applied.value.result]).summary;
              }
              if (!stepOk) failed = true;
              outcomes.push({ id: step.id, label, ok: stepOk, skipped: false, summary });
            } else if (step.command === 'chart-title' || step.command === 'table-update') {
              failed = true;
              outcomes.push({
                id: step.id,
                label,
                ok: false,
                skipped: false,
                summary: '패키지 파트 편집은 배치에서 실행할 수 없습니다 — 단일 명령으로 실행해 주세요.',
              });
            } else {
              const outcome = await runCommand(step.command, args, {
                workbook: doc.model(),
                fileName,
                currentSheet,
                package: doc.workbookPackage(fileName),
              });
              const ok = outcome.result.status === 'ok';
              if (!ok) failed = true;
              outcomes.push({ id: step.id, label, ok, skipped: false, summary: outcome.result.summary });
            }
          } catch (cause) {
            failed = true;
            outcomes.push({
              id: step.id,
              label,
              ok: false,
              skipped: false,
              summary: cause instanceof Error ? cause.message : String(cause),
            });
          }
        }
        const rolledBack = failed && atomicity === 'all-or-nothing';
        if (rolledBack) {
          await doc.execute({ functionId: 'xlsx.transaction.abort', request: { transactionId } });
        } else {
          const commit = await doc.execute<{ changedParts?: readonly string[]; revisionAfter?: string }>({
            functionId: 'xlsx.transaction.commit',
            request: { transactionId },
            history: takeXlsxHistory('배치 실행', 'xlsx:workbook'),
          });
          if (!commit.ok) {
            setBatchOutcome({
              committed: false,
              atomicity,
              summary: `배치 실패 — ${commit.error.code}: ${commit.error.message}`,
              steps: outcomes,
            });
            return;
          }
        }
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        setBatchOutcome({
          committed: !rolledBack,
          atomicity,
          summary: rolledBack
            ? '배치 실패 — 원자성 설정에 따라 문서를 시작 상태로 되돌렸습니다.'
            : `배치 ${outcomes.filter((entry) => entry.ok).length}/${steps.length}단계 성공`,
          steps: outcomes,
        });
      } catch (cause) {
        setBatchOutcome({
          committed: false,
          atomicity,
          summary: `배치 실패 — ${cause instanceof Error ? cause.message : String(cause)}`,
          steps: [],
        });
      } finally {
        setBatchRunning(false);
      }
    },
    [
      ensureXlsxDoc,
      fileName,
      officeDoc,
      readOfficeHistory,
      refreshXlsxHistory,
      sheetIndex,
      syncXlsxFromDoc,
      takeXlsxHistory,
    ],
  );

  const selectSheet = useCallback(
    (index: number) => {
      setSheetIndex(index);
      setSelection({ row: 1, column: 0 });
      setRangeFocus(null);
      setEditText(null);
      setSelectedNode(null);
      markXlsxBoundary();
    },
    [markXlsxBoundary],
  );

  const selectCell = useCallback(
    (next: Selection, extend = false, kind?: XlsxGridSelectionKind) => {
      if (extend) {
        setRangeFocus(next);
        if (kind !== undefined) setSelectionKind(kind);
        return;
      }
      setSelection(next);
      setRangeFocus(null);
      setSelectionKind(kind ?? 'cell');
      setEditText(null);
      setSelectedNode(null);
      markXlsxBoundary();
    },
    [markXlsxBoundary],
  );

  /** R1.1 B3 — Ctrl+V TSV 붙여넣기 및 드래그 채우기. 지정 셀(기본: 선택 셀)부터 행렬 크기만큼 `xlsx.range.set`으로 쓴다. */
  const pasteXlsxMatrix = useCallback(
    (matrix: string[][], origin?: Selection) => {
      if (sheet === undefined) return;
      const rows = matrix.length;
      const cols = matrix.reduce((max, row) => Math.max(max, row.length), 0);
      if (rows === 0 || cols === 0) return;
      const anchor = origin ?? selection;
      const targetSheet = sheet.name;
      const fromRef = cellAddress(anchor.row, anchor.column);
      const toRef = cellAddress(anchor.row + rows - 1, anchor.column + cols - 1);
      const rangeRef = rows === 1 && cols === 1 ? fromRef : `${fromRef}:${toRef}`;
      const values = matrix.map((row) =>
        Array.from({ length: cols }, (_, column) => xlsxCellValueFromInput(row[column] ?? '')),
      );
      void (async () => {
        try {
          const doc = await ensureXlsxDoc();
          const result = await doc.execute<{ sheet: string; range: string }>({
            functionId: 'xlsx.range.set',
            request: { sheet: targetSheet, range: rangeRef, values },
            history: takeXlsxHistory('붙여넣기', `xlsx:${targetSheet}!${rangeRef}`),
          });
          if (!result.ok) {
            setNotice({ kind: 'error', text: `붙여넣기 실패: ${result.error.code} — ${result.error.message}` });
            return;
          }
          syncXlsxFromDoc(doc);
          void refreshXlsxHistory(doc);
          setEditText(null);
          setNotice({ kind: 'ok', text: `${targetSheet}!${rangeRef} · 붙여넣기 ${rows}×${cols}` });
        } catch (cause) {
          setNotice({ kind: 'error', text: `붙여넣기 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
        }
      })();
    },
    [ensureXlsxDoc, refreshXlsxHistory, selection, sheet, syncXlsxFromDoc, takeXlsxHistory],
  );

  const commitCell = useCallback(
    (input: string) => {
      if (sheet === undefined) return;
      const targetSheet = sheet.name;
      const reference = cellAddress(selection.row, selection.column);
      void (async () => {
        try {
          const doc = await ensureXlsxDoc();
          const result = await doc.execute<{ sheet: string; address: string }>({
            functionId: 'xlsx.cell.set',
            request: { sheet: targetSheet, address: reference, value: xlsxCellValueFromInput(input) },
            history: takeXlsxHistory(
              '셀 값 변경',
              xlsxCellTargetRef(targetSheet, reference),
              `cell:${targetSheet}!${reference}`,
            ),
          });
          if (!result.ok) {
            setNotice({ kind: 'error', text: `${result.error.code} — ${result.error.message}` });
            return;
          }
          syncXlsxFromDoc(doc);
          void refreshXlsxHistory(doc);
          setEditText(null);
          setNotice({
            kind: 'ok',
            text: `${targetSheet}!${reference} ← ${input === '' ? '(빈 값)' : input}`,
          });
        } catch (cause) {
          setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
        }
      })();
    },
    [ensureXlsxDoc, refreshXlsxHistory, selection.column, selection.row, sheet, syncXlsxFromDoc, takeXlsxHistory],
  );

  const submitHistory = useCallback((result: CommandResult) => {
    setHistory((previous) => [result, ...previous].slice(0, 30));
    setActiveResultId(result.id);
  }, []);

  /* ── 저장 경로: Guard → SaveGate → 어댑터 → Dirty 판정 ─────────────
   *
   * 모든 저장(XLSX 버튼·명령 패널·PPTX/DOCX·Guard의 "저장 후 계속"·재시도)은
   * `saveActiveDocument` 하나를 지난다. 그래서 중복 실행 차단·실패 시 Dirty 유지·
   * 미소멸 재시도 배너가 한 곳에서 보장된다.
   */

  /** 내보낸 바이트를 플랫폼 어댑터로 저장하고 결과를 판정한다(실패하면 배너까지 띄운다). */
  const persistBytes = useCallback(
    async (bytes: Uint8Array, name: string, mediaType: string): Promise<SaveAttempt> => {
      try {
        const outcome = await fileAccess.save({ bytes, fileName: name, mediaType, filters: filtersFor(name) });
        const attempt = classifySaveOutcome(outcome);
        if (!attempt.ok) raiseSaveAlert(attempt.message);
        return attempt;
      } catch (cause) {
        const attempt: SaveAttempt = {
          ok: false,
          reason: 'failed',
          message: `저장에 실패했습니다: ${cause instanceof Error ? cause.message : String(cause)} — 변경사항은 그대로 남아 있습니다.`,
        };
        raiseSaveAlert(attempt.message);
        return attempt;
      }
    },
    [fileAccess, raiseSaveAlert],
  );

  /** XLSX 내보내기 명령 — 큰 워크북은 워커, 아니면 메인 스레드(기존 경로 그대로). */
  const runXlsxExport = useCallback(
    async (target: Workbook, pack: WorkbookPackage | null, currentSheetName: string) => {
      const useWorkerExport =
        pack !== null && workerEnabled() && target.sheets.some((candidate) => candidate.rows.length > WORKER_EXPORT_ROWS);
      if (useWorkerExport && pack !== null) {
        const startedAt = performance.now();
        try {
          const outcome = await exportWorkbookInWorker(target, pack, fileName, currentSheetName);
          recordPerf({
            op: 'export',
            mode: 'worker',
            durationMs: performance.now() - startedAt,
            byteLength: outcome.artifacts[0]?.bytes.byteLength ?? 0,
            at: new Date().toISOString(),
          });
          return outcome;
        } catch {
          // 워커가 없거나 실패하면 같은 엔진을 메인 스레드에서 돌린다(기능 저하 없음).
        }
      }
      const startedAt = performance.now();
      const outcome = await runCommand('export-xlsx', {}, {
        workbook: target,
        fileName,
        currentSheet: currentSheetName,
        ...(pack === null ? {} : { package: pack }),
      });
      recordPerf({
        op: 'export',
        mode: 'main',
        durationMs: performance.now() - startedAt,
        byteLength: outcome.artifacts[0]?.bytes.byteLength ?? 0,
        at: new Date().toISOString(),
      });
      return outcome;
    },
    [fileName],
  );

  const saveXlsxNow = useCallback(
    async (options?: { readonly saveAs?: boolean }): Promise<SaveAttempt> => {
    /* 파이프라인은 `lib/xlsx-save.ts`에 있다 — flush 실패 시 저장 중단, Dirty 해제는 본문·부가
     * 산출물 쓰기가 모두 확인된 뒤 한 번만(요구사항 6, MUSE-QA-FAIL-20261212-001 §4·§6).
     * 여기서는 화면 상태를 훅으로 넘겨 줄 뿐 순서를 다시 쓰지 않는다. */
    const saveAs = options?.saveAs === true;
    /** 이번 저장으로 실제 파일에 쓰인 이름(다른 이름으로 저장이면 새 이름) — 성공 후 문서 이름을 바꾼다. */
    const saved = { name: null as string | null };
    return saveXlsxDocument(
      {
        workbook,
        sheetName: sheet?.name,
        reference: cellAddress(selection.row, selection.column),
        pendingText: editText,
        currentCellText: cellInputText(selectedCell),
      },
      {
        // flush도 계약 함수(`xlsx.cell.set`) 경유 — 히스토리 라벨은 엔진 기록에 남는다.
        recordFlushEdit: () => undefined,
        applyCellInput: async (_workbook, sheetName, reference, input) => {
          const doc = await ensureXlsxDoc();
          const result = await doc.execute<{ sheet: string; address: string }>({
            functionId: 'xlsx.cell.set',
            request: { sheet: sheetName, address: reference, value: xlsxCellValueFromInput(input) },
            history: takeXlsxHistory(
              `${sheetName}!${reference} 값 변경(저장 전 반영)`,
              xlsxCellTargetRef(sheetName, reference),
              `cell:${sheetName}!${reference}`,
            ),
          });
          if (!result.ok) throw new Error(`${result.error.code} — ${result.error.message}`);
          syncXlsxFromDoc(doc);
          void refreshXlsxHistory(doc);
          return { workbook: doc.model() };
        },
        applyFlushedWorkbook: (next) => {
          applyWorkbook(next, { markDirty: true });
          setEditText(null);
        },
        exportWorkbook: (target) => runXlsxExport(target, pkg, sheet?.name ?? ''),
        persist: async (bytes, name, mediaType) => {
          // 다른 이름으로 저장 — 제안 이름(사본)으로 플랫폼 저장 계약을 지난다.
          const targetName = saveAs ? suggestSaveAsName(name) : name;
          const attempt = await persistBytes(bytes, targetName, mediaType);
          if (attempt.ok) saved.name = attempt.fileName;
          return attempt;
        },
        raiseAlert: raiseSaveAlert,
        showError: (text) => setNotice({ kind: 'error', text }),
        showOk: (text) =>
          setNotice({
            kind: 'ok',
            text: saveAs
              ? saved.name === null
                ? text
                : `"${saved.name}"로 저장했습니다.`
              : developer
                ? text
                : `${fileName} · 저장했습니다.`,
          }),
        submitHistory,
        markSaved: ({ result, artifact }) => {
          // D-7 저장 경계 — 커널 markSaved로 열린 병합 체인을 닫고 저장본 리비전을 기록한다.
          const doc = xlsxDocRef.current;
          if (doc !== null) {
            doc.markSaved(doc.revision.revision);
            xlsxSavedMarkRef.current = { revision: doc.revision.revision, digest: doc.contentDigest() };
          }
          xlsxBreakChainRef.current = true;
          setDirty(false);
          setSaveAlert(null);
          if (saveAs && saved.name !== null) {
            const nextName = saved.name;
            setFileName(nextName);
            setFileInfo((current) => (current === null ? current : { ...current, name: nextName }));
          }
          setLastExport(
            exportViewFrom(result.data, saved.name ?? artifact.fileName, artifact.bytes.byteLength, result.warnings),
          );
        },
        setBusy,
      },
    );
  }, [
    applyWorkbook,
    developer,
    editText,
    ensureXlsxDoc,
    fileName,
    pkg,
    persistBytes,
    raiseSaveAlert,
    refreshXlsxHistory,
    runXlsxExport,
    selectedCell,
    selection.column,
    selection.row,
    sheet,
    submitHistory,
    syncXlsxFromDoc,
    takeXlsxHistory,
    workbook,
  ]);

  const saveOfficeNow = useCallback(async (options?: { readonly saveAs?: boolean }): Promise<SaveAttempt> => {
    if (officeDoc === null) {
      return { ok: false, reason: 'failed', message: '열린 문서가 없습니다.' };
    }
    const saveAs = options?.saveAs === true;
    if (transaction !== null) {
      // 활성 Transaction 중 저장 — 스테이징된 편집이 빠진 채 저장되면 유실이므로 막는다(요구사항 6).
      // 일반 모드에는 내부 용어를 쓰지 않는다(방어 경로 — 전환 게이트가 먼저 막는다).
      const message = developer
        ? GUARD_BLOCK_MESSAGE.transaction
        : '아직 마무리하지 않은 편집이 있습니다 — 마무리한 뒤에 저장할 수 있습니다.';
      raiseSaveAlert(message);
      setNotice({ kind: 'error', text: message });
      return { ok: false, reason: 'blocked', message };
    }
    // 요구사항 6 — 런 입력칸에만 있던 텍스트를 저장 전에 엔진에 반영한다.
    const flushDrafts = officeFlushRef.current;
    if (flushDrafts !== null) {
      const flushed = await flushDrafts();
      if (!flushed) {
        const message = '적용하지 못한 텍스트가 있습니다 — 저장하지 않았습니다. 변경사항은 그대로 남아 있습니다.';
        raiseSaveAlert(message);
        setNotice({ kind: 'error', text: message });
        return { ok: false, reason: 'failed', message };
      }
    }
    setBusy(true);
    try {
      const bytes = await officeDoc.export();
      // 다른 이름으로 저장 — 제안 이름(사본)으로 저장하고 성공하면 현재 문서 이름을 새 이름으로 바꾼다.
      const targetName = saveAs ? suggestSaveAsName(fileName) : fileName;
      const unchanged = !saveAs && bytes.byteLength === officeSourceBytes && !officeDirty;
      const attempt = await persistBytes(
        bytes,
        targetName,
        officeDoc.kind === 'pptx' ? PPTX_MIME : DOCX_MIME,
      );
      if (!attempt.ok) {
        /*
         * 취소와 실패를 구분한다 — 둘 다 Dirty·미저장 상태를 그대로 둔다(요구사항 3·F2).
         * 실패는 자동 소멸하지 않는 배너(재시도 있음)로, 취소는 상태바 알림으로 남긴다.
         */
        const message =
          attempt.reason === 'canceled'
            ? '저장을 취소했습니다 — 변경사항은 그대로 남아 있습니다. 다시 저장할 수 있습니다.'
            : attempt.message;
        setNotice({ kind: attempt.reason === 'canceled' ? 'ok' : 'error', text: message });
        if (attempt.reason !== 'canceled') raiseSaveAlert(message);
        return attempt;
      }
      const savedName = attempt.ok ? attempt.fileName : targetName;
      // R1.1 m-3·D-7 — 커널 저장 경계: 열린 병합 체인을 닫아 저장 뒤 첫 편집이 저장 전 Undo 단위와 합쳐지지 않게 한다.
      officeDoc.markSaved();
      officeBreakChainRef.current = true;
      setOfficeSaved(markSaved(officeDoc));
      setSaveAlert(null);
      if (saveAs) {
        setFileName(savedName);
        setFileInfo((current) => (current === null ? current : { ...current, name: savedName }));
      }
      setLastExport({
        fileName: savedName,
        byteLength: bytes.byteLength,
        durationMs: 0,
        verified: true,
        diffs: [],
        partNames: officeDoc.inventory.parts.map((part) => part.partName),
        warnings: unchanged ? ['변경 없음 — 원본 바이트를 그대로 내보냈습니다'] : [],
      });
      setNotice({
        kind: 'ok',
        text:
          saveAs
            ? `"${savedName}"로 저장했습니다.`
            : unchanged
              ? '변경 없음 — 원본 바이트를 그대로 내보냈습니다'
              : developer
                ? `"${savedName}" · ${formatBytes(bytes.byteLength)} · 리비전 ${officeDoc.revision().slice(0, 22)}…`
                : `"${savedName}" · ${formatBytes(bytes.byteLength)} · 저장했습니다.`,
      });
      setOfficeTick((tick) => tick + 1);
      return attempt;
    } catch (cause) {
      const message = `내보내기 실패: ${cause instanceof Error ? cause.message : String(cause)} — 변경사항은 그대로 남아 있습니다.`;
      raiseSaveAlert(message);
      setNotice({ kind: 'error', text: message });
      return { ok: false, reason: 'failed', message };
    } finally {
      setBusy(false);
    }
  }, [developer, fileName, officeDirty, officeDoc, officeSourceBytes, persistBytes, raiseSaveAlert, transaction]);

  /** 단일 저장 진입점 — SaveGate가 진행 중 저장을 중복 실행하지 않는다(요구사항 6). */
  const saveActiveDocument = useCallback(
    async (options?: { readonly saveAs?: boolean }): Promise<SaveAttempt> => {
      if (closed) {
        return { ok: false, reason: 'failed', message: '열린 문서가 없습니다.' };
      }
      setSaving(true);
      try {
        return await saveGateRef.current.run(async () =>
          officeDoc === null ? saveXlsxNow(options) : saveOfficeNow(options),
        );
      } finally {
        setSaving(false);
      }
    },
    [closed, officeDoc, saveOfficeNow, saveXlsxNow],
  );

  /* ── 3-way 확인 처리 ──────────────────────────────────────────── */

  const guardCancel = useCallback(() => {
    pendingRef.current = null;
    setGuard(null);
  }, []);

  const guardDiscard = useCallback(() => {
    const pending = pendingRef.current;
    pendingRef.current = null;
    setGuard(null);
    /*
     * 여기서 Dirty를 직접 풀지 않는다 — 보류 동작(새 문서·열기)이 자기 성공 시점에 문서와 함께
     * Dirty를 정한다. 열기가 실패하면 현재 문서·변경사항이 그대로 남아야 하고, 그때 "저장됨"으로
     * 보이면 안 되기 때문이다.
     */
    if (pending !== null) void pending.run();
  }, []);

  const guardSave = useCallback(() => {
    setGuard((current) => (current === null ? null : { ...current, error: null }));
    void (async () => {
      const attempt = await saveActiveDocument();
      if (!attempt.ok) {
        // 저장 실패·취소 — 다이얼로그를 닫지 않고 문서·변경사항을 그대로 둔다(요구사항 3).
        setGuard((current) => (current === null ? null : { ...current, error: attempt.message }));
        return;
      }
      const pending = pendingRef.current;
      pendingRef.current = null;
      setGuard(null);
      if (pending !== null) void pending.run();
    })();
  }, [saveActiveDocument]);

  /** R1.3 Gate 2 — 파일 메뉴 '닫기': Guard를 지나(미저장이면 3-way 확인) 현재 문서를 닫는다. */
  const closeDocumentNow = useCallback(() => {
    setClosed(true);
    setOfficeDoc(null);
    setOfficeSaved(null);
    setOfficeHistory(null);
    setTransaction(null);
    setDocxBlock(null);
    setSelectedNode(null);
    setSaveAlert(null);
    setEditText(null);
    setRangeFocus(null);
    setPptxEditRequest(null);
    setOfficeDraftPending(false);
    setLastExport(null);
    setDirty(false);
    setZoomFit(false);
    xlsxDocRef.current = null;
    xlsxSourceBytesRef.current = null;
    xlsxSavedMarkRef.current = null;
    xlsxStateDirtyRef.current = false;
    xlsxBreakChainRef.current = true;
    setXlsxHistory(emptyHistory());
    setNotice({ kind: 'ok', text: `"${fileName}" 문서를 닫았습니다.` });
  }, [fileName]);

  const closeDocument = useCallback(() => {
    if (closed) return;
    requestGuarded('close-document', closeDocumentNow);
  }, [closed, closeDocumentNow, requestGuarded]);

  /** 파일 메뉴 '다른 이름으로 저장' — 제안 이름(사본)으로 저장하고 현재 문서 이름을 바꿔 잇는다. */
  const saveAsDocument = useCallback(() => {
    if (closed) return;
    void saveActiveDocument({ saveAs: true });
  }, [closed, saveActiveDocument]);

  const executeCommand = useCallback(
    async (name: string, args: Record<string, string>) => {
      // 저장은 단일 진입점(saveActiveDocument)으로 보낸다 — Dirty 판정·중복 차단·재시도 배너가
      // 한 곳에서만 일어난다(WO-UI-0001 §4·§6). 명령 패널에서 실행해도 같은 경로다.
      if (name === 'export-xlsx') {
        await saveActiveDocument();
        return;
      }
      if (sheet === undefined && officeDoc === null) return;
      if (officeDoc !== null) return;
      setBusy(true);
      const startedAt = new Date().toISOString();
      const startedMs = performance.now();
      const label = panelCommands('xlsx').find((command) => command.name === name)?.label ?? name;
      try {
        const doc = await ensureXlsxDoc();
        const currentSheet =
          doc.model().sheets[sheetIndex]?.name ?? doc.model().sheets[0]?.name ?? sheet?.name ?? '';
        let plan: XlsxCommandPlan | null;
        try {
          // R1.1 D-1 — 편집 명령은 계약 함수(`xlsx.*`) 매핑을 먼저 시도한다.
          plan = mapXlsxCommand(name, args, doc.model(), currentSheet);
        } catch (cause) {
          const message = cause instanceof Error ? cause.message : String(cause);
          const failure: CommandResult = {
            id: `cmd-${name}-${Date.now().toString(36)}`,
            command: name,
            label,
            status: 'error',
            startedAt,
            finishedAt: new Date().toISOString(),
            durationMs: Math.round((performance.now() - startedMs) * 100) / 100,
            summary: `${name} 실패: ${message}`,
            data: {},
            warnings: [],
            error: { code: 'INVALID_REQUEST', message },
          };
          submitHistory(failure);
          setNotice({ kind: 'error', text: failure.summary });
          return;
        }
        if (plan !== null) {
          const outcome = await runXlsxPlan(doc, plan, takeXlsxHistory(plan.label, plan.targetRef));
          const result = commandResultFromPlan({
            name,
            label,
            startedAt,
            durationMs: Math.round((performance.now() - startedMs) * 100) / 100,
            plan,
            outcome,
          });
          if (!outcome.ok) {
            submitHistory(result);
            setNotice({ kind: 'error', text: result.summary });
            return;
          }
          syncXlsxFromDoc(doc);
          void refreshXlsxHistory(doc);
          if (plan.changesStructure) {
            const nextSheets = doc.model().sheets;
            const stillThere = sheet === undefined ? -1 : nextSheets.findIndex((entry) => entry.name === sheet.name);
            setSheetIndex(stillThere >= 0 ? stillThere : Math.max(0, nextSheets.length - 1));
          }
          submitHistory(result);
          setNotice({ kind: 'ok', text: result.summary });
          return;
        }
        // 읽기 전용·패키지 파트 명령(차트 제목·표 편집 등) — 기존 runCommand 경로 그대로.
        const outcome = await runCommand(name, args, {
          workbook: doc.model(),
          fileName,
          currentSheet,
          ...(pkg === null ? {} : { package: pkg }),
        });
        if (outcome.workbook !== undefined) {
          applyWorkbook(outcome.workbook, { markDirty: true });
          invalidateXlsxDoc();
        }
        if (outcome.package !== undefined) {
          setPkg(outcome.package);
          // 패키지 파트가 바뀌면 세션을 버린다 — 다음 세션이 현재 패키지(패치 포함)에서 다시 열린다.
          invalidateXlsxDoc();
          setDirty(true);
        }
        submitHistory(outcome.result);
        setNotice({ kind: outcome.result.status === 'ok' ? 'ok' : 'error', text: outcome.result.summary });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      } finally {
        setBusy(false);
      }
    },
    [
      applyWorkbook,
      ensureXlsxDoc,
      fileName,
      invalidateXlsxDoc,
      officeDoc,
      pkg,
      refreshXlsxHistory,
      saveActiveDocument,
      sheet,
      sheetIndex,
      submitHistory,
      syncXlsxFromDoc,
      takeXlsxHistory,
    ],
  );

  const loadWorkbookFile = useCallback(
    async (bytes: Uint8Array, name: string) => {
      const startedAt = performance.now();
      let workbook: Workbook | null = null;
      let nextPackage: WorkbookPackage | null = null;
      let packageWarning = '';
      let mode: 'worker' | 'main' = 'main';
      // 대형 XLSX는 ZIP 전개·XML 파싱을 워커로 넘겨 메인 스레드(입력·프리뷰)를 막지 않는다.
      if (workerEnabled() && bytes.byteLength >= WORKER_OPEN_THRESHOLD) {
        try {
          const remote = await openWorkbookInWorker(bytes, name);
          workbook = remote.workbook;
          nextPackage = remote.pkg;
          mode = 'worker';
          if (remote.opened.packageWarning !== '') {
            packageWarning = ` · 패키지 증분 저장 불가(${remote.opened.packageWarning}) — 전체 재작성으로 저장`;
          }
        } catch {
          // 워커가 없거나 실패하면 같은 엔진을 메인 스레드에서 돌린다(기능 저하 없음).
          workbook = null;
        }
      }
      if (workbook === null) {
        const opened = await openWorkbook(bytes, name);
        workbook = opened.workbook;
        try {
          nextPackage = withBaseFingerprints(openWorkbookPackage(bytes, name, { structure: false }), opened.workbook);
        } catch (cause) {
          packageWarning = ` · 패키지 증분 저장 불가(${cause instanceof Error ? cause.message : String(cause)}) — 전체 재작성으로 저장`;
        }
      }
      const durationMs = performance.now() - startedAt;
      recordPerf({ op: 'open', mode, durationMs, byteLength: bytes.byteLength, at: new Date().toISOString() });
      const info: FileInfo = { name, bytes: bytes.byteLength, openedAt: new Date().toISOString() };
      setPkg(nextPackage);
      setSaveAlert(null);
      applyWorkbook(workbook, {
        file: info,
        notice:
          developer || packageWarning !== ''
            ? {
                kind: packageWarning === '' ? 'ok' : 'error',
                text: `${name} · ${formatBytes(bytes.byteLength)} · 시트 ${workbook.sheets.length}개 · ${Math.round(
                  durationMs,
                )} ms · ${mode === 'worker' ? '워커' : '메인'} · ${nextPackage === null ? '모델 모드' : '패키지 보존 모드'}${packageWarning}`,
              }
            : {
                kind: 'ok',
                text: `${name} · ${formatBytes(bytes.byteLength)} · 시트 ${workbook.sheets.length}개 · 열었습니다.`,
              },
      });
      setFileName(name);
      setClosed(false);
      setSheetIndex(0);
      setSelection({ row: 0, column: 0 });
      setRangeFocus(null);
      setEditText(null);
      setSelectedNode(null);
      setLastExport(null);
      setOfficeDoc(null);
      setOfficeSaved(null);
      setZoomFit(false);
      setOfficeHistory(null);
      setTransaction(null);
      // 새 XLSX 문서 — 세션을 버리고 원본 바이트·깨끗한 저장 기준점으로 다시 시작한다.
      xlsxDocRef.current = null;
      xlsxSourceBytesRef.current = bytes;
      xlsxSavedMarkRef.current = null;
      xlsxStateDirtyRef.current = false;
      xlsxBreakChainRef.current = true;
      setXlsxHistory(emptyHistory());
    },
    [applyWorkbook, developer],
  );

  const openBytes = useCallback(
    async (name: string, bytes: Uint8Array) => {
      setBusy(true);
      try {
        const probe = probeFormat(bytes, name);

        if (probe.format === 'pptx' || probe.format === 'docx') {
          const kind = probe.format;
          const doc = await openOfficeDocument(bytes, name, kind, documentIdFor(name, bytes));
          setOfficeDoc(doc);
          setClosed(false);
          officeBreakChainRef.current = true;
          setSlideSize(readSlideSize(bytes));
          setTransaction(null);
          xlsxDocRef.current = null;
          xlsxSourceBytesRef.current = null;
          xlsxSavedMarkRef.current = null;
          xlsxStateDirtyRef.current = false;
          xlsxBreakChainRef.current = true;
          setXlsxHistory(emptyHistory());
          void readOfficeHistory(doc);
          setOfficeGroup(doc.groups()[0]?.index ?? 0);
          setOfficeSaved(markSaved(doc));
          setOfficeDraftPending(false);
          setSaveAlert(null);
          setOfficeSourceBytes(bytes.byteLength);
          setPkg(null);
          setFileName(name);
          setFileInfo({ name, bytes: bytes.byteLength, openedAt: new Date().toISOString() });
          setDirty(false);
          setLastExport(null);
          setSelectedNode(null);
          setNotice({
            kind: 'ok',
            text: developer
              ? `${name} · ${kind.toUpperCase()} · ${formatBytes(bytes.byteLength)} · ${doc.inventory.validation.stats.parts}파트`
              : `${name} · ${kind === 'pptx' ? '프레젠테이션' : '문서'} · ${formatBytes(bytes.byteLength)} · 열었습니다.`,
          });
          setZoomFit(true);
          return;
        }

        await loadWorkbookFile(bytes, name);
      } catch (cause) {
        // 원본 문서는 그대로 둔다 — 열기 실패는 현재 워크북에 영향을 주지 않는다.
        setNotice({
          kind: 'error',
          text: `열기 실패: ${cause instanceof Error ? cause.message : String(cause)}`,
        });
      } finally {
        setBusy(false);
      }
    },
    [developer, loadWorkbookFile, readOfficeHistory],
  );

  /** 화면의 문서를 앱 밖 기능(에이전트 창)에 넘긴다 — `hostRef`가 없으면 아무 일도 하지 않는다. */
  useEffect(() => {
    if (hostRef === undefined) return;
    const refuse = (code: string, message: string) => ({ ok: false, results: [], error: { code, message } });
    hostRef.current = {
      active: async () => {
        if (closed) return null;
        if (officeDoc !== null) {
          return {
            kind: officeDoc.kind,
            fileName,
            office: officeDoc,
            revision: () => officeDoc.revision(),
            execute: (functionId, request) => officeDoc.execute(functionId, request),
            ...(officeDoc.readMediaPart === undefined ? {} : { readMediaPart: (partName: string) => officeDoc.readMediaPart!(partName) }),
          };
        }
        const doc = await ensureXlsxDoc();
        return {
          kind: 'xlsx',
          fileName,
          revision: () => doc.revision.revision,
          execute: (functionId, request) => doc.execute({ functionId, request }),
          readMediaPart: (partName: string) => doc.readMediaPart(partName),
        };
      },
      apply: async (ops, expectedRevision) => {
        if (closed) return refuse('DOCUMENT_NOT_FOUND', '화면에 열린 문서가 없습니다.');
        if (busy || saving) return refuse('DOCUMENT_BUSY', '문서가 다른 작업 중입니다. 잠시 뒤 다시 하세요.');
        if (transaction !== null) return refuse('DOCUMENT_BUSY', '사용자가 연 트랜잭션이 끝나지 않았습니다.');
        const stale = () => refuse('STALE_REVISION', '읽은 뒤에 문서가 바뀌었습니다. 다시 읽고 변경을 새로 만드세요.');
        if (officeDoc !== null) {
          // 사용자가 입력 중이던 글을 먼저 반영한다. 그러면 리비전이 바뀌어 아래에서 거부된다.
          if (officeFlushRef.current !== null && !(await officeFlushRef.current())) {
            return refuse('DOCUMENT_BUSY', '입력 중인 글을 반영하지 못했습니다.');
          }
          if (officeDoc.revision() !== expectedRevision) return stale();
          officeBreakChainRef.current = true;
          const outcome = await runOfficeOps(ops);
          officeBreakChainRef.current = true;
          return outcome;
        }
        const doc = await ensureXlsxDoc();
        if (doc.revision.revision !== expectedRevision) return stale();
        const outcome = await runOfficeOpsWithDocument(
          {
            kind: 'xlsx',
            revision: () => doc.revision.revision,
            execute: (functionId, request, history) =>
              doc.execute({ functionId, request, ...(history === undefined ? {} : { history }) }),
          },
          ops,
          { breakChain: true },
        );
        markXlsxBoundary();
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        setNotice(
          outcome.ok
            ? { kind: 'ok', text: '에이전트 편집 완료' }
            : { kind: 'error', text: `에이전트 편집 실패: ${outcome.error?.message ?? '알 수 없는 오류'}` },
        );
        return outcome;
      },
      exportActiveBytes: async () => {
        if (closed) return null;
        if (officeDoc !== null) {
          if (officeFlushRef.current !== null) {
            await officeFlushRef.current();
          }
          const bytes = await officeDoc.export();
          return { fileName, bytes };
        }
        const current = xlsxStateRef.current;
        if (!xlsxStateDirtyRef.current && xlsxDocRef.current === null && xlsxSourceBytesRef.current !== null) {
          return { fileName: current.fileName, bytes: xlsxSourceBytesRef.current };
        }
        if (current.pkg !== null) {
          const report = await exportWorkbookPackage(current.pkg, current.workbook, {
            fileName: current.fileName,
            verify: false,
          });
          return { fileName: current.fileName, bytes: report.bytes };
        }
        return { fileName: current.fileName, bytes: writeXlsxBrowser(current.workbook) };
      },
      openBytes: (name, bytes) => openBytes(name, bytes),
    };
    return () => {
      hostRef.current = null;
    };
  }, [
    busy, closed, ensureXlsxDoc, fileName, hostRef, markXlsxBoundary, officeDoc, openBytes, refreshXlsxHistory, runOfficeOps, saving,
    syncXlsxFromDoc, transaction,
  ]);

  // 서버 모드에서 현재 열린 문서를 활성 멀티 아티팩트 세션에 자동 동기화한다
  // (MicroAgent office-ops가 수동 재업로드 없이 즉시 활성 문서를 인식하고, Track 1 고화질 뷰도 연동됨).
  useEffect(() => {
    if (desktop || hostRef === undefined || closed || !artifactSession.enabled || artifactSession.offline) return;
    if (artifactSession.error !== '' || artifactSession.busy) return;
    const docKey = officeDoc !== null
      ? `${officeDoc.kind}:${fileName}:${officeDoc.identity.documentId}`
      : `xlsx:${fileName}:${fileInfo?.openedAt ?? 'initial'}`;
    if (lastAutoSyncedDocRef.current === docKey) return;
    const alreadySynced = artifactSession.artifacts.some((a) => a.name === fileName);
    lastAutoSyncedDocRef.current = docKey;
    if (alreadySynced) return;
    const timer = window.setTimeout(() => {
      if (hostRef.current !== null) {
        void artifactSession.syncActive();
      }
    }, 250);
    return () => window.clearTimeout(timer);
  }, [
    artifactSession,
    closed,
    desktop,
    fileInfo?.openedAt,
    fileName,
    hostRef,
    officeDoc,
  ]);

  const activeServerRender = useMemo(() => {
    if (desktop || !artifactSession.enabled || artifactSession.offline || closed || officeDoc === null) {
      return null;
    }
    const matched = artifactSession.artifacts.find(
      (a) => a.name === fileName && a.kind === officeDoc.kind,
    );
    if (matched === undefined) return null;
    return { sessionId: artifactSession.sessionId, artifactId: matched.artifactId };
  }, [
    artifactSession.artifacts,
    artifactSession.enabled,
    artifactSession.offline,
    artifactSession.sessionId,
    closed,
    desktop,
    fileName,
    officeDoc,
  ]);

  const exportXlsxBytesForExternal = useCallback(async (): Promise<Uint8Array | null> => {
    if (closed) return null;
    const current = xlsxStateRef.current;
    if (!xlsxStateDirtyRef.current && xlsxDocRef.current === null && xlsxSourceBytesRef.current !== null) {
      return xlsxSourceBytesRef.current;
    }
    if (current.pkg !== null) {
      const report = await exportWorkbookPackage(current.pkg, current.workbook, {
        fileName: current.fileName,
        verify: false,
      });
      return report.bytes;
    }
    return writeXlsxBrowser(current.workbook);
  }, [closed]);

  /** 브라우저 DOM 드롭·`data-testid=file-input`이 준 File — 웹 경로의 기존 진입점. */
  const openFile = useCallback(
    (file: File) =>
      requestGuarded('drop', async () => {
        // 가드가 파일을 잃지 않도록 바이트를 읽기 전에 보류 동작으로 감싼다.
        await openBytes(file.name, new Uint8Array(await file.arrayBuffer()));
      }),
    [openBytes, requestGuarded],
  );

  /** 플랫폼 대화상자(웹: 파일 input, 데스크톱: 네이티브)로 문서를 연다. */
  const openViaDialog = useCallback(
    () =>
      requestGuarded('open', async () => {
        try {
          const picked = await fileAccess.open();
          if (picked === null) return;
          await openBytes(picked.fileName, picked.bytes);
        } catch (cause) {
          setNotice({ kind: 'error', text: `열기 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
        }
      }),
    [fileAccess, openBytes, requestGuarded],
  );

  // 데스크톱: OS가 준 경로로 드롭된 문서를 연다(웹은 dropzone이 처리한다).
  useEffect(() => {
    const unsubscribe = fileAccess.onDrop(
      (dropped) => requestGuarded('drop', () => openBytes(dropped.fileName, dropped.bytes)),
      (cause) =>
        setNotice({
          kind: 'error',
          text: `드롭한 파일을 읽지 못했습니다: ${cause instanceof Error ? cause.message : String(cause)}`,
        }),
    );
    return () => unsubscribe?.();
  }, [fileAccess, openBytes, requestGuarded]);

  const newWorkbookNow = useCallback(() => {
    const next = createWorkbook({
      meta: { title: '새 워크북', generator: '@pkpilot0026/xlsx browser' },
      sheets: [{ name: 'Sheet1', rows: [] }],
    });
    setOfficeDoc(null);
    setOfficeSaved(null);
    setSaveAlert(null);
    setPkg(null);
    setClosed(false);
    applyWorkbook(next, { notice: { kind: 'ok', text: '빈 워크북을 만들었습니다.' } });
    setFileName('새-워크북.xlsx');
    setFileInfo(null);
    setSheetIndex(0);
    setSelection({ row: 0, column: 0 });
    setRangeFocus(null);
    setEditText(null);
    setLastExport(null);
    setSelectedNode(null);
    setDirty(true);
    setZoomFit(false);
    // 새 문서는 저장본이 없다(savedMark=null) — 첫 저장 전까지 dirty다.
    xlsxDocRef.current = null;
    xlsxSourceBytesRef.current = null;
    xlsxSavedMarkRef.current = null;
    xlsxStateDirtyRef.current = false;
    xlsxBreakChainRef.current = true;
    setXlsxHistory(emptyHistory());
  }, [applyWorkbook]);

  /** 새 문서 만들기 — 공통 Guard를 지난 뒤에만 현재 문서를 바꾼다(요구사항 1). */
  const newWorkbook = useCallback(() => requestGuarded('new', newWorkbookNow), [newWorkbookNow, requestGuarded]);

  const addSheetQuick = useCallback(() => {
    void (async () => {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<{ sheet: string; index: number }>({
          functionId: 'xlsx.sheet.add',
          request: { name: 'Sheet' },
          history: takeXlsxHistory('시트 추가', 'xlsx:workbook'),
        });
        if (!result.ok) {
          setNotice({ kind: 'error', text: `시트 추가 실패: ${result.error.code} — ${result.error.message}` });
          return;
        }
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        setSheetIndex(result.value.index);
        setSelection({ row: 0, column: 0 });
        setRangeFocus(null);
        setNotice({ kind: 'ok', text: `시트 "${result.value.sheet}"를 추가했습니다.` });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    })();
  }, [ensureXlsxDoc, refreshXlsxHistory, syncXlsxFromDoc, takeXlsxHistory]);

  const duplicateSheetQuick = useCallback(() => {
    if (sheet === undefined) return;
    const sourceName = sheet.name;
    const requested = `${sourceName} 복사본`;
    void (async () => {
      try {
        const doc = await ensureXlsxDoc();
        const plan: XlsxCommandPlan = {
          ops: duplicateSheetOperations(doc.model(), sourceName, requested),
          label: '시트 복제',
          targetRef: `xlsx:sheet:${sourceName}`,
          changesStructure: true,
          describe: () => ({ summary: '', data: {} }),
        };
        const outcome = await runXlsxPlan(doc, plan, takeXlsxHistory(plan.label, plan.targetRef));
        if (!outcome.ok) {
          setNotice({
            kind: 'error',
            text: `시트 복제 실패: ${outcome.error?.code ?? 'ERROR'} — ${outcome.error?.message ?? ''}`,
          });
          return;
        }
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        const addedName = (plan.ops[0]?.request as { name?: string } | undefined)?.name ?? requested;
        const addedIndex = doc.model().sheets.findIndex((entry) => entry.name === addedName);
        setSheetIndex(addedIndex >= 0 ? addedIndex : Math.max(0, doc.model().sheets.length - 1));
        setSelection({ row: 0, column: 0 });
        setRangeFocus(null);
        setNotice({ kind: 'ok', text: `시트 "${sourceName}"를 "${addedName}"(으)로 복제했습니다.` });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    })();
  }, [ensureXlsxDoc, refreshXlsxHistory, sheet, syncXlsxFromDoc, takeXlsxHistory]);

  const deleteSheetQuick = useCallback(() => {
    if (sheet === undefined) return;
    if (workbook.sheets.length <= 1) {
      setNotice({ kind: 'error', text: '마지막 시트는 지울 수 없습니다.' });
      return;
    }
    const target = sheet.name;
    void (async () => {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<{ removed: string; sheets: unknown }>({
          functionId: 'xlsx.sheet.remove',
          request: { sheet: target },
          history: takeXlsxHistory('시트 삭제', `xlsx:sheet:${target}`),
        });
        if (!result.ok) {
          setNotice({ kind: 'error', text: `시트 삭제 실패: ${result.error.code} — ${result.error.message}` });
          return;
        }
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        setSheetIndex(Math.min(sheetIndex, Math.max(0, doc.model().sheets.length - 1)));
        setSelection({ row: 0, column: 0 });
        setRangeFocus(null);
        setSelectedNode(null);
        setNotice({ kind: 'ok', text: `시트 "${target}"를 삭제했습니다.` });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    })();
  }, [ensureXlsxDoc, refreshXlsxHistory, sheet, sheetIndex, syncXlsxFromDoc, takeXlsxHistory, workbook.sheets.length]);

  const renameSheetQuick = useCallback(
    (name: string) => {
      if (sheet === undefined) return;
      const from = sheet.name;
      const to = name.trim();
      if (to === '') {
        setNotice({ kind: 'error', text: '시트 이름을 쓸 수 없습니다: empty' });
        return;
      }
      void (async () => {
        try {
          const doc = await ensureXlsxDoc();
          // R1.2 Contract v1.2.0 — 엔진이 참조(수식·definedName·차트·하이퍼링크 등)를 재작성하고
          // 선택 출력 `rewritten`·`meta.unsupported`로 결과를 보고한다. 그대로 사용자 피드백에 노출한다.
          const result = await doc.execute<SheetRenameValue>({
            functionId: 'xlsx.sheet.rename',
            request: { sheet: from, name: to },
            history: takeXlsxHistory('시트 이름 변경', `xlsx:sheet:${from}`),
          });
          if (!result.ok) {
            setNotice({ kind: 'error', text: result.error.message });
            return;
          }
          syncXlsxFromDoc(doc);
          void refreshXlsxHistory(doc);
          setSelectedNode(null);
          const feedback = describeSheetRename(from, to, result.value, result.meta.unsupported);
          setNotice({ kind: feedback.warn ? 'warn' : 'ok', text: feedback.text });
        } catch (cause) {
          setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
        }
      })();
    },
    [ensureXlsxDoc, refreshXlsxHistory, sheet, syncXlsxFromDoc, takeXlsxHistory],
  );

  /**
   * R1.2 Contract v1.2.0 — `xlsx.styles.compact`: 미사용 cellXfs 정리 + 전 시트 s 재매핑.
   * 엔진 실행 결과(정리된 xf 수·재매핑 셀)를 상태 메시지로 알리고, 히스토리 힌트를 실어
   * 기존 Undo/Redo·저장 경로 그대로 한 단계로 되돌릴 수 있게 한다.
   */
  const compactXlsxStyles = useCallback(() => {
    void (async () => {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<StylesCompactValue>({
          functionId: 'xlsx.styles.compact',
          request: {},
          history: takeXlsxHistory('스타일 정리', 'xlsx:workbook'),
        });
        if (!result.ok) {
          setNotice({ kind: 'error', text: `스타일 정리 실패: ${result.error.code} — ${result.error.message}` });
          return;
        }
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        setNotice({ kind: 'ok', text: describeStylesCompact(result.value) });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    })();
  }, [ensureXlsxDoc, refreshXlsxHistory, syncXlsxFromDoc, takeXlsxHistory]);

  const applyRangeStylePatch = useCallback(
    (patch: CellStylePatch) => {
      if (sheet === undefined) return;
      const targetSheet = sheet.name;
      void (async () => {
        try {
          const doc = await ensureXlsxDoc();
          const result = await doc.execute<{ sheet: string; range: string; cells: number; skipped: number }>({
            functionId: 'xlsx.range.style',
            request: { sheet: targetSheet, range: rangeText, style: patch },
            history: takeXlsxHistory('범위 서식', `xlsx:${targetSheet}!${rangeText}`),
          });
          if (!result.ok) {
            const details = (result.error as { details?: Readonly<Record<string, unknown>> | null }).details ?? null;
            setNotice({
              kind: 'error',
              text: describeRangeStyleFailure(
                { code: result.error.code, message: result.error.message, details },
                `${targetSheet}!${rangeText}`,
              ),
            });
            return;
          }
          syncXlsxFromDoc(doc);
          void refreshXlsxHistory(doc);
          const value = result.value;
          setNotice({
            kind: 'ok',
            text: `${targetSheet}!${value.range} · 서식 ${value.cells}셀${value.skipped > 0 ? ` (병합 슬레이브 ${value.skipped}건 제외)` : ''}`,
          });
        } catch (cause) {
          setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
        }
      })();
    },
    [ensureXlsxDoc, rangeText, refreshXlsxHistory, sheet, syncXlsxFromDoc, takeXlsxHistory],
  );

  const mergeSelection = useCallback(() => {
    if (sheet === undefined) return;
    const targetSheet = sheet.name;
    void (async () => {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<{ range: string; merges: string[] }>({
          functionId: 'xlsx.range.merge',
          request: { sheet: targetSheet, range: rangeText },
          history: takeXlsxHistory('셀 병합', `xlsx:${targetSheet}!${rangeText}`),
        });
        if (!result.ok) {
          setNotice({ kind: 'error', text: result.error.message });
          return;
        }
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        setRangeFocus(null);
        setNotice({ kind: 'ok', text: `${targetSheet}!${result.value.range} 병합` });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    })();
  }, [ensureXlsxDoc, rangeText, refreshXlsxHistory, sheet, syncXlsxFromDoc, takeXlsxHistory]);

  const unmergeSelection = useCallback(() => {
    if (sheet === undefined) return;
    const targetSheet = sheet.name;
    void (async () => {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<{ range: string; removed: string[]; merges: string[] }>({
          functionId: 'xlsx.range.unmerge',
          request: { sheet: targetSheet, range: rangeText },
          history: takeXlsxHistory('병합 해제', `xlsx:${targetSheet}!${rangeText}`),
        });
        if (!result.ok) {
          setNotice({ kind: 'error', text: result.error.message });
          return;
        }
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        setNotice({
          kind: 'ok',
          text: `${targetSheet}!${result.value.range} 병합 해제${result.value.removed.length === 0 ? ' — 해제할 병합이 없습니다' : ''}`,
        });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    })();
  }, [ensureXlsxDoc, rangeText, refreshXlsxHistory, sheet, syncXlsxFromDoc, takeXlsxHistory]);

  const clearSelection = useCallback(() => {
    if (sheet === undefined) return;
    const targetSheet = sheet.name;
    void (async () => {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<{ range: string; cells: number; skipped: number }>({
          functionId: 'xlsx.range.clear',
          request: { sheet: targetSheet, range: rangeText },
          history: takeXlsxHistory('범위 지우기', `xlsx:${targetSheet}!${rangeText}`),
        });
        if (!result.ok) {
          setNotice({ kind: 'error', text: result.error.message });
          return;
        }
        syncXlsxFromDoc(doc);
        void refreshXlsxHistory(doc);
        setNotice({ kind: 'ok', text: `${targetSheet}!${result.value.range} 값 ${result.value.cells}셀 지움` });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    })();
  }, [ensureXlsxDoc, rangeText, refreshXlsxHistory, sheet, syncXlsxFromDoc, takeXlsxHistory]);

  /**
   * R1.3 — 선택 행·열을 기준으로 행/열을 삽입·삭제한다(`xlsx.rows.insert/delete`, `xlsx.cols.insert/delete`).
   * 셀·수식 참조·병합·열 너비 이동은 엔진이 처리하고, 보존 객체(표·조건부 서식 등)가 있으면
   * 엔진이 `UNSUPPORTED_FEATURE`로 명시 거부한다 — 그 사유를 그대로 사용자에게 알린다.
   */
  const xlsxStructureShift = useCallback(
    (kind: 'rows' | 'cols', op: 'insert' | 'delete') => {
      if (sheet === undefined) return;
      const targetSheet = sheet.name;
      /**
       * 선택 종류에 따른 정확한 기준:
       *  - 셀 범위: 선택한 행(열) 수만큼 그 첫 행(열) 앞에서 삽입·삭제
       *  - 전체 행 선택 + 행 연산 / 전체 열 선택 + 열 연산: 선택한 행(열) 수
       *  - 전체 열을 고른 채 행 삽입/삭제: Excel처럼 1행(맨 위) 기준
       *  - 전체 행을 고른 채 열 삽입/삭제: Excel처럼 1열(맨 왼쪽) 기준
       */
      const crossAxis = (kind === 'rows' && selectionKind === 'col') || (kind === 'cols' && selectionKind === 'row');
      const at = crossAxis ? 1 : kind === 'rows' ? range.from.row + 1 : range.from.column + 1;
      const count = crossAxis
        ? 1
        : kind === 'rows'
          ? range.to.row - range.from.row + 1
          : range.to.column - range.from.column + 1;
      const functionId =
        kind === 'rows'
          ? op === 'insert'
            ? 'xlsx.rows.insert'
            : 'xlsx.rows.delete'
          : op === 'insert'
            ? 'xlsx.cols.insert'
            : 'xlsx.cols.delete';
      const label = kind === 'rows' ? (op === 'insert' ? '행 삽입' : '행 삭제') : op === 'insert' ? '열 삽입' : '열 삭제';
      void (async () => {
        try {
          const doc = await ensureXlsxDoc();
          const result = await doc.execute<{
            sheet: string;
            kind: string;
            op: string;
            at: number;
            count: number;
            movedCells: number;
            removedCells: number;
            formulaCells: number;
            merges: number;
            changedParts: string[];
          }>({
            functionId,
            request: { sheet: targetSheet, at, count },
            history: takeXlsxHistory(label, `xlsx:${targetSheet}!${kind}:${at}`),
          });
          if (!result.ok) {
            const details = (result.error as { details?: Readonly<Record<string, unknown>> | null }).details ?? null;
            setNotice({
              kind: 'error',
              text: describeStructureShiftFailure(
                { code: result.error.code, message: result.error.message, details },
                label,
              ),
            });
            return;
          }
          syncXlsxFromDoc(doc);
          void refreshXlsxHistory(doc);
          // 선택을 작업 위치(삽입·삭제한 자리)로 맞춘다 — 선택·스크롤은 그대로 이어진다.
          setSelection({
            row: kind === 'rows' ? Math.max(0, at - 1) : selection.row,
            column: kind === 'cols' ? Math.max(0, at - 1) : selection.column,
          });
          setRangeFocus(null);
          setSelectionKind('cell');
          const value = result.value;
          const bits = [`${targetSheet}!${label} ${value.count}${kind === 'rows' ? '행' : '열'}`];
          if (value.movedCells > 0) bits.push(`이동 셀 ${value.movedCells}`);
          if (value.removedCells > 0) bits.push(`삭제 셀 ${value.removedCells}`);
          if (value.formulaCells > 0) bits.push(`수식 참조 갱신 ${value.formulaCells}`);
          if (value.merges > 0) bits.push(`병합 ${value.merges}`);
          setNotice({ kind: 'ok', text: bits.join(' · ') });
        } catch (cause) {
          setNotice({ kind: 'error', text: `${label} 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
        }
      })();
    },
    [ensureXlsxDoc, range, refreshXlsxHistory, selection.column, selection.row, selectionKind, sheet, syncXlsxFromDoc, takeXlsxHistory],
  );

  /* ── 패널 전환·단축키 (Phase 2 요구사항 2·7) ───────────────────── */

  /** 데스크톱: 왼쪽 패널을 아이콘 레일로 접거나 편다. 모바일: 드로어를 열고 닫는다. */
  const toggleLeftPanel = useCallback(() => {
    if (isMobile) {
      setPane((current) => (current === 'explorer' ? 'preview' : 'explorer'));
      return;
    }
    setPanels((current) => ({ ...current, left: current.left === 'open' ? 'rail' : 'open' }));
  }, [isMobile]);

  const toggleRightPanel = useCallback(() => {
    if (isMobile) {
      setPane((current) => (current === 'inspector' ? 'preview' : 'inspector'));
      return;
    }
    setPanels((current) => ({ ...current, right: current.right === 'open' ? 'rail' : 'open' }));
  }, [isMobile]);

  const closeDrawer = useCallback(() => setPane('preview'), []);

  /**
   * IME 조합 추적 (R1.1 Q7·X4) — 창 전체의 compositionstart ~ compositionend를 기록해
   * 조합 중(또는 조합 직후 같은 태스크)의 Enter·Esc·Ctrl/⌘+Z 등을 엔진 동작에서 양보한다.
   */
  const compositionRef = useRef<CompositionTracker | null>(null);
  if (compositionRef.current === null) compositionRef.current = new CompositionTracker();
  const composition = compositionRef.current;
  useEffect(() => {
    const onStart = (): void => composition.start();
    const onEnd = (): void => composition.end();
    window.addEventListener('compositionstart', onStart, true);
    window.addEventListener('compositionend', onEnd, true);
    return () => {
      window.removeEventListener('compositionstart', onStart, true);
      window.removeEventListener('compositionend', onEnd, true);
    };
  }, [composition]);

  // Esc — 열린 드로어를 닫는다. Guard 다이얼로그는 자체 포커스 트랩에서 Esc를 먼저 처리한다.
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (isComposingKeyEvent(event) || composition.shouldIgnoreKey(event)) return;
      if (event.key !== 'Escape' || event.defaultPrevented) return;
      if (guard !== null) return;
      if (pane !== 'preview') setPane('preview');
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [composition, guard, pane]);

  /** 기존 편집 동작의 표준 단축키 — 새 기능은 없다(요구사항 7). */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      // 조합 중에는 엔진 단축키(저장·되돌리기·굵게 등)를 모두 양보한다(Duet X4).
      if (composition.shouldIgnoreKey(event)) {
        // 엔진 단축키와 같은 키 조합이면 브라우저 기본 동작(입력 칸 undo 등)도 막아
        // 조합 중인 글자가 되돌아가지 않게 한다. Enter·Esc·Shift 등은 그대로 IME에 맡긴다.
        const wouldBe = shortcutFor({
          key: event.key,
          ctrlKey: event.ctrlKey,
          metaKey: event.metaKey,
          shiftKey: event.shiftKey,
          altKey: event.altKey,
        });
        if ((event.ctrlKey || event.metaKey) && wouldBe !== null) {
          event.preventDefault();
        }
        return;
      }
      const action = shortcutFor(event);
      if (action === null) return;
      // 그리드가 먼저 처리한 키(행 삽입/삭제 단축키 등)는 전역 단축키로 다시 해석하지 않는다.
      if (event.defaultPrevented) return;
      // 문서가 닫혀 있으면 새 문서·열기만 허용한다.
      if (closed && action !== 'new' && action !== 'open') return;
      if (action !== 'save' && action !== 'save-as' && isEditableTarget(event.target)) return;
      switch (action) {
        case 'save':
          event.preventDefault();
          void saveActiveDocument();
          return;
        case 'save-as':
          event.preventDefault();
          void saveActiveDocument({ saveAs: true });
          return;
        case 'undo':
          event.preventDefault();
          void undoAction();
          return;
        case 'redo':
          event.preventDefault();
          void redoAction();
          return;
        case 'open':
          event.preventDefault();
          void openViaDialog();
          return;
        case 'new':
          event.preventDefault();
          newWorkbook();
          return;
        case 'bold':
          if (officeDoc !== null || sheet === undefined) return;
          event.preventDefault();
          applyRangeStylePatch({ bold: selectedCell?.style?.bold === true ? false : true });
          return;
        case 'zoom-in':
        case 'zoom-out':
        case 'zoom-fit':
          if (officeDoc === null) return;
          event.preventDefault();
          if (action === 'zoom-fit') setZoomFit(true);
          else {
            setZoomFit(false);
            setZoom((current) => stepZoom(current, action === 'zoom-in' ? 1 : -1));
          }
          return;
        default:
          return;
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    applyRangeStylePatch,
    closed,
    composition,
    newWorkbook,
    officeDoc,
    openViaDialog,
    redoAction,
    saveActiveDocument,
    selectedCell,
    sheet,
    undoAction,
  ]);

  const openCreatedOffice = useCallback(async (kind: 'pptx' | 'docx', bytes: Uint8Array, name: string) => {
    const doc = await openOfficeDocument(bytes, name, kind, newDocumentId());
    setOfficeDoc(doc);
    setClosed(false);
    officeBreakChainRef.current = true;
    setOfficeGroup(doc.groups()[0]?.index ?? 0);
    setOfficeSaved(markSaved(doc));
    setOfficeDraftPending(false);
    setSaveAlert(null);
    setOfficeSourceBytes(bytes.byteLength);
    setPkg(null);
    setFileName(name);
    setFileInfo({ name, bytes: bytes.byteLength, openedAt: new Date().toISOString() });
    setLastExport(null);
    setSelectedNode(null);
    setTransaction(null);
    xlsxDocRef.current = null;
    xlsxSourceBytesRef.current = null;
    xlsxSavedMarkRef.current = null;
    xlsxStateDirtyRef.current = false;
    xlsxBreakChainRef.current = true;
    setXlsxHistory(emptyHistory());
    void readOfficeHistory(doc);
    setNotice({ kind: 'ok', text: `${name} · ${kind.toUpperCase()} 새 문서` });
    setZoomFit(true);
  }, [readOfficeHistory]);

  const newPresentationNow = useCallback(() => {
    setBusy(true);
    void (async () => {
      try {
        const bytes = await createPresentation('새 프레젠테이션');
        await openCreatedOffice('pptx', bytes, '새-프레젠테이션.pptx');
      } catch (cause) {
        setNotice({ kind: 'error', text: `PPTX 생성 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
      } finally {
        setBusy(false);
      }
    })();
  }, [openCreatedOffice]);

  const newPresentation = useCallback(() => requestGuarded('new', newPresentationNow), [newPresentationNow, requestGuarded]);

  const newDocumentNow = useCallback(() => {
    setBusy(true);
    void (async () => {
      try {
        const bytes = await createDocument('새 문서');
        await openCreatedOffice('docx', bytes, '새-문서.docx');
      } catch (cause) {
        setNotice({ kind: 'error', text: `DOCX 생성 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
      } finally {
        setBusy(false);
      }
    })();
  }, [openCreatedOffice]);

  const newDocument = useCallback(() => requestGuarded('new', newDocumentNow), [newDocumentNow, requestGuarded]);

  const editOfficeRun = useCallback(
    async (run: OfficeRunView, text: string): Promise<string | null> => {
      if (officeDoc === null) return '문서가 열려 있지 않습니다.';
      const spec = officeDoc.textRequest(run, text);
      const result = await applyOfficeEdit(spec.functionId, spec.request);
      if (!result.ok) return `${result.error.code}: ${result.error.message}`;
      setOfficeTick((tick) => tick + 1);
      const changed = result.meta.changedParts;
      setNotice({
        kind: 'ok',
        text:
          changed.length === 0
            ? '같은 텍스트입니다 — 변경 없음'
            : developer
              ? `${changed.length}개 파트 갱신 · 리비전 ${result.meta.revisionAfter.slice(0, 22)}…`
              : '텍스트를 반영했습니다.',
      });
      void readOfficeHistory(officeDoc);
      return null;
    },
    [applyOfficeEdit, developer, officeDoc, readOfficeHistory],
  );

  const exportXlsx = useCallback(() => {
    // XLSX·PPTX·DOCX 모두 같은 저장 진입점을 쓴다( 그것이 Guard의 "저장 후 계속"과도 같은 경로다).
    void saveActiveDocument();
  }, [saveActiveDocument]);

  const exportCsv = useCallback(() => {
    if (sheet === undefined) return;
    const csv = sheetToCsv(sheet, { bom: true });
    void persistBytes(new TextEncoder().encode(csv), `${sheet.name}.csv`, 'text/csv;charset=utf-8').then(
      (attempt) => {
        if (attempt.ok) setNotice({ kind: 'ok', text: `"${sheet.name}.csv"를 내보냈습니다.` });
      },
    );
  }, [persistBytes, sheet]);

  const onDrop = useCallback(
    (event: React.DragEvent<HTMLElement>) => {
      event.preventDefault();
      setDragging(false);
      // 데스크톱은 Tauri 네이티브 드롭(경로)이 열기를 맡는다 — DOM 이벤트는 오지 않는다.
      if (fileAccess.kind === 'desktop') return;
      const file = event.dataTransfer.files?.[0];
      if (file === undefined) return;
      void openFile(file);
    },
    [fileAccess.kind, openFile],
  );

  /* ── 공통 탐색기·검사기 (B205·B206) ─────────────────────────────── */

  const tree: readonly TreeNode[] = useMemo(
    () => (officeDoc === null ? buildXlsxTree(workbook, pkg, sheetIndex) : buildOfficeTree(officeDoc)),
    // officeTick: 엔진 편집 후 트리(슬라이드·문단)를 다시 만든다.
    [officeDoc, officeTick, pkg, sheetIndex, workbook],
  );

  /** 일반 모드의 단순 문서 목록 — 시트·슬라이드·구역 이름만(요구사항 3). */
  const outline: readonly OutlineItem[] = useMemo(
    () =>
      officeDoc === null
        ? xlsxOutline(workbook, sheetIndex)
        : officeOutline(officeDoc, officeGroup),
    // officeTick: 엔진 편집 뒤 슬라이드·구역이 늘어난다.
    [officeDoc, officeGroup, officeTick, sheetIndex, workbook],
  );

  const onOutlineSelect = useCallback(
    (index: number) => {
      if (officeDoc === null) selectSheet(index);
      else setOfficeGroup(index);
    },
    [officeDoc, selectSheet],
  );

  /**
   * 슬라이드·구역 탭 선택 — 탭은 실제 슬라이드/파트를 가리키므로 검사기 선택이 된다.
   * 열기 직후처럼 사용자가 아무것도 고르지 않았을 때는 검사기가 "선택 없음"이다(R1.1 Q12/D4).
   */
  const onSelectGroup = useCallback(
    (index: number) => {
      markOfficeBoundary();
      setOfficeGroup(index);
      if (officeDoc === null) return;
      if (officeDoc.kind === 'pptx') {
        setSelectedNode({ id: `pptx:slide:${index}`, target: { format: 'pptx', kind: 'slide', index } });
        return;
      }
      const group = officeDoc.groups()[index];
      if (group !== undefined) {
        setSelectedNode({ id: `docx:group:${index}`, target: { format: 'docx', kind: 'part', partName: group.partName } });
      }
    },
    [officeDoc],
  );

  const inspectContext: InspectContext = useMemo(
    () => ({ workbook, summary, sheet, pkg, doc: officeDoc, fileName }),
    [fileName, officeDoc, pkg, sheet, summary, workbook],
  );

  const inspectorModel = useMemo(
    () =>
      inspectorModelForSelection({
        ...(selectedNode?.target === undefined ? {} : { target: selectedNode.target }),
        context: inspectContext,
        sheet,
        selection,
        cell: selectedCell,
      }),
    [inspectContext, officeDoc, selectedCell, selectedNode, selection, sheet],
  );

  const selectedRef = useMemo(() => {
    if (officeDoc === null || selectedNode?.target === undefined) return null;
    try {
      return refForTarget(officeDoc, selectedNode.target);
    } catch {
      return null;
    }
  }, [officeDoc, selectedNode]);

  const shownInspectorModel = useMemo(
    () =>
      selectedRef === null
        ? inspectorModel
        : {
            ...inspectorModel,
            rows: [
              ...inspectorModel.rows,
              { label: '참조(pkref1)', value: selectedRef, mono: true, testId: 'inspector-ref' },
            ],
          },
    [inspectorModel, selectedRef],
  );

  const onSelectNode = useCallback(
    (node: TreeNode) => {
      markXlsxBoundary();
      setSelectedNode({ id: node.id, ...(node.target === undefined ? {} : { target: node.target }) });
      if (node.sheetIndex !== undefined) {
        setSheetIndex(node.sheetIndex);
        setRangeFocus(null);
        setSelectedNode({ id: node.id, ...(node.target === undefined ? {} : { target: node.target }) });
      }
      if (node.target?.format === 'pptx' && (node.target.kind === 'slide' || node.target.kind === 'shape')) {
        setOfficeGroup(node.target.index);
      }
      if (node.target?.format === 'xlsx' && (node.target.kind === 'range' || node.target.kind === 'merge')) {
        const target = node.target;
        const targetSheetIndex = workbook.sheets.findIndex((entry) => entry.name === target.sheet);
        if (targetSheetIndex >= 0) setSheetIndex(targetSheetIndex);
        try {
          const parsed = parseRange(target.address);
          setSelection({ row: parsed.from.row, column: parsed.from.column });
          setRangeFocus(parsed.from.row === parsed.to.row && parsed.from.column === parsed.to.column ? null : { row: parsed.to.row, column: parsed.to.column });
        } catch {
          /* 잘못된 주소는 무시 */
        }
      }
    },
    [markXlsxBoundary, workbook.sheets],
  );

  const engineView: EngineView | undefined =
    officeDoc === null
      ? {
          name: BROWSER_XLSX_CAPABILITIES.name,
          detail: 'fflate 0.8.4 · fast-xml-parser 5.12.1 · 오프라인',
          capabilities: xlsxEngineCapabilities(),
        }
      : {
          name: `@pkpilot0026/${officeDoc.kind}`,
          detail: officeDoc.kind === 'pptx' ? '지연 로딩 · 런 단위 외과적 치환' : '지연 로딩 · 문단/표 셀 런 치환',
          capabilities: inspectorModel.capabilities,
        };

  /* ── 명령 패널 (B207) ──────────────────────────────────────────── */

  const commands: PanelCommand[] = useMemo(
    () => panelCommands(officeDoc === null ? 'xlsx' : officeDoc.kind),
    [officeDoc],
  );

  const runPanelCommand = useCallback(
    async (name: string, args: Record<string, string>) => {
      if (officeDoc === null) {
        await executeCommand(name, args);
        return;
      }
      setBusy(true);
      try {
        const result: OfficeCommandResult = await runOfficeCommand(officeDoc, name, args);
        officeDoc.refresh();
        setOfficeTick((tick) => tick + 1);
        submitHistory({
          id: `office-${Date.now()}`,
          command: name,
          label: commands.find((command) => command.name === name)?.label ?? name,
          status: 'ok',
          startedAt: new Date().toISOString(),
          finishedAt: new Date().toISOString(),
          durationMs: 0,
          summary: result.summary,
          data: result.data,
          warnings: result.warnings ?? [],
        });
        setNotice({ kind: 'ok', text: result.summary });
        void readOfficeHistory(officeDoc);
      } catch (cause) {
        const message = cause instanceof Error ? cause.message : String(cause);
        submitHistory({
          id: `office-${Date.now()}`,
          command: name,
          label: commands.find((command) => command.name === name)?.label ?? name,
          status: 'error',
          startedAt: new Date().toISOString(),
          finishedAt: new Date().toISOString(),
          durationMs: 0,
          summary: `${name} 실패: ${message}`,
          data: {},
          warnings: [],
          error: { code: 'office-command', message },
        });
        setNotice({ kind: 'error', text: message });
      } finally {
        setBusy(false);
      }
    },
    [commands, executeCommand, officeDoc, readOfficeHistory, submitHistory],
  );

  const objectTools = useMemo(
    () => (officeDoc === null ? [] : toolsFor(officeDoc, selectedNode?.target ?? null)),
    [officeDoc, selectedNode],
  );

  const runObjectTool = useCallback(
    async (action: ToolAction, values: Record<string, string>, file: ToolFile | null): Promise<ToolRunResult> => {
      if (officeDoc === null) throw new Error('문서가 열려 있지 않습니다.');
      const ref = selectedNode?.target === undefined ? null : refForTarget(officeDoc, selectedNode.target);
      const request = action.build(values, file, ref);
      const result = await applyOfficeEdit(action.functionId, request);
      officeDoc.refresh();
      setOfficeTick((tick) => tick + 1);
      if (!result.ok) {
        return {
          ok: false,
          summary: `${action.label} 실패: ${result.error.code} — ${result.error.message}`,
          data: { error: result.error, unsupported: result.meta.unsupported },
        };
      }
      setNotice({
        kind: 'ok',
        text: `${action.label} · 파트 ${result.meta.changedParts.length}개 갱신 · 리비전 ${result.meta.revisionAfter.slice(0, 22)}…`,
      });
      if (action.refreshStructure) {
        const slides = officeDoc.slides();
        if (slides.length > 0) setOfficeGroup(Math.min(officeGroup, slides.length - 1));
      }
      void readOfficeHistory(officeDoc);
      return {
        ok: true,
        summary: `${action.label} · 파트 ${result.meta.changedParts.length}개 갱신`,
        data: { value: result.value, changedParts: result.meta.changedParts, unsupported: result.meta.unsupported },
      };
    },
    [applyOfficeEdit, officeDoc, officeGroup, readOfficeHistory, selectedNode],
  );

  const editingValue = editText ?? cellInputText(selectedCell);
  const sheetActions: SheetActions | undefined =
    officeDoc === null && sheet !== undefined
      ? {
          onAdd: addSheetQuick,
          onDuplicate: duplicateSheetQuick,
          onDelete: deleteSheetQuick,
          onRename: renameSheetQuick,
          onCompactStyles: compactXlsxStyles,
        }
      : undefined;

  const xlsxObjects = useMemo<XlsxObjectInventory | null>(() => {
    if (officeDoc !== null || pkg === null) return null;
    try {
      return inspectXlsxObjects(pkg);
    } catch {
      return null;
    }
  }, [officeDoc, pkg]);

  /** 현재 시트의 그림·차트 그리기 앵커 — A 엔진 `xlsx.sheet.read` drawings[] + `readMediaPart` + 차트 XML 파싱. */
  const xlsxSheetHasDrawings = useMemo(() => {
    if (xlsxObjects === null || pkg === null) return false;
    const part = pkg.sheetParts[sheetIndex]?.partName;
    return xlsxObjects.objects.some(
      (entry) => (entry.kind === 'drawing' || entry.kind === 'chart') && entry.sheetPart === part,
    );
  }, [pkg, sheetIndex, xlsxObjects]);
  const [xlsxDrawings, setXlsxDrawings] = useState<{
    readonly sheetName: string;
    readonly anchors: readonly XlsxImageAnchor[];
    readonly charts: readonly XlsxChartAnchor[];
    readonly unsupported: number;
  } | null>(null);

  /**
   * R1.3 FINAL B + P1 #6 — XLSX 시트 그림·차트 실렌더링.
   * `xlsx.sheet.read`의 additive `drawings[]`(앵커·도형·renderable)를 읽고, renderable 그림마다
   * `readMediaPart(targetPartName)`로 data URL을 받고, 차트(`xl/charts/chart*.xml`)는 패키지 파트를
   * 파싱해 인라인 SVG 차트로 Preview에 넘긴다. 읽기 전용 — 문서·리비전·저장 결과에 영향 0.
   */
  useEffect(() => {
    if (officeDoc !== null || pkg === null || sheet === undefined) {
      setXlsxDrawings(null);
      return;
    }
    const sheetName = sheet.name;
    if (!xlsxSheetHasDrawings) {
      setXlsxDrawings({ sheetName, anchors: [], charts: [], unsupported: 0 });
      return;
    }
    let cancelled = false;
    const EMU_PER_PX = 9525;
    void (async () => {
      try {
        const doc = await ensureXlsxDoc();
        const result = await doc.execute<{ drawings?: readonly SheetDrawingAnchorView[] }>({
          functionId: 'xlsx.sheet.read',
          request: { sheet: sheetName },
        });
        if (cancelled) return;
        const drawings = result.ok ? result.value.drawings ?? [] : [];
        const anchors: XlsxImageAnchor[] = [];
        const charts: XlsxChartAnchor[] = [];
        const renderedChartParts = new Set<string>();
        const mediaCache = new Map<string, { readonly src: string } | null>();
        const decoder = new TextDecoder('utf-8');
        let unsupported = 0;
        for (const drawing of drawings) {
          for (const shape of drawing.shapes) {
            let placed = false;
            if (shape.kind === 'picture' && shape.renderable && shape.targetPartName !== null) {
              let loaded = mediaCache.get(shape.targetPartName);
              if (loaded === undefined) {
                if (typeof doc.readMediaPart === 'function') {
                  const media = await doc.readMediaPart(shape.targetPartName);
                  loaded = media.ok ? { src: `data:${media.value.mimeType};base64,${media.value.dataBase64}` } : null;
                } else {
                  loaded = null;
                }
                mediaCache.set(shape.targetPartName, loaded);
              }
              if (loaded !== null) {
                const alt = shape.description ?? shape.name ?? '시트 그림';
                const contentType = shape.rasterMimeType ?? shape.contentType ?? '';
                const id = `${drawing.partName}:${anchors.length}`;
                if (drawing.kind === 'twoCellAnchor' && drawing.from !== undefined && drawing.to !== undefined) {
                  anchors.push({
                    id,
                    alt,
                    src: loaded.src,
                    contentType,
                    fromColumn: drawing.from.col,
                    fromRow: drawing.from.row,
                    fromColumnOffsetPx: drawing.from.colOff / EMU_PER_PX,
                    fromRowOffsetPx: drawing.from.rowOff / EMU_PER_PX,
                    toColumn: drawing.to.col,
                    toRow: drawing.to.row,
                    toColumnOffsetPx: drawing.to.colOff / EMU_PER_PX,
                    toRowOffsetPx: drawing.to.rowOff / EMU_PER_PX,
                  });
                  placed = true;
                } else if (drawing.kind === 'oneCellAnchor' && drawing.from !== undefined && drawing.ext !== undefined) {
                  anchors.push({
                    id,
                    alt,
                    src: loaded.src,
                    contentType,
                    fromColumn: drawing.from.col,
                    fromRow: drawing.from.row,
                    fromColumnOffsetPx: drawing.from.colOff / EMU_PER_PX,
                    fromRowOffsetPx: drawing.from.rowOff / EMU_PER_PX,
                    widthPx: drawing.ext.cx / EMU_PER_PX,
                    heightPx: drawing.ext.cy / EMU_PER_PX,
                  });
                  placed = true;
                } else if (drawing.kind === 'absoluteAnchor' && drawing.pos !== undefined && drawing.ext !== undefined) {
                  anchors.push({
                    id,
                    alt,
                    src: loaded.src,
                    contentType,
                    absoluteX: drawing.pos.x / EMU_PER_PX,
                    absoluteY: drawing.pos.y / EMU_PER_PX,
                    widthPx: drawing.ext.cx / EMU_PER_PX,
                    heightPx: drawing.ext.cy / EMU_PER_PX,
                  });
                  placed = true;
                }
              }
            } else if (shape.kind === 'chart' && shape.targetPartName !== null) {
              const partBytes = readWorkbookPartBytes(pkg, shape.targetPartName);
              if (partBytes !== null) {
                const parsedChart = parseOoxmlChartXml(
                  decoder.decode(partBytes),
                  workbook,
                  shape.name ?? shape.description ?? '차트',
                );
                if (parsedChart !== null) {
                  const id = `${drawing.partName}:chart:${charts.length}`;
                  renderedChartParts.add(shape.targetPartName.replace(/^\/+/, ''));
                  if (drawing.kind === 'twoCellAnchor' && drawing.from !== undefined && drawing.to !== undefined) {
                    charts.push({
                      id,
                      chart: parsedChart,
                      fromColumn: drawing.from.col,
                      fromRow: drawing.from.row,
                      fromColumnOffsetPx: drawing.from.colOff / EMU_PER_PX,
                      fromRowOffsetPx: drawing.from.rowOff / EMU_PER_PX,
                      toColumn: drawing.to.col,
                      toRow: drawing.to.row,
                      toColumnOffsetPx: drawing.to.colOff / EMU_PER_PX,
                      toRowOffsetPx: drawing.to.rowOff / EMU_PER_PX,
                    });
                    placed = true;
                  } else if (drawing.kind === 'oneCellAnchor' && drawing.from !== undefined && drawing.ext !== undefined) {
                    charts.push({
                      id,
                      chart: parsedChart,
                      fromColumn: drawing.from.col,
                      fromRow: drawing.from.row,
                      fromColumnOffsetPx: drawing.from.colOff / EMU_PER_PX,
                      fromRowOffsetPx: drawing.from.rowOff / EMU_PER_PX,
                      widthPx: drawing.ext.cx / EMU_PER_PX,
                      heightPx: drawing.ext.cy / EMU_PER_PX,
                    });
                    placed = true;
                  } else if (drawing.kind === 'absoluteAnchor' && drawing.pos !== undefined && drawing.ext !== undefined) {
                    charts.push({
                      id,
                      chart: parsedChart,
                      absoluteX: drawing.pos.x / EMU_PER_PX,
                      absoluteY: drawing.pos.y / EMU_PER_PX,
                      widthPx: drawing.ext.cx / EMU_PER_PX,
                      heightPx: drawing.ext.cy / EMU_PER_PX,
                    });
                    placed = true;
                  } else {
                    charts.push({ id, chart: parsedChart });
                    placed = true;
                  }
                }
              }
            }
            if (!placed) unsupported += 1;
          }
        }
        // 앵커 목록에 없지만 시트에 연결된 차트 파트도 갤러리 카드로 표시한다.
        const currentSheetPart = pkg.sheetParts[sheetIndex]?.partName;
        if (xlsxObjects !== null && currentSheetPart !== undefined) {
          for (const entry of xlsxObjects.objects) {
            if (entry.kind !== 'chart' || entry.sheetPart !== currentSheetPart) continue;
            const normPart = entry.partName.replace(/^\/+/, '');
            if (renderedChartParts.has(normPart)) continue;
            const partBytes = readWorkbookPartBytes(pkg, normPart);
            if (partBytes === null) continue;
            const parsedChart = parseOoxmlChartXml(decoder.decode(partBytes), workbook, '차트');
            if (parsedChart !== null) {
              renderedChartParts.add(normPart);
              charts.push({ id: `part:${normPart}`, chart: parsedChart });
            }
          }
        }
        if (!cancelled) setXlsxDrawings({ sheetName, anchors, charts, unsupported });
      } catch {
        if (!cancelled) setXlsxDrawings({ sheetName, anchors: [], charts: [], unsupported: 0 });
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [ensureXlsxDoc, officeDoc, pkg, sheet, sheetIndex, workbook, xlsxObjects, xlsxSheetHasDrawings]);

  const historyState: HistoryState = officeDoc === null ? xlsxHistory : (officeHistory ?? emptyHistory());
  const historyLabel =
    officeDoc === null
      ? `엔진 XLSX · 되돌리기 ${xlsxHistory.undoDepth} · 다시 ${xlsxHistory.redoDepth}`
      : `엔진 ${officeDoc.kind.toUpperCase()} · 되돌리기 ${historyState.undoDepth} · 다시 ${historyState.redoDepth}`;
  const historyTitle =
    officeDoc === null
      ? '공용 엔진 히스토리(xlsx.history.*) — 커밋 단위 되돌리기(깊이 100). 새 편집은 다시 실행 스택을 비웁니다.'
      : 'Pickle A 엔진 HistoryState(A306) — 커밋 단위 되돌리기(깊이 100).';

  const validationView: ValidationView =
    officeDoc === null
      ? {
          ok: pkg === null || pkg.sheetParts.length === workbook.sheets.length,
          structure:
            pkg === null
              ? '메모리 모델(패키지 없음) — 전체 재작성으로 저장'
              : `패키지 증분 · 시트 ${pkg.sheetParts.length}개 · 바뀐 파트 ${lastExport?.rewrittenParts?.length ?? 0}개`,
          checks: [
            {
              label: '패키지·모델 시트 정렬',
              state: pkg === null ? 'warn' : pkg.sheetParts.length === workbook.sheets.length ? 'pass' : 'fail',
            },
            {
              label: '내보내기 재개방 검증',
              state: lastExport === null ? 'warn' : lastExport.verified ? 'pass' : 'fail',
            },
            {
              label: '조건부 서식·개체 보존',
              state: xlsxObjects === null ? 'warn' : 'pass',
            },
          ],
          warnings: lastExport?.warnings ?? [],
        }
      : {
          ok: officeDoc.inventory.validation.ok,
          structure: `${officeDoc.kind.toUpperCase()} · 파트 ${officeDoc.inventory.validation.stats.parts}개 · 구조 오류 ${officeDoc.inventory.validation.errors.length}건`,
          checks: [
            { label: '패키지 구조', state: officeDoc.inventory.validation.ok ? 'pass' : 'fail' },
            { label: '텍스트 런 읽기', state: officeDoc.groups().some((group) => group.runCount > 0) ? 'pass' : 'warn' },
            { label: '되돌리기(엔진)', state: officeHistory === null ? 'warn' : 'pass' },
          ],
          warnings: officeDoc.inventory.validation.errors.slice(0, 6).map((error) => String(error)),
        };

  const extras: InspectorExtras = {
    objects: xlsxObjects,
    validation: validationView,
    undo: {
      // R1.1 D-7 — XLSX도 PPTX·DOCX와 같은 엔진 히스토리(`xlsx.history.*`)다.
      source: 'engine',
      canUndo: historyState.canUndo,
      canRedo: historyState.canRedo,
      undoDepth: historyState.undoDepth,
      redoDepth: historyState.redoDepth,
    },
    unsupported:
      xlsxObjects === null
        ? commands.filter((command) => command.status === 'unsupported').map((command) => command.label)
        : xlsxObjects.unsupported,
  };

  const selectedShapeId =
    officeDoc?.kind === 'pptx' && selectedNode?.target?.format === 'pptx' && selectedNode.target.kind === 'shape'
      ? selectedNode.target.shapeId
      : null;

  /** 현재 슬라이드의 엔진 주소(1부터) — PPTX 연산 요청의 slideIndex. */
  const slidePosition = officeDoc?.kind === 'pptx' ? (officeDoc.slides()[officeGroup]?.position ?? officeGroup + 1) : 1;
  const slideTotal = officeDoc?.kind === 'pptx' ? officeDoc.slides().length : 0;
  const selectedPptxShape =
    officeDoc?.kind === 'pptx' && selectedShapeId !== null
      ? officeDoc.shapes(officeGroup).find((shape) => shape.shapeId === selectedShapeId) ?? null
      : null;
  /** DOCX 편집 대상은 본문 첫 구역(index 0) 직계 문단 — 분할·병합·삭제와 같은 경계. */
  const selectedDocxParagraph = docxBlock !== null && docxBlock.kind === 'paragraph' && officeGroup === 0 ? docxBlock : null;
  const selectedDocxTable = docxBlock !== null && docxBlock.kind === 'table' ? docxBlock : null;

  /* ── R1.3 Gate 1 — 컨텍스트 패널·문서별 도구 (모든 동작은 공용 엔진 op 경유) ── */

  const contextVisible = isMobile ? pane === 'context' : contextOpen;
  const toggleContext = useCallback(() => {
    if (isMobile) {
      setPane((current) => (current === 'context' ? 'preview' : 'context'));
      return;
    }
    setContextOpen((open) => !open);
  }, [isMobile]);

  // 문서가 바뀌거나 구역을 옮기면 DOCX 블록 선택을 버린다.
  useEffect(() => {
    setDocxBlock(null);
  }, [officeDoc, officeGroup]);

  const EMU_PER_INCH = 914_400;

  const pptxAddSlide = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'pptx') return;
    const total = officeDoc.slides().length;
    // 현재 슬라이드 바로 뒤에 넣는다(마지막이면 엔진이 끝에 붙인다).
    const request = slidePosition < total ? { position: slidePosition + 1 } : {};
    void (async () => {
      const outcome = await runOfficeOps([{ functionId: 'pptx.slide.add', request, label: '슬라이드 추가' }]);
      if (!outcome.ok) return;
      const value = outcome.results[0]?.ok ? (outcome.results[0].value as { slideIndex?: number }) : undefined;
      const slides = officeDoc.slides();
      const nextIndex = slides.findIndex((slide) => slide.position === value?.slideIndex);
      setOfficeGroup(nextIndex >= 0 ? nextIndex : Math.max(0, slides.length - 1));
      setSelectedNode(null);
    })();
  }, [officeDoc, runOfficeOps, slidePosition]);

  const pptxDuplicateSlide = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'pptx') return;
    void (async () => {
      const outcome = await runOfficeOps([
        { functionId: 'pptx.slide.duplicate', request: { slideIndex: slidePosition }, label: '슬라이드 복제' },
      ]);
      if (!outcome.ok) return;
      const value = outcome.results[0]?.ok ? (outcome.results[0].value as { slideIndex?: number }) : undefined;
      const slides = officeDoc.slides();
      const nextIndex = slides.findIndex((slide) => slide.position === value?.slideIndex);
      if (nextIndex >= 0) setOfficeGroup(nextIndex);
      setSelectedNode(null);
    })();
  }, [officeDoc, runOfficeOps, slidePosition]);

  const pptxDeleteSlide = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'pptx' || officeDoc.slides().length <= 1) return;
    void (async () => {
      const outcome = await runOfficeOps([
        { functionId: 'pptx.slide.delete', request: { slideIndex: slidePosition }, label: '슬라이드 삭제' },
      ]);
      if (!outcome.ok) return;
      const remaining = officeDoc.slides().length;
      setOfficeGroup(Math.max(0, Math.min(officeGroup, remaining - 1)));
      setSelectedNode(null);
    })();
  }, [officeDoc, officeGroup, runOfficeOps, slidePosition]);

  const pptxMoveSlide = useCallback(
    (delta: -1 | 1) => {
      if (officeDoc === null || officeDoc.kind !== 'pptx') return;
      const toIndex = slidePosition + delta;
      if (toIndex < 1 || toIndex > officeDoc.slides().length) return;
      void (async () => {
        const outcome = await runOfficeOps([
          { functionId: 'pptx.slide.move', request: { slideIndex: slidePosition, toIndex }, label: delta < 0 ? '슬라이드 위로' : '슬라이드 아래로' },
        ]);
        if (!outcome.ok) return;
        setOfficeGroup(toIndex - 1);
        setSelectedNode(null);
      })();
    },
    [officeDoc, runOfficeOps, slidePosition],
  );

  const pptxAddTextBox = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'pptx') return;
    const request = {
      slideIndex: slidePosition,
      x: Math.round(1 * EMU_PER_INCH),
      y: Math.round(1 * EMU_PER_INCH),
      cx: Math.round(4 * EMU_PER_INCH),
      cy: Math.round(1.2 * EMU_PER_INCH),
      text: '텍스트 상자',
    };
    void (async () => {
      const outcome = await runOfficeOps([{ functionId: 'pptx.shape.addTextBox', request, label: '텍스트 상자 추가' }]);
      if (!outcome.ok) return;
      const value = outcome.results[0]?.ok ? (outcome.results[0].value as { shapeId?: string }) : undefined;
      if (value?.shapeId !== undefined) {
        setSelectedNode({
          id: `pptx:slide:${officeGroup}:shape:${value.shapeId}`,
          target: { format: 'pptx', kind: 'shape', index: officeGroup, shapeId: value.shapeId },
        });
      }
    })();
  }, [officeDoc, officeGroup, runOfficeOps, slidePosition]);

  const pptxShapeAction = useCallback(
    (kind: 'duplicate' | 'delete' | 'front' | 'back') => {
      if (officeDoc === null || officeDoc.kind !== 'pptx' || selectedShapeId === null) return;
      const op =
        kind === 'duplicate'
          ? duplicateOp(slidePosition, selectedShapeId)
          : kind === 'delete'
            ? deleteOp(slidePosition, selectedShapeId)
            : zOrderOp(slidePosition, selectedShapeId, kind);
      void runOfficeOps([op]);
    },
    [officeDoc, runOfficeOps, selectedShapeId, slidePosition],
  );

  const pptxStartTextEdit = useCallback(() => {
    if (selectedShapeId === null) return;
    setPptxEditRequest((current) => ({ shapeId: selectedShapeId, nonce: (current?.nonce ?? 0) + 1 }));
  }, [selectedShapeId]);

  /** R1.3 — 기본 도형 추가(`pptx.shape.add`). 현재 슬라이드에 추가하고 새 도형을 선택한다. */
  const pptxAddShape = useCallback(
    (prst: string) => {
      if (officeDoc === null || officeDoc.kind !== 'pptx') return;
      const request = {
        slideIndex: slidePosition,
        prst,
        x: Math.round(1.4 * EMU_PER_INCH),
        y: Math.round(1.6 * EMU_PER_INCH),
        cx: Math.round(2.6 * EMU_PER_INCH),
        cy: Math.round(1.4 * EMU_PER_INCH),
      };
      void (async () => {
        const outcome = await runOfficeOps([{ functionId: 'pptx.shape.add', request, label: '도형 추가' }]);
        if (!outcome.ok) return;
        const value = outcome.results[0]?.ok ? (outcome.results[0].value as { shapeId?: string }) : undefined;
        if (value?.shapeId !== undefined) {
          setSelectedNode({
            id: `pptx:slide:${officeGroup}:shape:${value.shapeId}`,
            target: { format: 'pptx', kind: 'shape', index: officeGroup, shapeId: value.shapeId },
          });
        }
      })();
    },
    [officeDoc, officeGroup, runOfficeOps, slidePosition],
  );

  /** R1.3 — 선택 도형 채우기(`pptx.shape.setFill`). color=null이면 채우기 없음. */
  const pptxShapeFill = useCallback(
    (color: string | null) => {
      if (officeDoc === null || officeDoc.kind !== 'pptx' || selectedShapeId === null) return;
      const request = {
        slideIndex: slidePosition,
        shapeId: selectedShapeId,
        fill: color === null ? { kind: 'none' } : { kind: 'solid', color },
      };
      void runOfficeOps([
        { functionId: 'pptx.shape.setFill', request, label: color === null ? '채우기 없음' : '채우기 적용' },
      ]);
    },
    [officeDoc, runOfficeOps, selectedShapeId, slidePosition],
  );

  /** R1.3 — 선택 도형 선(`pptx.shape.setLine`). */
  const pptxShapeLine = useCallback(
    (line: { readonly color?: string; readonly widthPt?: number; readonly none?: boolean }) => {
      if (officeDoc === null || officeDoc.kind !== 'pptx' || selectedShapeId === null) return;
      const request = { slideIndex: slidePosition, shapeId: selectedShapeId, line };
      void runOfficeOps([
        { functionId: 'pptx.shape.setLine', request, label: line.none === true ? '선 없음' : '선 서식' },
      ]);
    },
    [officeDoc, runOfficeOps, selectedShapeId, slidePosition],
  );

  /** R1.3 — 선택 도형 텍스트 서식(`pptx.text.format`). 도형 전체 문단·런에 적용한다. */
  const pptxTextFormat = useCallback(
    (patch: {
      readonly align?: 'left' | 'center' | 'right' | 'justify';
      readonly fontSizePt?: number;
      readonly bold?: boolean;
      readonly italic?: boolean;
      readonly underline?: boolean;
      readonly color?: string;
      readonly fontFamily?: string;
    }) => {
      if (officeDoc === null || officeDoc.kind !== 'pptx' || selectedShapeId === null) return;
      const request = { slideIndex: slidePosition, shapeId: selectedShapeId, ...patch };
      void runOfficeOps([{ functionId: 'pptx.text.format', request, label: '텍스트 서식' }]);
    },
    [officeDoc, runOfficeOps, selectedShapeId, slidePosition],
  );

  // 선택 도형의 현재 텍스트 서식 — 읽기 전용 `pptx.render.inspect`로 읽어 토글 상태를 맞춘다.
  useEffect(() => {
    setPptxTextState(null);
    if (officeDoc === null || officeDoc.kind !== 'pptx' || selectedShapeId === null) return;
    let cancelled = false;
    void inspectPptxRender(officeDoc, slidePosition).then((value) => {
      if (cancelled || value === null) return;
      const shape = pptxShapesById(value, slidePosition).get(selectedShapeId);
      const paragraph = shape?.text?.paragraphs[0];
      const run = paragraph?.runs[0];
      setPptxTextState({
        bold: run?.format.bold === true,
        italic: run?.format.italic === true,
        underline:
          run?.format.underline !== null &&
          run?.format.underline !== undefined &&
          run?.format.underline !== '' &&
          run?.format.underline !== 'none',
        align: pptxAlignmentCss(paragraph?.alignment ?? null),
      });
    });
    return () => {
      cancelled = true;
    };
  }, [officeDoc, officeTick, selectedShapeId, slidePosition]);

  const docxAddParagraph = useCallback(
    (afterIndex?: number) => {
      if (officeDoc === null || officeDoc.kind !== 'docx') return;
      const request = afterIndex === undefined ? { text: '' } : { index: afterIndex + 1, text: '' };
      void (async () => {
        const outcome = await runOfficeOps([
          { functionId: 'docx.paragraph.insert', request, label: afterIndex === undefined ? '문단 추가' : '뒤에 문단 추가' },
        ]);
        if (!outcome.ok) return;
        const value = outcome.results[0]?.ok ? (outcome.results[0].value as { index?: number }) : undefined;
        if (typeof value?.index === 'number') setDocxBlock({ kind: 'paragraph', index: value.index, text: '', style: null });
      })();
    },
    [officeDoc, runOfficeOps],
  );

  const docxDeleteParagraph = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx' || selectedDocxParagraph === null) return;
    void (async () => {
      const outcome = await runOfficeOps([
        { functionId: 'docx.paragraph.delete', request: { index: selectedDocxParagraph.index }, label: '문단 삭제' },
      ]);
      if (outcome.ok) setDocxBlock(null);
    })();
  }, [officeDoc, runOfficeOps, selectedDocxParagraph]);

  const docxTableAddRow = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx' || selectedDocxTable === null) return;
    const request = {
      table: selectedDocxTable.index,
      ...(selectedDocxTable.row !== undefined ? { at: selectedDocxTable.row } : {}),
    };
    void runOfficeOps([{ functionId: 'docx.table.insertRow', request, label: '표 행 추가' }]);
  }, [officeDoc, runOfficeOps, selectedDocxTable]);

  const docxTableDeleteRow = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx' || selectedDocxTable === null) return;
    const row = selectedDocxTable.row ?? Math.max(0, (selectedDocxTable.rows ?? 2) - 2);
    void runOfficeOps([{ functionId: 'docx.table.deleteRow', request: { table: selectedDocxTable.index, row }, label: '표 행 삭제' }]);
  }, [officeDoc, runOfficeOps, selectedDocxTable]);

  const docxLandscape = docxPage.widthTwips > docxPage.heightTwips;
  const docxMarginsNarrow = docxPage.margins.left <= 900 && docxPage.margins.right <= 900;

  const docxToggleOrientation = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx') return;
    const long = Math.max(docxPage.widthTwips, docxPage.heightTwips);
    const short = Math.min(docxPage.widthTwips, docxPage.heightTwips);
    const request = docxLandscape
      ? { orientation: 'portrait', width: short, height: long }
      : { orientation: 'landscape', width: long, height: short };
    void runOfficeOps([{ functionId: 'docx.section.setPage', request, label: docxLandscape ? '세로 방향' : '가로 방향' }]);
  }, [docxLandscape, docxPage.heightTwips, docxPage.widthTwips, officeDoc, runOfficeOps]);

  const docxToggleMargins = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx') return;
    const value = docxMarginsNarrow ? 1440 : 720;
    void runOfficeOps([
      {
        functionId: 'docx.section.setPage',
        request: { margins: { top: value, right: value, bottom: value, left: value } },
        label: docxMarginsNarrow ? '보통 여백' : '좁은 여백',
      },
    ]);
  }, [docxMarginsNarrow, officeDoc, runOfficeOps]);

  /** R1.3 — 선택 문단 서식(`docx.paragraph.format`). 본문 직계 문단만 다룬다. */
  const docxParagraphFormat = useCallback(
    (patch: {
      readonly align?: 'left' | 'center' | 'right' | 'both';
      readonly styleId?: string | null;
      readonly fontFamily?: string;
      readonly fontSizePt?: number;
      readonly bold?: boolean;
      readonly italic?: boolean;
      readonly underline?: boolean;
      readonly color?: string | null;
    }) => {
      if (officeDoc === null || officeDoc.kind !== 'docx' || selectedDocxParagraph === null) return;
      const request = { index: selectedDocxParagraph.index, ...patch };
      void runOfficeOps([{ functionId: 'docx.paragraph.format', request, label: '문단 서식' }]);
    },
    [officeDoc, runOfficeOps, selectedDocxParagraph],
  );

  /** R1.3 — 페이지 나누기 문단 삽입(`docx.pageBreak.insert`). 선택 문단이 있으면 그 앞, 없으면 본문 끝. */
  const docxInsertPageBreak = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx') return;
    const request = selectedDocxParagraph === null ? {} : { index: selectedDocxParagraph.index };
    void runOfficeOps([{ functionId: 'docx.pageBreak.insert', request, label: '페이지 나누기' }]);
  }, [officeDoc, runOfficeOps, selectedDocxParagraph]);

  /** R1.3 — 표 열 삽입(`docx.table.insertColumn`). 클릭한 열 뒤에 넣는다(열 미지정이면 마지막 열 뒤). */
  const docxTableInsertColumn = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx' || selectedDocxTable === null) return;
    const request = {
      table: selectedDocxTable.index,
      ...(selectedDocxTable.col === undefined ? {} : { at: selectedDocxTable.col }),
    };
    void runOfficeOps([{ functionId: 'docx.table.insertColumn', request, label: '표 열 추가' }]);
  }, [officeDoc, runOfficeOps, selectedDocxTable]);

  /** R1.3 — 표 열 삭제(`docx.table.deleteColumn`). 클릭한 열을 지운다. */
  const docxTableDeleteColumn = useCallback(() => {
    if (officeDoc === null || officeDoc.kind !== 'docx' || selectedDocxTable === null) return;
    const col = selectedDocxTable.col ?? Math.max(0, (selectedDocxTable.cols ?? 2) - 1);
    void runOfficeOps([
      { functionId: 'docx.table.deleteColumn', request: { table: selectedDocxTable.index, col }, label: '표 열 삭제' },
    ]);
  }, [officeDoc, runOfficeOps, selectedDocxTable]);

  // 선택 문단의 현재 서식 — 읽기 전용 `docx.render.inspect`로 읽어 토글 표시를 맞춘다.
  useEffect(() => {
    setDocxParaState(null);
    if (officeDoc === null || officeDoc.kind !== 'docx' || selectedDocxParagraph === null || officeGroup !== 0) return;
    let cancelled = false;
    void inspectDocxRender(officeDoc).then((value) => {
      if (cancelled || value === null) return;
      const paragraph = docxParagraphsByIndex(value).get(selectedDocxParagraph.index);
      if (paragraph === undefined) return;
      const run = paragraph.runs.find((entry) => entry.kind === 'text') ?? paragraph.runs[0];
      setDocxParaState({
        bold: run?.format.bold === true,
        italic: run?.format.italic === true,
        underline:
          run?.format.underline !== null &&
          run?.format.underline !== undefined &&
          run?.format.underline !== '' &&
          run?.format.underline !== 'none',
        align: paragraph.resolved?.alignment ?? null,
      });
    });
    return () => {
      cancelled = true;
    };
  }, [officeDoc, officeGroup, officeTick, selectedDocxParagraph]);

  const docTools = useMemo(() => {
    if (officeDoc === null) return undefined;
    if (officeDoc.kind === 'pptx') {
      const shapeDisabled = selectedShapeId === null;
      return (
        <div className="doctools" role="group" aria-label="슬라이드와 도형 도구" data-testid="pptx-toolbar">
          <DocToolButton testId="pptx-slide-add" icon="slide-plus" label="슬라이드 추가" title="현재 슬라이드 뒤에 슬라이드 추가" onClick={pptxAddSlide} />
          <DocToolButton testId="pptx-slide-duplicate" icon="copy" label="슬라이드 복제" title="현재 슬라이드 복제" onClick={pptxDuplicateSlide} />
          <DocToolButton testId="pptx-slide-delete" icon="trash" label="슬라이드 삭제" title="현재 슬라이드 삭제" onClick={pptxDeleteSlide} disabled={slideTotal <= 1} />
          <DocToolButton testId="pptx-slide-up" icon="arrow-up" label="슬라이드를 앞으로" title="슬라이드를 앞으로" onClick={() => pptxMoveSlide(-1)} disabled={slidePosition <= 1} />
          <DocToolButton testId="pptx-slide-down" icon="arrow-down" label="슬라이드를 뒤로" title="슬라이드를 뒤로" onClick={() => pptxMoveSlide(1)} disabled={slidePosition >= slideTotal} />
          <span className="doctools__sep" aria-hidden="true" />
          <DocToolButton testId="pptx-add-textbox" icon="text-plus" label="텍스트 상자 추가" title="텍스트 상자 추가" onClick={pptxAddTextBox} />
          <select
            className="field__input field__input--tiny doctools__select"
            value={pptxPrst}
            onChange={(event) => setPptxPrst(event.target.value)}
            aria-label="도형 종류"
            data-testid="pptx-shape-prst"
            title="추가할 기본 도형"
          >
            <option value="rect">사각형</option>
            <option value="roundRect">둥근 사각형</option>
            <option value="ellipse">타원</option>
            <option value="triangle">삼각형</option>
            <option value="diamond">마름모</option>
            <option value="pentagon">오각형</option>
            <option value="hexagon">육각형</option>
            <option value="rightArrow">화살표</option>
            <option value="line">선</option>
          </select>
          <DocToolButton testId="pptx-shape-add" icon="shapes" label="도형 추가" title="선택한 도형을 현재 슬라이드에 추가" onClick={() => pptxAddShape(pptxPrst)} />
          <span className="doctools__sep" aria-hidden="true" />
          <DocToolButton testId="pptx-tb-edit-text" icon="text-edit" label="텍스트 편집" title="선택한 도형의 텍스트 편집" onClick={pptxStartTextEdit} disabled={shapeDisabled} />
          <DocToolButton testId="pptx-tb-shape-duplicate" icon="copy" label="도형 복제" title="선택한 도형 복제" onClick={() => pptxShapeAction('duplicate')} disabled={shapeDisabled} />
          <DocToolButton testId="pptx-tb-shape-front" icon="bring-front" label="맨 앞으로" title="선택한 도형 맨 앞으로" onClick={() => pptxShapeAction('front')} disabled={shapeDisabled} />
          <DocToolButton testId="pptx-tb-shape-back" icon="send-back" label="맨 뒤로" title="선택한 도형 맨 뒤로" onClick={() => pptxShapeAction('back')} disabled={shapeDisabled} />
          <DocToolButton testId="pptx-tb-shape-delete" icon="trash" label="도형 삭제" title="선택한 도형 삭제" onClick={() => pptxShapeAction('delete')} disabled={shapeDisabled} />
          <span className="doctools__sep" aria-hidden="true" />
          <select
            className="field__input field__input--tiny doctools__select"
            value={pptxFillColor}
            onChange={(event) => setPptxFillColor(event.target.value)}
            aria-label="채우기 색"
            data-testid="pptx-fill-color"
            title="선택한 도형 채우기 색"
            disabled={shapeDisabled}
          >
            {FILL_SWATCHES.map((swatch) => (
              <option key={swatch.value} value={swatch.value}>
                {swatch.label}
              </option>
            ))}
          </select>
          <DocToolButton testId="pptx-fill-apply" icon="fill" label="채우기 적용" title="선택한 도형에 채우기 적용" onClick={() => pptxShapeFill(pptxFillColor)} disabled={shapeDisabled} />
          <DocToolButton testId="pptx-fill-none" icon="fill-off" label="채우기 없음" title="선택한 도형 채우기 없음" onClick={() => pptxShapeFill(null)} disabled={shapeDisabled} />
          <select
            className="field__input field__input--tiny doctools__select"
            value={pptxLineColor}
            onChange={(event) => setPptxLineColor(event.target.value)}
            aria-label="선 색"
            data-testid="pptx-line-color"
            title="선 색"
            disabled={shapeDisabled}
          >
            {LINE_SWATCHES.map((swatch) => (
              <option key={swatch.value} value={swatch.value}>
                {swatch.label}
              </option>
            ))}
          </select>
          <input
            className="field__input field__input--tiny doctools__num"
            type="number"
            min={0}
            max={20}
            step={0.25}
            value={pptxLineWidth}
            onChange={(event) => setPptxLineWidth(event.target.value)}
            aria-label="선 굵기(pt)"
            data-testid="pptx-line-width"
            title="선 굵기(pt)"
            disabled={shapeDisabled}
          />
          <DocToolButton
            testId="pptx-line-apply"
            icon="line"
            label="선 적용"
            title="선 색·굵기 적용"
            onClick={() => pptxShapeLine({ color: pptxLineColor, widthPt: Math.max(0.25, Number(pptxLineWidth) || 1) })}
            disabled={shapeDisabled}
          />
          <DocToolButton testId="pptx-line-none" icon="line-off" label="선 없음" title="선 없음" onClick={() => pptxShapeLine({ none: true })} disabled={shapeDisabled} />
          <span className="doctools__sep" aria-hidden="true" />
          <DocToolButton
            testId="pptx-text-bold"
            icon="bold"
            label="굵게"
            title="굵게"
            onClick={() => pptxTextFormat({ bold: pptxTextState?.bold !== true })}
            disabled={shapeDisabled}
            pressed={pptxTextState?.bold === true}
          />
          <DocToolButton
            testId="pptx-text-italic"
            icon="italic"
            label="기울임"
            title="기울임"
            onClick={() => pptxTextFormat({ italic: pptxTextState?.italic !== true })}
            disabled={shapeDisabled}
            pressed={pptxTextState?.italic === true}
          />
          <DocToolButton
            testId="pptx-text-underline"
            icon="underline"
            label="밑줄"
            title="밑줄"
            onClick={() => pptxTextFormat({ underline: pptxTextState?.underline !== true })}
            disabled={shapeDisabled}
            pressed={pptxTextState?.underline === true}
          />
          <select
            className="field__input field__input--tiny doctools__select"
            value={pptxTextSize}
            onChange={(event) => {
              const next = event.target.value;
              setPptxTextSize(next);
              const size = Number(next);
              if (Number.isFinite(size) && size > 0) pptxTextFormat({ fontSizePt: size });
            }}
            aria-label="글자 크기"
            data-testid="pptx-text-size"
            title="글자 크기(pt)"
            disabled={shapeDisabled}
          >
            {TEXT_SIZES.map((size) => (
              <option key={size} value={String(size)}>
                {size}pt
              </option>
            ))}
          </select>
          {(
            [
              ['left', 'align-left', '왼쪽 정렬'],
              ['center', 'align-center', '가운데 정렬'],
              ['right', 'align-right', '오른쪽 정렬'],
            ] as const
          ).map(([value, icon, label]) => (
            <DocToolButton
              key={value}
              testId={`pptx-text-align-${value}`}
              icon={icon}
              label={label}
              title={label}
              onClick={() => pptxTextFormat({ align: value })}
              disabled={shapeDisabled}
              pressed={pptxTextState?.align === value}
            />
          ))}
          <select
            className="field__input field__input--tiny doctools__select"
            value={pptxTextColor}
            onChange={(event) => {
              const next = event.target.value;
              setPptxTextColor(next);
              pptxTextFormat({ color: next });
            }}
            aria-label="글자 색"
            data-testid="pptx-text-color"
            title="글자 색"
            disabled={shapeDisabled}
          >
            {LINE_SWATCHES.map((swatch) => (
              <option key={swatch.value} value={swatch.value}>
                {swatch.label}
              </option>
            ))}
          </select>
        </div>
      );
    }
    const bodyGroup = officeGroup === 0;
    const paragraphDisabled = !bodyGroup || selectedDocxParagraph === null;
    const tableDisabled = !bodyGroup || selectedDocxTable === null;
    return (
      <div className="doctools" role="group" aria-label="문단과 표 도구" data-testid="docx-toolbar">
        <DocToolButton
          testId="docx-paragraph-add"
          icon="paragraph-plus"
          label="문단 추가"
          title={bodyGroup ? '문서 끝에 빈 문단 추가' : '본문 구역에서만 사용할 수 있습니다'}
          onClick={() => docxAddParagraph()}
          disabled={!bodyGroup}
        />
        <DocToolButton
          testId="docx-paragraph-insert-after"
          icon="paragraph-insert"
          label="문단 뒤에 추가"
          title="선택한 문단 뒤에 빈 문단 추가"
          onClick={() => docxAddParagraph(selectedDocxParagraph?.index)}
          disabled={paragraphDisabled}
        />
        <DocToolButton testId="docx-paragraph-delete" icon="paragraph-minus" label="문단 삭제" title="선택한 문단 삭제" onClick={docxDeleteParagraph} disabled={paragraphDisabled} />
        <span className="doctools__sep" aria-hidden="true" />
        <DocToolButton
          testId="docx-bold"
          icon="bold"
          label="굵게"
          title="선택한 문단 굵게"
          onClick={() => docxParagraphFormat({ bold: docxParaState?.bold !== true })}
          disabled={paragraphDisabled}
          pressed={docxParaState?.bold === true}
        />
        <DocToolButton
          testId="docx-italic"
          icon="italic"
          label="기울임"
          title="선택한 문단 기울임"
          onClick={() => docxParagraphFormat({ italic: docxParaState?.italic !== true })}
          disabled={paragraphDisabled}
          pressed={docxParaState?.italic === true}
        />
        <DocToolButton
          testId="docx-underline"
          icon="underline"
          label="밑줄"
          title="선택한 문단 밑줄"
          onClick={() => docxParagraphFormat({ underline: docxParaState?.underline !== true })}
          disabled={paragraphDisabled}
          pressed={docxParaState?.underline === true}
        />
        <select
          className="field__input field__input--tiny doctools__select"
          value={docxFontSize}
          onChange={(event) => {
            const next = event.target.value;
            setDocxFontSize(next);
            const size = Number(next);
            if (Number.isFinite(size) && size > 0) docxParagraphFormat({ fontSizePt: size });
          }}
          aria-label="글자 크기(pt)"
          data-testid="docx-font-size"
          title="선택한 문단 글자 크기(pt)"
          disabled={paragraphDisabled}
        >
          {TEXT_SIZES.map((size) => (
            <option key={size} value={String(size)}>
              {size}pt
            </option>
          ))}
        </select>
        {DOCX_ALIGN_LABELS.map(([value, icon, label]) => (
          <DocToolButton
            key={value}
            testId={`docx-align-${value}`}
            icon={icon}
            label={label}
            title={label}
            onClick={() => docxParagraphFormat({ align: value })}
            disabled={paragraphDisabled}
            pressed={docxParaState?.align === value}
          />
        ))}
        <select
          className="field__input field__input--tiny doctools__select"
          value={docxTextColor}
          onChange={(event) => {
            const next = event.target.value;
            setDocxTextColor(next);
            docxParagraphFormat({ color: next });
          }}
          aria-label="글자 색"
          data-testid="docx-color"
          title="선택한 문단 글자 색"
          disabled={paragraphDisabled}
        >
          {LINE_SWATCHES.map((swatch) => (
            <option key={swatch.value} value={swatch.value}>
              {swatch.label}
            </option>
          ))}
        </select>
        <span className="doctools__sep" aria-hidden="true" />
        <DocToolButton testId="docx-table-add-row" icon="table-row-plus" label="표 행 추가" title="선택한 표에 행 추가" onClick={docxTableAddRow} disabled={tableDisabled} />
        <DocToolButton testId="docx-table-delete-row" icon="table-row-minus" label="표 행 삭제" title="선택한 표에서 행 삭제" onClick={docxTableDeleteRow} disabled={tableDisabled} />
        <DocToolButton testId="docx-table-add-col" icon="table-col-plus" label="표 열 추가" title="클릭한 열 뒤에 열 추가" onClick={docxTableInsertColumn} disabled={tableDisabled} />
        <DocToolButton testId="docx-table-delete-col" icon="table-col-minus" label="표 열 삭제" title="클릭한 열 삭제" onClick={docxTableDeleteColumn} disabled={tableDisabled} />
        <span className="doctools__sep" aria-hidden="true" />
        <DocToolButton
          testId="docx-page-break"
          icon="page-break"
          label="페이지 나누기"
          title={selectedDocxParagraph === null ? '문서 끝에 페이지 나누기 삽입' : '선택한 문단 앞에 페이지 나누기 삽입'}
          onClick={docxInsertPageBreak}
          disabled={!bodyGroup}
        />
        <DocToolButton
          testId="docx-orientation-toggle"
          icon="orientation"
          label={docxLandscape ? '세로로 전환' : '가로로 전환'}
          title={`현재 ${docxLandscape ? '가로' : '세로'} — 클릭해 ${docxLandscape ? '세로' : '가로'}로 전환`}
          onClick={docxToggleOrientation}
        />
        <DocToolButton
          testId="docx-margins-toggle"
          icon="margins"
          label={docxMarginsNarrow ? '여백 보통' : '여백 좁게'}
          title="페이지 여백 바꾸기"
          onClick={docxToggleMargins}
        />
      </div>
    );
  }, [
    docxAddParagraph,
    docxDeleteParagraph,
    docxFontSize,
    docxInsertPageBreak,
    docxLandscape,
    docxMarginsNarrow,
    docxParaState,
    docxParagraphFormat,
    docxTableAddRow,
    docxTableDeleteColumn,
    docxTableDeleteRow,
    docxTableInsertColumn,
    docxTextColor,
    docxToggleMargins,
    docxToggleOrientation,
    officeDoc,
    officeGroup,
    pptxAddShape,
    pptxAddSlide,
    pptxAddTextBox,
    pptxDeleteSlide,
    pptxDuplicateSlide,
    pptxFillColor,
    pptxLineColor,
    pptxLineWidth,
    pptxMoveSlide,
    pptxPrst,
    pptxShapeAction,
    pptxShapeFill,
    pptxShapeLine,
    pptxStartTextEdit,
    pptxTextColor,
    pptxTextFormat,
    pptxTextSize,
    pptxTextState,
    selectedDocxParagraph,
    selectedDocxTable,
    selectedShapeId,
    slidePosition,
    slideTotal,
  ]);

  const contextSections: ContextSection[] = useMemo(() => {
    if (officeDoc === null) {
      const styleBits: string[] = [];
      if (selectedCell?.style?.bold === true) styleBits.push('굵게');
      if (selectedCell?.style?.italic === true) styleBits.push('기울임');
      if (selectedCell?.style?.underline === true) styleBits.push('밑줄');
      if (selectedCell?.style?.align !== undefined) {
        styleBits.push(
          selectedCell.style.align === 'center'
            ? '가운데 정렬'
            : selectedCell.style.align === 'right'
              ? '오른쪽 정렬'
              : '왼쪽 정렬',
        );
      }
      if (selectedCell?.style?.fontFamily !== undefined) styleBits.push(`글꼴 ${selectedCell.style.fontFamily}`);
      if (selectedCell?.style?.fontSizePt !== undefined) styleBits.push(`${selectedCell.style.fontSizePt}pt`);
      if (selectedCell?.style?.border !== undefined) styleBits.push('테두리');
      if (selectedCell?.style?.numFmt !== undefined) styleBits.push(`표시 형식 ${selectedCell.style.numFmt}`);
      const value = selectedCell?.value;
      const valueText =
        value === undefined || value === null
          ? '(빈 셀)'
          : typeof value === 'object'
            ? `=${value.formula}`
            : String(value);
      return [
        {
          id: 'cell',
          title: '선택한 셀',
          rows: [
            { label: '주소', value: rangeText, mono: true, testId: 'context-address' },
            { label: value === undefined || value === null ? '값' : typeof value === 'object' ? '수식' : '값', value: valueText, testId: 'context-value' },
            { label: '서식', value: styleBits.length === 0 ? '기본' : styleBits.join(' · '), testId: 'context-style' },
          ],
        },
        {
          id: 'sheet',
          title: '시트',
          rows: [
            { label: '이름', value: sheet?.name ?? '—' },
            { label: '크기', value: sheet === undefined ? '—' : `${Math.max(sheet.rows.length, 0)}행 × ${sheet.rows.reduce((max, row) => Math.max(max, row.length), 0)}열` },
          ],
          actions: [
            { id: 'sheet-add', label: '시트 추가', testId: 'context-sheet-add', onClick: addSheetQuick },
            { id: 'sheet-dup', label: '복제', testId: 'context-sheet-duplicate', onClick: duplicateSheetQuick },
            { id: 'sheet-del', label: '시트 삭제', testId: 'context-sheet-delete', disabled: workbook.sheets.length <= 1, onClick: deleteSheetQuick },
          ],
        },
        {
          id: 'range',
          title: '선택 범위',
          rows: [{ label: '범위', value: rangeText, mono: true }],
          actions: [
            { id: 'merge', label: '병합', testId: 'context-merge', disabled: rangeFocus === null, onClick: mergeSelection },
            { id: 'unmerge', label: '병합 해제', testId: 'context-unmerge', onClick: unmergeSelection },
            {
              id: 'bold',
              label: '굵게',
              testId: 'context-bold',
              onClick: () => applyRangeStylePatch({ bold: selectedCell?.style?.bold === true ? false : true }),
            },
            {
              id: 'italic',
              label: '기울임',
              testId: 'context-italic',
              onClick: () => applyRangeStylePatch({ italic: selectedCell?.style?.italic === true ? false : true }),
            },
            {
              id: 'underline',
              label: '밑줄',
              testId: 'context-underline',
              onClick: () => applyRangeStylePatch({ underline: selectedCell?.style?.underline === true ? false : true }),
            },
            { id: 'align-left', label: '왼쪽', testId: 'context-align-left', onClick: () => applyRangeStylePatch({ align: 'left' }) },
            { id: 'align-center', label: '가운데', testId: 'context-align-center', onClick: () => applyRangeStylePatch({ align: 'center' }) },
            { id: 'align-right', label: '오른쪽', testId: 'context-align-right', onClick: () => applyRangeStylePatch({ align: 'right' }) },
            { id: 'border', label: '테두리', testId: 'context-border', onClick: () => applyRangeStylePatch({ border: { all: 'thin', color: '#1F2937' } }) },
            { id: 'border-clear', label: '테두리 없음', testId: 'context-border-clear', onClick: () => applyRangeStylePatch({ border: null }) },
            { id: 'clear', label: '내용 지우기', testId: 'context-clear', onClick: clearSelection },
          ],
        },
        {
          id: 'structure',
          title: '행·열',
          rows: [{ label: '기준', value: rangeText, mono: true }],
          actions: [
            { id: 'row-insert', label: '행 삽입', testId: 'context-row-insert', onClick: () => xlsxStructureShift('rows', 'insert') },
            { id: 'row-delete', label: '행 삭제', testId: 'context-row-delete', onClick: () => xlsxStructureShift('rows', 'delete') },
            { id: 'col-insert', label: '열 삽입', testId: 'context-col-insert', onClick: () => xlsxStructureShift('cols', 'insert') },
            { id: 'col-delete', label: '열 삭제', testId: 'context-col-delete', onClick: () => xlsxStructureShift('cols', 'delete') },
          ],
          hint: '표·조건부 서식 등 보존 객체가 있는 시트는 엔진이 명시 거부합니다.',
        },
      ];
    }
    if (officeDoc.kind === 'pptx') {
      const shapeRows = selectedPptxShape === null
        ? [{ label: '선택', value: '캔버스에서 도형을 클릭하세요', testId: 'context-shape-none' }]
        : [
            { label: '도형', value: `${selectedPptxShape.name ?? selectedPptxShape.shapeId}`, testId: 'context-shape-name' },
            {
              label: '위치·크기',
              value:
                selectedPptxShape.geometry === null
                  ? '—'
                  : `${(selectedPptxShape.geometry.x / EMU_PER_INCH).toFixed(2)}″, ${(selectedPptxShape.geometry.y / EMU_PER_INCH).toFixed(2)}″ · ${(selectedPptxShape.geometry.width / EMU_PER_INCH).toFixed(2)}″ × ${(selectedPptxShape.geometry.height / EMU_PER_INCH).toFixed(2)}″`,
              testId: 'context-shape-geometry',
            },
          ];
      const shapeDisabled = selectedShapeId === null;
      return [
        {
          id: 'slide',
          title: '슬라이드',
          rows: [{ label: '번호', value: `${slidePosition} / ${slideTotal}`, testId: 'context-slide' }],
          actions: [
            { id: 'slide-add', label: '+ 슬라이드', testId: 'context-slide-add', onClick: pptxAddSlide },
            { id: 'slide-dup', label: '복제', testId: 'context-slide-duplicate', onClick: pptxDuplicateSlide },
            { id: 'slide-up', label: '위로', testId: 'context-slide-up', disabled: slidePosition <= 1, onClick: () => pptxMoveSlide(-1) },
            { id: 'slide-down', label: '아래로', testId: 'context-slide-down', disabled: slidePosition >= slideTotal, onClick: () => pptxMoveSlide(1) },
            { id: 'slide-del', label: '삭제', testId: 'context-slide-delete', disabled: slideTotal <= 1, onClick: pptxDeleteSlide },
          ],
        },
        {
          id: 'shape',
          title: '선택한 도형',
          rows: shapeRows,
          actions: [
            { id: 'shape-edit', label: '텍스트 편집', testId: 'context-shape-edit', disabled: shapeDisabled, onClick: pptxStartTextEdit },
            { id: 'shape-dup', label: '복제', testId: 'context-shape-duplicate', disabled: shapeDisabled, onClick: () => pptxShapeAction('duplicate') },
            { id: 'shape-front', label: '맨 앞으로', testId: 'context-shape-front', disabled: shapeDisabled, onClick: () => pptxShapeAction('front') },
            { id: 'shape-back', label: '맨 뒤로', testId: 'context-shape-back', disabled: shapeDisabled, onClick: () => pptxShapeAction('back') },
            { id: 'shape-del', label: '삭제', testId: 'context-shape-delete', disabled: shapeDisabled, onClick: () => pptxShapeAction('delete') },
          ],
        },
        {
          id: 'insert',
          title: '개체 추가',
          actions: [
            { id: 'add-textbox', label: '+ 텍스트 상자', testId: 'context-add-textbox', onClick: pptxAddTextBox },
          ],
          hint: '도형은 툴바에서 종류를 고른 뒤 “도형 추가”를 누릅니다.',
        },
        {
          id: 'format',
          title: '도형 서식',
          actions: [
            { id: 'fill', label: '채우기', testId: 'context-shape-fill', disabled: shapeDisabled, onClick: () => pptxShapeFill(pptxFillColor) },
            { id: 'fill-none', label: '채움 없음', testId: 'context-shape-fill-none', disabled: shapeDisabled, onClick: () => pptxShapeFill(null) },
            { id: 'line', label: '선', testId: 'context-shape-line', disabled: shapeDisabled, onClick: () => pptxShapeLine({ color: pptxLineColor, widthPt: Math.max(0.25, Number(pptxLineWidth) || 1) }) },
            { id: 'line-none', label: '선 없음', testId: 'context-shape-line-none', disabled: shapeDisabled, onClick: () => pptxShapeLine({ none: true }) },
            { id: 'text-bold', label: '굵게', testId: 'context-shape-bold', disabled: shapeDisabled, onClick: () => pptxTextFormat({ bold: pptxTextState?.bold !== true }) },
            { id: 'text-italic', label: '기울임', testId: 'context-shape-italic', disabled: shapeDisabled, onClick: () => pptxTextFormat({ italic: pptxTextState?.italic !== true }) },
            { id: 'text-underline', label: '밑줄', testId: 'context-shape-underline', disabled: shapeDisabled, onClick: () => pptxTextFormat({ underline: pptxTextState?.underline !== true }) },
            { id: 'text-center', label: '가운데 정렬', testId: 'context-shape-align-center', disabled: shapeDisabled, onClick: () => pptxTextFormat({ align: 'center' }) },
          ],
        },
      ];
    }
    // DOCX
    const bodyGroup = officeGroup === 0;
    const paragraphRow =
      selectedDocxParagraph === null
        ? [{ label: '문단', value: '문단을 클릭해 선택하세요', testId: 'context-paragraph-none' }]
        : [
            { label: '문단', value: `${selectedDocxParagraph.index + 1}${selectedDocxParagraph.style ? ` · ${selectedDocxParagraph.style}` : ''}`, testId: 'context-paragraph' },
            { label: '내용', value: (selectedDocxParagraph.text ?? '').slice(0, 80) || '(빈 문단)', testId: 'context-paragraph-text' },
          ];
    const tableRow =
      selectedDocxTable === null
        ? []
        : [
            { label: '표', value: `${selectedDocxTable.rows ?? '?'}행 × ${selectedDocxTable.cols ?? '?'}열`, testId: 'context-table' },
            ...(selectedDocxTable.row === undefined ? [] : [{ label: '선택한 행', value: `${selectedDocxTable.row + 1}행`, testId: 'context-table-row' }]),
            ...(selectedDocxTable.col === undefined ? [] : [{ label: '선택한 열', value: `${selectedDocxTable.col + 1}열`, testId: 'context-table-col' }]),
          ];
    return [
      {
        id: 'selection',
        title: '선택',
        rows: [...paragraphRow, ...tableRow],
        actions: [
          { id: 'p-add', label: '+ 문단', testId: 'context-paragraph-add', disabled: !bodyGroup, onClick: () => docxAddParagraph() },
          { id: 'p-del', label: '문단 삭제', testId: 'context-paragraph-delete', disabled: !bodyGroup || selectedDocxParagraph === null, onClick: docxDeleteParagraph },
          { id: 't-add-row', label: '+ 표 행', testId: 'context-table-add-row', disabled: !bodyGroup || selectedDocxTable === null, onClick: docxTableAddRow },
          { id: 't-del-row', label: '표 행 삭제', testId: 'context-table-delete-row', disabled: !bodyGroup || selectedDocxTable === null, onClick: docxTableDeleteRow },
          { id: 't-add-col', label: '+ 표 열', testId: 'context-table-add-col', disabled: !bodyGroup || selectedDocxTable === null, onClick: docxTableInsertColumn },
          { id: 't-del-col', label: '표 열 삭제', testId: 'context-table-delete-col', disabled: !bodyGroup || selectedDocxTable === null, onClick: docxTableDeleteColumn },
          { id: 'page-break', label: '페이지 나누기', testId: 'context-page-break', disabled: !bodyGroup, onClick: docxInsertPageBreak },
        ],
      },
      {
        id: 'format',
        title: '문단 서식',
        actions: [
          { id: 'p-bold', label: '굵게', testId: 'context-paragraph-bold', disabled: !bodyGroup || selectedDocxParagraph === null, onClick: () => docxParagraphFormat({ bold: docxParaState?.bold !== true }) },
          { id: 'p-italic', label: '기울임', testId: 'context-paragraph-italic', disabled: !bodyGroup || selectedDocxParagraph === null, onClick: () => docxParagraphFormat({ italic: docxParaState?.italic !== true }) },
          { id: 'p-underline', label: '밑줄', testId: 'context-paragraph-underline', disabled: !bodyGroup || selectedDocxParagraph === null, onClick: () => docxParagraphFormat({ underline: docxParaState?.underline !== true }) },
          { id: 'p-left', label: '왼쪽', testId: 'context-paragraph-align-left', disabled: !bodyGroup || selectedDocxParagraph === null, onClick: () => docxParagraphFormat({ align: 'left' }) },
          { id: 'p-center', label: '가운데', testId: 'context-paragraph-align-center', disabled: !bodyGroup || selectedDocxParagraph === null, onClick: () => docxParagraphFormat({ align: 'center' }) },
          { id: 'p-right', label: '오른쪽', testId: 'context-paragraph-align-right', disabled: !bodyGroup || selectedDocxParagraph === null, onClick: () => docxParagraphFormat({ align: 'right' }) },
        ],
        hint: '선택한 문단의 모든 런에 적용됩니다(문단 서식 엔진).',
      },
      {
        id: 'page',
        title: '페이지',
        rows: [
          { label: '용지', value: `${docxLandscape ? '가로' : '세로'} · ${Math.round(docxPage.widthTwips / 56.7)}×${Math.round(docxPage.heightTwips / 56.7)} mm`, testId: 'context-page-size' },
          {
            label: '여백',
            value: docxMarginsNarrow
              ? '좁게 (1.27 cm)'
              : docxPage.margins.left === 1440 && docxPage.margins.right === 1440 && docxPage.margins.top === 1440 && docxPage.margins.bottom === 1440
                ? '보통 (2.54 cm)'
                : `${(docxPage.margins.top / 56.7).toFixed(1)} / ${(docxPage.margins.right / 56.7).toFixed(1)} / ${(docxPage.margins.bottom / 56.7).toFixed(1)} / ${(docxPage.margins.left / 56.7).toFixed(1)} cm`,
            testId: 'context-page-margins',
          },
        ],
        actions: [
          { id: 'orientation', label: docxLandscape ? '세로로' : '가로로', testId: 'context-orientation', onClick: docxToggleOrientation },
          { id: 'margins', label: docxMarginsNarrow ? '여백 보통' : '여백 좁게', testId: 'context-margins', onClick: docxToggleMargins },
        ],
      },
    ];
  }, [
    addSheetQuick,
    applyRangeStylePatch,
    clearSelection,
    deleteSheetQuick,
    docxAddParagraph,
    docxDeleteParagraph,
    docxInsertPageBreak,
    docxLandscape,
    docxMarginsNarrow,
    docxPage,
    docxParaState,
    docxParagraphFormat,
    docxTableAddRow,
    docxTableDeleteColumn,
    docxTableDeleteRow,
    docxTableInsertColumn,
    docxToggleMargins,
    docxToggleOrientation,
    duplicateSheetQuick,
    mergeSelection,
    officeDoc,
    officeGroup,
    pptxAddSlide,
    pptxAddTextBox,
    pptxDeleteSlide,
    pptxDuplicateSlide,
    pptxFillColor,
    pptxLineColor,
    pptxLineWidth,
    pptxMoveSlide,
    pptxShapeAction,
    pptxShapeFill,
    pptxShapeLine,
    pptxStartTextEdit,
    pptxTextFormat,
    pptxTextState,
    rangeFocus,
    rangeText,
    selectedCell,
    selectedDocxParagraph,
    selectedDocxTable,
    selectedPptxShape,
    selectedShapeId,
    sheet,
    slidePosition,
    slideTotal,
    unmergeSelection,
    workbook.sheets.length,
    xlsxStructureShift,
  ]);

  const commandContext = {
    sheets: workbook.sheets.map((item) => item.name),
    cell: cellAddress(selection.row, selection.column),
    range: rangeText,
  };

  const batchPanel = (
    <BatchPanel
      format={officeDoc === null ? 'xlsx' : officeDoc.kind}
      commands={commands}
      running={batchRunning}
      outcome={batchOutcome}
      onRun={runBatch}
      onClearResult={() => setBatchOutcome(null)}
    />
  );

  return (
    <div className="app" data-mode={mode}>
      <Header
        theme={theme}
        onToggleTheme={toggleTheme}
        sheetCount={workbook.sheets.length}
        formulaCount={formulas}
        fileName={closed ? '열린 문서 없음' : fileName}
        dirty={dirtyNow}
        saving={saving}
        saveError={saveAlert !== null}
        mode={mode}
        onToggleMode={requestModeToggle}
        onOpenMcp={() => setMcpOpen(true)}
        format={officeDoc === null ? 'xlsx' : officeDoc.kind}
        leftPanel={isMobile ? (pane === 'explorer' ? 'rail' : 'open') : panels.left}
        onToggleLeft={toggleLeftPanel}
        canUndo={!closed && historyState.canUndo}
        canRedo={!closed && historyState.canRedo}
        onUndo={() => void undoAction()}
        onRedo={() => void redoAction()}
        onNewWorkbook={newWorkbook}
        onNewPresentation={newPresentation}
        onNewDocument={newDocument}
        onOpen={() => void openViaDialog()}
        onSave={() => void saveActiveDocument()}
        onSaveAs={saveAsDocument}
        onClose={closeDocument}
        hasDocument={!closed}
        {...(officeDoc === null && !closed
          ? {
              onExportCsv: exportCsv,
              xlsxEdit: {
                onCut: () => xlsxEditApiRef.current?.cut(),
                onCopy: () => xlsxEditApiRef.current?.copy(),
                onPaste: () => xlsxEditApiRef.current?.paste(),
                onClear: () => xlsxEditApiRef.current?.clear(),
              },
            }
          : {})}
        {...(officeDoc === null
          ? {}
          : { metrics: `${officeDoc.kind.toUpperCase()} · ${officeDoc.groups().length}구역 · ${officeDoc
              .groups()
              .reduce((sum, group) => sum + group.runCount, 0)}런` })}
      />
      <Toolbar
        mode={mode}
        pane={pane}
        onPaneChange={setPane}
        rightPanel={developer ? (isMobile ? (pane === 'inspector' ? 'rail' : 'open') : panels.right) : 'none'}
        onToggleRight={toggleRightPanel}
        dirty={dirtyNow}
        {...(developer ? {} : { contextOpen: contextVisible, onToggleContext: toggleContext })}
        {...(docTools === undefined || closed ? {} : { docTools })}
        {...(officeDoc === null && !closed
          ? {
              structureMenu: (
                <StructureMenu
                  disabled={busy || sheet === undefined}
                  onRowInsert={() => xlsxStructureShift('rows', 'insert')}
                  onRowDelete={() => xlsxStructureShift('rows', 'delete')}
                  onColInsert={() => xlsxStructureShift('cols', 'insert')}
                  onColDelete={() => xlsxStructureShift('cols', 'delete')}
                />
              ),
            }
          : {})}
        zoom={zoom}
        fit={zoomFit}
        onZoomChange={(next) => {
          setZoomFit(false);
          setZoom(next);
        }}
        onToggleFit={() => setZoomFit((current) => !current)}
        onNewWorkbook={newWorkbook}
        onNewPresentation={newPresentation}
        onNewDocument={newDocument}
        onOpen={() => void openViaDialog()}
        onExportXlsx={exportXlsx}
        onExportCsv={exportCsv}
        onToggleCommands={() => setCommandOpen((open) => !open)}
        commandOpen={commandOpen}
        sheetName={officeDoc === null ? (sheet?.name ?? '—') : ''}
        busy={busy || closed}
        saveLabel={officeDoc === null ? '저장 .xlsx' : '저장'}
        format={officeDoc === null ? 'xlsx' : officeDoc.kind}
        onUndo={() => void undoAction()}
        onRedo={() => void redoAction()}
        canUndo={!closed && historyState.canUndo}
        canRedo={!closed && historyState.canRedo}
        historyLabel={historyLabel}
        historyTitle={historyTitle}
        {...(officeDoc === null || !developer
          ? {}
          : {
              transaction: {
                active: transaction !== null,
                canBegin: transaction === null,
                busy,
                onBegin: () => void beginTransaction(),
                onCommit: () => void finishTransaction(true),
                onAbort: () => void finishTransaction(false),
              },
            })}
        {...(officeDoc === null && !developer && !closed
          ? {
              rangeTools: (
                <RangeBar
                  compact
                  range={rangeText}
                  multi={rangeFocus !== null}
                  disabled={busy || sheet === undefined}
                  italic={selectedCell?.style?.italic === true}
                  underline={selectedCell?.style?.underline === true}
                  align={
                    selectedCell?.style?.align === 'center' ||
                    selectedCell?.style?.align === 'right' ||
                    selectedCell?.style?.align === 'left'
                      ? selectedCell.style.align
                      : null
                  }
                  onBold={() => applyRangeStylePatch({ bold: selectedCell?.style?.bold === true ? false : true })}
                  onItalic={() => applyRangeStylePatch({ italic: selectedCell?.style?.italic === true ? false : true })}
                  onUnderline={() => applyRangeStylePatch({ underline: selectedCell?.style?.underline === true ? false : true })}
                  onAlign={(value) => applyRangeStylePatch({ align: value })}
                  fontFamily={selectedCell?.style?.fontFamily ?? null}
                  fontSizePt={selectedCell?.style?.fontSizePt ?? null}
                  borderStyle={
                    (selectedCell?.style?.border?.top ??
                      selectedCell?.style?.border?.right ??
                      selectedCell?.style?.border?.bottom ??
                      selectedCell?.style?.border?.left ??
                      null) as BorderLineStyle | null
                  }
                  onFontFamily={(family) => applyRangeStylePatch({ fontFamily: family })}
                  onFontSize={(size) => applyRangeStylePatch({ fontSizePt: size })}
                  onBorder={(border) => applyRangeStylePatch({ border })}
                  onColor={() => applyRangeStylePatch({ color: '#8B6CE8' })}
                  onFill={(color) => applyRangeStylePatch({ fill: color })}
                  onNumFmt={(code) => applyRangeStylePatch({ numFmt: code })}
                  onMerge={mergeSelection}
                  onUnmerge={unmergeSelection}
                  onClear={clearSelection}
                />
              ),
            }
          : {})}
      />
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.pptx,.docx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.openxmlformats-officedocument.presentationml.presentation,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        hidden
        data-testid="file-input"
        onChange={(event) => {
          const file = event.target.files?.[0];
          event.target.value = '';
          if (file !== undefined) void openFile(file);
        }}
      />

      {officeDoc === null && developer && !closed ? (
        <RangeBar
          range={rangeText}
          multi={rangeFocus !== null}
          disabled={busy || sheet === undefined}
          italic={selectedCell?.style?.italic === true}
          underline={selectedCell?.style?.underline === true}
          align={
            selectedCell?.style?.align === 'center' ||
            selectedCell?.style?.align === 'right' ||
            selectedCell?.style?.align === 'left'
              ? selectedCell.style.align
              : null
          }
          onBold={() => applyRangeStylePatch({ bold: selectedCell?.style?.bold === true ? false : true })}
          onItalic={() => applyRangeStylePatch({ italic: selectedCell?.style?.italic === true ? false : true })}
          onUnderline={() => applyRangeStylePatch({ underline: selectedCell?.style?.underline === true ? false : true })}
          onAlign={(value) => applyRangeStylePatch({ align: value })}
          fontFamily={selectedCell?.style?.fontFamily ?? null}
          fontSizePt={selectedCell?.style?.fontSizePt ?? null}
          borderStyle={
            (selectedCell?.style?.border?.top ??
              selectedCell?.style?.border?.right ??
              selectedCell?.style?.border?.bottom ??
              selectedCell?.style?.border?.left ??
              null) as BorderLineStyle | null
          }
          onFontFamily={(family) => applyRangeStylePatch({ fontFamily: family })}
          onFontSize={(size) => applyRangeStylePatch({ fontSizePt: size })}
          onBorder={(border) => applyRangeStylePatch({ border })}
          onColor={() => applyRangeStylePatch({ color: '#8B6CE8' })}
          onFill={(color) => applyRangeStylePatch({ fill: color })}
          onNumFmt={(code) => applyRangeStylePatch({ numFmt: code })}
          onMerge={mergeSelection}
          onUnmerge={unmergeSelection}
          onClear={clearSelection}
        />
      ) : null}

      <div
        className="layout"
        data-pane={pane}
        data-testid="workbench-layout"
        data-format={officeDoc === null ? 'xlsx' : officeDoc.kind}
        data-mode={mode}
        data-left={isMobile ? 'drawer' : panels.left}
        data-right={developer ? (isMobile ? 'drawer' : panels.right) : contextVisible ? 'context' : 'none'}
        data-busy={busy ? 'true' : 'false'}
        aria-busy={busy}
        style={
          {
            '--explorer-w': `${paneWidths.explorer}px`,
            '--inspector-w': `${paneWidths.inspector}px`,
            '--left-w': isMobile || panels.left === 'rail' ? `${RAIL_WIDTH}px` : `${paneWidths.explorer}px`,
            '--left-grip': isMobile || panels.left === 'rail' ? '0px' : '5px',
            '--right-w': developer
              ? isMobile
                ? '0px'
                : panels.right === 'rail'
                  ? `${RAIL_WIDTH}px`
                  : `${paneWidths.inspector}px`
              : contextVisible && !closed && !isMobile
                ? '288px'
                : '0px',
            '--right-grip': developer && !isMobile && panels.right !== 'rail' ? '5px' : '0px',
          } as React.CSSProperties
        }
      >
        <Explorer
          tree={closed ? [] : tree}
          selectedId={selectedNode?.id ?? null}
          onSelect={onSelectNode}
          fileName={closed ? '문서 없음' : fileName}
          fileInfo={closed ? null : fileInfo}
          dirty={dirtyNow}
          format={officeDoc === null ? 'XLSX' : officeDoc.kind.toUpperCase()}
          activeSheetName={closed ? undefined : sheet?.name}
          mode={mode}
          outline={closed ? [] : outline}
          onOutlineSelect={onOutlineSelect}
          collapsed={!isMobile && panels.left === 'rail'}
          onCollapse={() => setPanels((current) => ({ ...current, left: 'rail' }))}
          onExpand={() => setPanels((current) => ({ ...current, left: 'open' }))}
          drawerOpen={isMobile && pane === 'explorer'}
          onCloseDrawer={closeDrawer}
          {...(hostRef === undefined ? {} : { hostRef })}
          {...(sheetActions === undefined || closed ? {} : { sheetActions })}
        />
        <div
          className="resizer resizer--left"
          role="separator"
          aria-orientation="vertical"
          aria-label="탐색기 크기 조절"
          data-testid="resizer-explorer"
          onPointerDown={startResize('explorer')}
          onDoubleClick={() => setPaneWidths((current) => ({ ...current, explorer: 232 }))}
          title="끌어서 크기 조절 · 더블클릭 초기화"
        />
        {closed ? (
          <div className="center">
            <section className="closed-view panel panel--preview" aria-label="열린 문서 없음" data-testid="closed-view">
              <div className="closed-view__card">
                <h2 className="closed-view__title">열린 문서가 없습니다</h2>
                <p className="closed-view__hint">
                  새 문서를 만들거나 저장된 파일을 열어 시작하세요.
                </p>
                <div className="closed-view__actions">
                  <button type="button" className="btn btn--primary" onClick={newWorkbook} data-testid="closed-new-xlsx">
                    새 스프레드시트
                  </button>
                  <button type="button" className="btn" onClick={newPresentation} data-testid="closed-new-pptx">
                    새 프레젠테이션
                  </button>
                  <button type="button" className="btn" onClick={newDocument} data-testid="closed-new-docx">
                    새 문서
                  </button>
                  <button type="button" className="btn" onClick={() => void openViaDialog()} data-testid="closed-open">
                    파일 열기…
                  </button>
                </div>
              </div>
            </section>
          </div>
        ) : officeDoc === null ? (
          <div className="center center--xlsx">
            <div className="view-mode-bar" data-testid="xlsx-view-mode-bar">
              <div className="view-mode-bar__tabs" role="tablist" aria-label="스프레드시트 보기 모드">
                <button
                  type="button"
                  role="tab"
                  className={`view-mode-bar__tab${xlsxViewMode === 'univer' ? ' view-mode-bar__tab--active' : ''}`}
                  aria-selected={xlsxViewMode === 'univer'}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => setXlsxViewMode('univer')}
                  data-testid="xlsx-view-mode-univer"
                >
                  Univer 캔버스
                </button>
                <button
                  type="button"
                  role="tab"
                  className={`view-mode-bar__tab${xlsxViewMode === 'grid' ? ' view-mode-bar__tab--active' : ''}`}
                  aria-selected={xlsxViewMode === 'grid'}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => setXlsxViewMode('grid')}
                  data-testid="xlsx-view-mode-grid"
                >
                  편집 그리드
                </button>
              </div>
              {desktop ? (
                <ExternalOfficeBar
                  kind="xlsx"
                  fileName={fileName}
                  getDocumentBytes={exportXlsxBytesForExternal}
                  onReloadBytes={openBytes}
                  onNotice={setNotice}
                />
              ) : null}
            </div>
            {xlsxViewMode === 'univer' ? (
              <Suspense
                fallback={
                  <div className="planb-viewer__status" role="status">
                    Univer 캔버스를 불러오는 중…
                  </div>
                }
              >
                <PlanBXlsxViewer
                  workbook={workbook}
                  fileName={fileName}
                  sheetIndex={sheetIndex}
                  onSwitchToGrid={() => setXlsxViewMode('grid')}
                />
              </Suspense>
            ) : (
              <Preview
                sheet={sheet}
                sheets={workbook.sheets}
                sheetIndex={sheetIndex}
                onSelectSheet={selectSheet}
                onAddSheet={addSheetQuick}
                selection={selection}
                range={range}
                onSelectCell={selectCell}
                zoom={zoom}
                editingValue={editingValue}
                onEditingChange={setEditText}
                onCommit={commitCell}
                onPasteMatrix={pasteXlsxMatrix}
                onClearRange={clearSelection}
                editApiRef={xlsxEditApiRef}
                onRowInsert={() => xlsxStructureShift('rows', 'insert')}
                onRowDelete={() => xlsxStructureShift('rows', 'delete')}
                onColInsert={() => xlsxStructureShift('cols', 'insert')}
                onColDelete={() => xlsxStructureShift('cols', 'delete')}
                unsupportedImages={xlsxDrawings?.unsupported ?? 0}
                {...(xlsxDrawings === null ? {} : { imageAnchors: xlsxDrawings.anchors, chartAnchors: xlsxDrawings.charts })}
                dragging={dragging}
                onDragOver={(event) => {
                  event.preventDefault();
                  setDragging(true);
                }}
                onDragLeave={() => setDragging(false)}
                onDrop={onDrop}
              />
            )}
          </div>
        ) : (
          <div className="center">
            <OfficeDocumentView
              doc={officeDoc}
              groupIndex={officeGroup}
              onSelectGroup={onSelectGroup}
              onEditRun={editOfficeRun}
              onOfficeOps={runOfficeOps}
              onOfficeBoundary={markOfficeBoundary}
              sourceBytes={officeSourceBytes}
              dirty={officeDirty}
              mode={mode}
              fit={zoomFit}
              selectedRunKey={selectedNode?.target?.format === 'docx' || selectedNode?.target?.format === 'pptx' ? selectedNode.id : null}
              zoom={zoom}
              slideSize={slideSize}
              selectedShapeId={selectedShapeId}
              onSelectShape={(shapeId) => {
                const slide = officeDoc.slides().find((candidate) => candidate.index === officeGroup);
                if (slide === undefined) return;
                setSelectedNode({
                  id: `pptx:slide:${officeGroup}:shape:${shapeId}`,
                  target: { format: 'pptx', kind: 'shape', index: officeGroup, shapeId },
                });
              }}
              onDrop={onDrop}
              dragging={dragging}
              onPendingDraftsChange={setOfficeDraftPending}
              flushDraftsRef={officeFlushRef}
              docxPage={docxPage}
              selectedBlock={docxBlock}
              onSelectBlock={setDocxBlock}
              pptxEditRequest={pptxEditRequest}
              serverRender={activeServerRender}
              onReloadBytes={openBytes}
              onNotice={setNotice}
              onDragOver={(event) => {
                event.preventDefault();
                setDragging(true);
              }}
              onDragLeave={() => setDragging(false)}
            />
            {developer ? (
              <ObjectTools
                target={selectedNode?.target ?? null}
                tools={objectTools}
                busy={busy}
                onRun={runObjectTool}
              />
            ) : null}
          </div>
        )}
        <div
          className="resizer resizer--right"
          role="separator"
          aria-orientation="vertical"
          aria-label="검사기 크기 조절"
          data-testid="resizer-inspector"
          onPointerDown={startResize('inspector')}
          onDoubleClick={() => setPaneWidths((current) => ({ ...current, inspector: 288 }))}
          title="끌어서 크기 조절 · 더블클릭 초기화"
        />
        {developer ? (
          <Inspector
            model={shownInspectorModel}
            engine={engineView}
            exportView={lastExport}
            gates={GATES_B3}
            extras={extras}
            collapsed={!isMobile && panels.right === 'rail'}
            onCollapse={() => setPanels((current) => ({ ...current, right: 'rail' }))}
            onExpand={() => setPanels((current) => ({ ...current, right: 'open' }))}
            drawerOpen={isMobile && pane === 'inspector'}
            onCloseDrawer={closeDrawer}
          />
        ) : contextVisible && !closed ? (
          <ContextPanel
            sections={contextSections}
            onClose={() => setContextOpen(false)}
            drawerOpen={isMobile && pane === 'context'}
            onCloseDrawer={closeDrawer}
          />
        ) : null}
      </div>

      {pane === 'preview' ? null : (
        <button
          type="button"
          className="drawer-backdrop"
          aria-label="패널 닫기"
          data-testid="drawer-backdrop"
          onClick={() => setPane('preview')}
        />
      )}

      {commandOpen && developer ? (
        <CommandPanel
          commands={commands}
          format={officeDoc === null ? 'xlsx' : officeDoc.kind}
          currentSheet={sheet?.name ?? ''}
          history={history}
          activeResultId={activeResultId}
          onSelectResult={setActiveResultId}
          onRun={runPanelCommand}
          onClear={() => {
            setHistory([]);
            setActiveResultId(null);
          }}
          busy={busy}
          context={commandContext}
          batchPanel={batchPanel}
        />
      ) : null}

      <StatusBar
        sheetName={closed ? '문서 없음' : officeDoc === null ? (sheet?.name ?? '—') : `${officeDoc.kind.toUpperCase()} 문서`}
        selection={selection}
        sheetIndex={closed ? 0 : officeDoc === null ? sheetIndex : officeGroup}
        sheetCount={closed ? 0 : officeDoc === null ? workbook.sheets.length : Math.max(1, officeDoc.groups().length)}
        unitLabel={officeDoc === null ? '시트' : officeDoc.kind === 'pptx' ? '슬라이드' : '구역'}
        showCell={officeDoc === null && !closed}
        zoomLabel={zoomFit && officeDoc !== null ? '맞춤' : `${zoom}%`}
        fileName={closed ? '열린 문서 없음' : fileName}
        dirty={dirtyNow}
        saving={saving}
        saveError={saveAlert !== null}
        notice={notice}
        mode={mode}
      />

      {saving ? (
        <span className="chip chip--accent" data-testid="saving-indicator" role="status">
          저장 중…
        </span>
      ) : null}

      {saveAlert === null ? null : (
        <SaveAlert
          message={saveAlert.message}
          retrying={saving}
          onRetry={() => void saveActiveDocument()}
          onDismiss={() => setSaveAlert(null)}
        />
      )}

      {modeGate === null ? null : (
        <TransactionModeDialog
          fileName={fileName}
          busy={busy}
          error={modeGate.error}
          onCommit={() => void resolveModeGate('commit')}
          onAbort={() => void resolveModeGate('abort')}
          onCancel={() => void resolveModeGate('cancel')}
        />
      )}

      {guard === null ? null : (
        <GuardDialog
          action={guard.action}
          fileName={fileName}
          saving={saving}
          error={guard.error}
          onSave={guardSave}
          onDiscard={guardDiscard}
          onCancel={guardCancel}
        />
      )}

      {mcpOpen ? (
        <Suspense fallback={null}>
          <McpPanel
            currentFile={mcpCurrentFile}
            onClose={() => setMcpOpen(false)}
          />
        </Suspense>
      ) : null}

      {dragging ? (
        <div className="dropzone" data-testid="dropzone" aria-hidden="true">
          <span>.xlsx · .pptx · .docx 파일을 놓으면 엽니다</span>
        </div>
      ) : null}
    </div>
  );
}
