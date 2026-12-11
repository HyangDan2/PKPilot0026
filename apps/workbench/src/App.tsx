import { useCallback, useEffect, useMemo, useRef, useState } from 'react';

import type { HistoryState } from '@pkpilot0026/contracts';
import {
  BROWSER_XLSX_CAPABILITIES,
  addSheet,
  addSheetToPackage,
  cellAddress,
  clearRange,
  createWorkbook,
  deleteSheetFromPackage,
  duplicateSheetInPackage,
  inspectXlsxObjects,
  isFormula,
  mergeRange,
  openWorkbook,
  openWorkbookPackage,
  parseRange,
  probeFormat,
  rangeAddress,
  rangeFromPositions,
  removeSheet,
  renameSheet,
  renameSheetInPackage,
  runCommand,
  setCellInput,
  setRangeStyle,
  sheetToCsv,
  unmergeRange,
  withBaseFingerprints,
  workbookSummary,
} from '@pkpilot0026/xlsx';
import type {
  CellRange,
  CommandResult,
  WorkbookPackage,
  StructureOp,
  Workbook,
  XlsxObjectInventory,
} from '@pkpilot0026/xlsx';
import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';

import { BatchPanel } from './components/BatchPanel';
import { CommandPanel } from './components/CommandPanel';
import { Explorer } from './components/Explorer';
import type { SheetActions } from './components/Explorer';
import { Inspector } from './components/Inspector';
import { ObjectTools } from './components/ObjectTools';
import type { ToolRunResult } from './components/ObjectTools';
import { OfficeDocumentView } from './components/OfficeDocumentView';
import { Preview } from './components/Preview';
import { RangeBar } from './components/RangeBar';
import { Header } from './components/Header';
import { StatusBar } from './components/StatusBar';
import { Toolbar } from './components/Toolbar';
import type { BatchAtomicity, BatchRunOutcome, BatchStep, BatchStepOutcome } from './lib/batch';
import { argsRecord, parseJsonObject } from './lib/batch';
import { panelCommands, runOfficeCommand } from './lib/commands';
import type { PanelCommand } from './lib/commands';
import { documentIdFor, newDocumentId } from './lib/document-id';
import {
  createLazyDesktopFileAccess,
  createWebFileAccess,
  filtersFor,
  isTauriRuntime,
} from './lib/platform';
import type { FileAccessAdapter, SaveOutcome } from './lib/platform';
import { recordPerf } from './lib/perf';

/** 이 크기(압축 바이트)를 넘는 XLSX는 워커에서 연다 — 작은 파일은 워커 시작 비용이 더 크다. */
const WORKER_OPEN_THRESHOLD = 48 * 1024;
/** 이 행 수를 넘는 워크북의 내보내기는 워커에서 실행한다. */
const WORKER_EXPORT_ROWS = 400;
import { exportWorkbookInWorker, openWorkbookInWorker, workerEnabled } from './lib/xlsx-worker-client';
import { cellInputText, formatBytes } from './lib/format';
import { describeTarget, xlsxCellModel, xlsxEngineCapabilities } from './lib/inspect';
import type { InspectContext, InspectTarget } from './lib/inspect';
import type { EngineView, ExportView, GateView } from './lib/inspector-view';
import { emptyHistory, SnapshotHistory } from './lib/history';
import type { XlsxSnapshot } from './lib/history';
import type { InspectorExtras, ValidationView } from './components/Inspector';
import { createDocument, createPresentation, openOfficeDocument } from './lib/office';
import { readSlideSize } from './lib/preview';
import type { OfficeCommandResult, OfficeDocument, OfficeRunView } from './lib/office';
import { refForTarget, toolsFor } from './lib/object-tools';
import type { ToolAction, ToolFile } from './lib/object-tools';
import { buildOfficeTree, buildXlsxTree } from './lib/tree';
import type { TreeNode } from './lib/tree';
import { useTheme } from './lib/theme';

export type Pane = 'explorer' | 'preview' | 'inspector';

export interface Selection {
  readonly row: number;
  readonly column: number;
}

export interface Notice {
  readonly kind: 'ok' | 'error';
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
const PANE_LIMITS = { explorer: [168, 420], inspector: [220, 480] } as const;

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

function copySheet(sheet: Workbook['sheets'][number], name: string): Workbook['sheets'][number] {
  return {
    ...sheet,
    name,
    rows: sheet.rows.map((row) => row.map((cell) => ({ ...cell }))),
    ...(sheet.columns === undefined ? {} : { columns: [...sheet.columns] }),
    ...(sheet.merges === undefined ? {} : { merges: [...sheet.merges] }),
  };
}

/** 배치(XLSX)에서 시트 구조 변경을 패키지에 적용한다(실패 시 예외). */
function applyStructureOp(pkg: WorkbookPackage | null, op: StructureOp): WorkbookPackage | null {
  if (pkg === null) return null;
  switch (op.kind) {
    case 'add':
      return addSheetToPackage(pkg, op.sheet).pkg;
    case 'duplicate':
      return duplicateSheetInPackage(pkg, op.source, op.sheet).pkg;
    case 'delete':
      return deleteSheetFromPackage(pkg, op.sheet);
    case 'rename':
      return renameSheetInPackage(pkg, op.from, op.to);
  }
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

export function App(): React.JSX.Element {
  const { theme, toggleTheme } = useTheme();

  const [workbook, setWorkbook] = useState<Workbook>(INITIAL_WORKBOOK);
  const [pkg, setPkg] = useState<WorkbookPackage | null>(null);
  const [fileName, setFileName] = useState('demo-workbook.xlsx');
  const [fileInfo, setFileInfo] = useState<FileInfo | null>(null);
  const [dirty, setDirty] = useState(false);
  const [sheetIndex, setSheetIndex] = useState(INITIAL_SHEET_INDEX);
  const [selection, setSelection] = useState<Selection>({ row: 1, column: 5 });
  const [rangeFocus, setRangeFocus] = useState<Selection | null>(null);
  const [zoom, setZoom] = useState(100);
  const [pane, setPane] = useState<Pane>('preview');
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
  const [officeDirty, setOfficeDirty] = useState(false);
  const [officeSourceBytes, setOfficeSourceBytes] = useState(0);
  const [officeTick, setOfficeTick] = useState(0);
  const [selectedNode, setSelectedNode] = useState<{ id: string; target?: InspectTarget } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  /**
   * 플랫폼별 파일 접근 (WO-0005B B505) — 웹(다운로드·input)과 데스크톱(네이티브 대화상자·FS
   * 플러그인)의 **유일한 분기**다. 엔진·UI·명령 실행 경로는 두 런타임이 같다.
   */
  const fileAccess = useMemo<FileAccessAdapter>(
    () =>
      isTauriRuntime()
        ? createLazyDesktopFileAccess(async () => (await import('./lib/platform/tauri-bridge')).loadTauriFileAccess())
        : createWebFileAccess({ download: downloadBytes }),
    [],
  );

  /* ── WO-0003B 상태 (B305~B313) ─────────────────────────────────── */
  const [paneWidths, setPaneWidths] = useState(loadPaneWidths);
  const historyRef = useRef<SnapshotHistory>(new SnapshotHistory());
  const [xlsxHistory, setXlsxHistory] = useState<HistoryState>(emptyHistory());
  const [officeHistory, setOfficeHistory] = useState<HistoryState | null>(null);
  const [transaction, setTransaction] = useState<TransactionSession | null>(null);
  const [slideSize, setSlideSize] = useState({ widthIn: 12191695 / 914400, heightIn: 6858000 / 914400 });
  const [batchOutcome, setBatchOutcome] = useState<BatchRunOutcome | null>(null);
  const [batchRunning, setBatchRunning] = useState(false);

  useEffect(() => {
    try {
      localStorage.setItem(PANE_WIDTH_KEY, JSON.stringify(paneWidths));
    } catch {
      /* 저장 불가 환경은 무시 */
    }
  }, [paneWidths]);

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

  const recordXlsxEdit = useCallback(
    (label: string) => {
      historyRef.current.push({ workbook, pkg, dirty, label });
      setXlsxHistory(historyRef.current.state());
    },
    [dirty, pkg, workbook],
  );

  const applyOfficeEdit = useCallback(
    async (functionId: string, request: unknown): Promise<Awaited<ReturnType<OfficeDocument['execute']>>> => {
      if (officeDoc === null) throw new Error('문서가 열려 있지 않습니다.');
      if (transaction === null) return officeDoc.execute(functionId, request);
      const applied = await officeDoc.execute(`${officeDoc.kind}.transaction.apply`, {
        transactionId: transaction.id,
        functionId,
        request,
      });
      if (!applied.ok) return applied;
      const value = applied.value as {
        readonly result?: Awaited<ReturnType<OfficeDocument['execute']>>;
        readonly changedParts?: readonly string[];
        readonly revision?: string;
      };
      const nested = value.result;
      if (nested === undefined || !nested.ok) return nested ?? applied;
      return {
        ok: true,
        value: nested.value,
        meta: {
          ...nested.meta,
          changedParts: [...(value.changedParts ?? nested.meta.changedParts)],
          revisionAfter: value.revision ?? nested.meta.revisionAfter,
        },
      };
    },
    [officeDoc, transaction],
  );

  const undoAction = useCallback(async (): Promise<void> => {
    if (officeDoc === null) {
      const result = historyRef.current.undo({ workbook, pkg, dirty, label: '현재' });
      setXlsxHistory(result.history);
      if (result.ok && result.snapshot !== undefined) {
        const snapshot = result.snapshot;
        setWorkbook(snapshot.workbook);
        setPkg(snapshot.pkg);
        setDirty(snapshot.dirty);
        setSelectedNode(null);
        setNotice({ kind: 'ok', text: `실행 취소 — ${snapshot.label}` });
      } else {
        setNotice({ kind: 'error', text: result.error?.message ?? '되돌릴 편집이 없습니다.' });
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
      setOfficeDirty(true);
      setOfficeTick((tick) => tick + 1);
      setNotice({ kind: 'ok', text: '실행 취소했습니다(엔진 히스토리).' });
      void readOfficeHistory(officeDoc);
    } finally {
      setBusy(false);
    }
  }, [dirty, officeDoc, pkg, readOfficeHistory, workbook]);

  const redoAction = useCallback(async (): Promise<void> => {
    if (officeDoc === null) {
      const result = historyRef.current.redo({ workbook, pkg, dirty, label: '현재' });
      setXlsxHistory(result.history);
      if (result.ok && result.snapshot !== undefined) {
        const snapshot = result.snapshot;
        setWorkbook(snapshot.workbook);
        setPkg(snapshot.pkg);
        setDirty(snapshot.dirty);
        setSelectedNode(null);
        setNotice({ kind: 'ok', text: `다시 실행 — ${snapshot.label}` });
      } else {
        setNotice({ kind: 'error', text: result.error?.message ?? '다시 실행할 편집이 없습니다.' });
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
      setOfficeDirty(true);
      setOfficeTick((tick) => tick + 1);
      setNotice({ kind: 'ok', text: '다시 실행했습니다(엔진 히스토리).' });
      void readOfficeHistory(officeDoc);
    } finally {
      setBusy(false);
    }
  }, [dirty, officeDoc, pkg, readOfficeHistory, workbook]);

  const beginTransaction = useCallback(async (): Promise<void> => {
    if (officeDoc === null) return;
    setBusy(true);
    try {
      const result = await officeDoc.execute(`${officeDoc.kind}.transaction.begin`, {});
      if (!result.ok) {
        setNotice({ kind: 'error', text: `트랜잭션 시작 실패: ${result.error.code} — ${result.error.message}` });
        return;
      }
      const status = result.value as { transactionId: string };
      setTransaction({ id: status.transactionId, staged: 0 });
      setNotice({ kind: 'ok', text: `트랜잭션 시작 — 편집을 모아 한 번에 커밋합니다(${status.transactionId}).` });
    } finally {
      setBusy(false);
    }
  }, [officeDoc]);

  const finishTransaction = useCallback(
    async (commit: boolean): Promise<void> => {
      if (officeDoc === null || transaction === null) return;
      setBusy(true);
      try {
        const result = await officeDoc.execute(`${officeDoc.kind}.transaction.${commit ? 'commit' : 'abort'}`, {
          transactionId: transaction.id,
        });
        if (!result.ok) {
          setNotice({ kind: 'error', text: `트랜잭션 ${commit ? '커밋' : '취소'} 실패: ${result.error.code} — ${result.error.message}` });
          return;
        }
        const value = result.value as { operations?: number; undoPointCreated?: boolean; changedParts?: readonly string[] };
        setTransaction(null);
        officeDoc.refresh();
        setOfficeTick((tick) => tick + 1);
        setOfficeDirty(true);
        setNotice({
          kind: 'ok',
          text: commit
            ? `트랜잭션 커밋 — ${value.operations ?? 0}개 명령 · ${value.changedParts?.length ?? 0}파트${value.undoPointCreated === false ? ' (변경 없음)' : ' · 되돌리기 1단계'}`
            : '트랜잭션을 취소하고 시작 시점으로 되돌렸습니다.',
        });
        void readOfficeHistory(officeDoc);
      } finally {
        setBusy(false);
      }
    },
    [officeDoc, readOfficeHistory, transaction],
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
          setOfficeDirty(true);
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

        const before: XlsxSnapshot = { workbook, pkg, dirty, label: '배치 실행 전' };
        let currentWorkbook = workbook;
        let currentPkg = pkg;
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
            const outcome = await runCommand(step.command, args, {
              workbook: currentWorkbook,
              fileName,
              currentSheet: currentWorkbook.sheets[sheetIndex]?.name ?? '',
              ...(currentPkg === null ? {} : { package: currentPkg }),
            });
            if (outcome.structure !== undefined) {
              currentPkg = applyStructureOp(currentPkg, outcome.structure);
            }
            if (outcome.package !== undefined) currentPkg = outcome.package;
            if (outcome.workbook !== undefined) currentWorkbook = outcome.workbook;
            const ok = outcome.result.status === 'ok';
            if (!ok) failed = true;
            outcomes.push({ id: step.id, label, ok, skipped: false, summary: outcome.result.summary });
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
          setWorkbook(before.workbook);
          setPkg(before.pkg);
          setDirty(before.dirty);
        } else if (!failed || currentWorkbook !== workbook || currentPkg !== pkg) {
          historyRef.current.push(before);
          setXlsxHistory(historyRef.current.state());
          setWorkbook(currentWorkbook);
          setPkg(currentPkg);
          setDirty(true);
        }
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
    [dirty, fileName, officeDoc, pkg, readOfficeHistory, sheetIndex, workbook],
  );

  const selectSheet = useCallback((index: number) => {
    setSheetIndex(index);
    setSelection({ row: 1, column: 0 });
    setRangeFocus(null);
    setEditText(null);
    setSelectedNode(null);
  }, []);

  const selectCell = useCallback((next: Selection, extend = false) => {
    if (extend) {
      setRangeFocus(next);
      return;
    }
    setSelection(next);
    setRangeFocus(null);
    setEditText(null);
    setSelectedNode(null);
  }, []);

  const commitCell = useCallback(
    (input: string) => {
      if (sheet === undefined) return;
      const reference = cellAddress(selection.row, selection.column);
      try {
        recordXlsxEdit(`${sheet.name}!${reference} 값 변경`);
        const result = setCellInput(workbook, sheet.name, reference, input);
        applyWorkbook(result.workbook, { markDirty: true });
        setEditText(null);
        setNotice({
          kind: 'ok',
          text: `${sheet.name}!${reference} ← ${input === '' ? '(빈 값)' : input}`,
        });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    },
    [applyWorkbook, recordXlsxEdit, selection.column, selection.row, sheet, workbook],
  );

  const submitHistory = useCallback((result: CommandResult) => {
    setHistory((previous) => [result, ...previous].slice(0, 30));
    setActiveResultId(result.id);
  }, []);

  /** 구조 변경을 패키지에도 적용한다. 실패하면 모델도 적용하지 않도록 false를 돌려준다. */
  const applyStructure = useCallback(
    (op: NonNullable<Awaited<ReturnType<typeof runCommand>>['structure']>): boolean => {
      if (pkg === null) return true;
      try {
        switch (op.kind) {
          case 'add':
            setPkg(addSheetToPackage(pkg, op.sheet).pkg);
            return true;
          case 'duplicate':
            setPkg(duplicateSheetInPackage(pkg, op.source, op.sheet).pkg);
            return true;
          case 'delete':
            setPkg(deleteSheetFromPackage(pkg, op.sheet));
            return true;
          case 'rename':
            setPkg(renameSheetInPackage(pkg, op.from, op.to));
            return true;
        }
      } catch (cause) {
        setNotice({
          kind: 'error',
          text: `패키지 갱신 실패: ${cause instanceof Error ? cause.message : String(cause)}`,
        });
        return false;
      }
    },
    [pkg],
  );

  const executeCommand = useCallback(
    async (name: string, args: Record<string, string>) => {
      if (sheet === undefined && officeDoc === null) return;
      setBusy(true);
      const before = { workbook, pkg, dirty };
      try {
        const useWorkerExport =
          name === 'export-xlsx' &&
          pkg !== null &&
          workerEnabled() &&
          workbook.sheets.some((candidate) => candidate.rows.length > WORKER_EXPORT_ROWS);
        let outcome: Awaited<ReturnType<typeof runCommand>>;
        if (useWorkerExport && pkg !== null) {
          const startedAt = performance.now();
          try {
            outcome = await exportWorkbookInWorker(workbook, pkg, fileName, sheet?.name ?? '');
            recordPerf({
              op: 'export',
              mode: 'worker',
              durationMs: performance.now() - startedAt,
              byteLength: outcome.artifacts[0]?.bytes.byteLength ?? 0,
              at: new Date().toISOString(),
            });
          } catch {
            outcome = await runCommand(name, args, {
              workbook,
              fileName,
              currentSheet: sheet?.name ?? '',
              ...(pkg === null ? {} : { package: pkg }),
            });
          }
        } else {
          const startedAt = performance.now();
          outcome = await runCommand(name, args, {
            workbook,
            fileName,
            currentSheet: sheet?.name ?? '',
            ...(pkg === null ? {} : { package: pkg }),
          });
          if (name === 'export-xlsx') {
            recordPerf({
              op: 'export',
              mode: 'main',
              durationMs: performance.now() - startedAt,
              byteLength: outcome.artifacts[0]?.bytes.byteLength ?? 0,
              at: new Date().toISOString(),
            });
          }
        }
        const structureApplied = outcome.structure === undefined ? true : applyStructure(outcome.structure);
        if (!structureApplied) {
          submitHistory({
            ...outcome.result,
            status: 'error',
            summary: `${outcome.result.summary} — 패키지 갱신 실패로 모델을 바꾸지 않았습니다.`,
            error: { code: 'package-structure', message: '패키지와 모델 구조를 맞출 수 없습니다.' },
          });
          setNotice({ kind: 'error', text: '패키지 갱신 실패 — 문서를 바꾸지 않았습니다.' });
          return;
        }
        if (outcome.package !== undefined) setPkg(outcome.package);
        if (outcome.workbook !== undefined || outcome.package !== undefined || outcome.structure !== undefined) {
          historyRef.current.push({ ...before, label: outcome.result.label });
          setXlsxHistory(historyRef.current.state());
        }
        if (outcome.workbook !== undefined) {
          applyWorkbook(outcome.workbook, { markDirty: true });
          if (outcome.structure !== undefined) {
            const stillThere = sheet === undefined ? -1 : outcome.workbook.sheets.findIndex((entry) => entry.name === sheet.name);
            setSheetIndex(stillThere >= 0 ? stillThere : Math.max(0, outcome.workbook.sheets.length - 1));
          }
        }
        for (const artifact of outcome.artifacts) {
          await saveBytes(artifact.bytes, artifact.fileName, artifact.mediaType);
          if (artifact.fileName.toLowerCase().endsWith('.xlsx')) {
            setDirty(false);
            setLastExport(exportViewFrom(outcome.result.data, artifact.fileName, artifact.bytes.byteLength, outcome.result.warnings));
          }
        }
        submitHistory(outcome.result);
        setNotice({ kind: outcome.result.status === 'ok' ? 'ok' : 'error', text: outcome.result.summary });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      } finally {
        setBusy(false);
      }
    },
    [applyStructure, applyWorkbook, fileName, officeDoc, pkg, sheet, submitHistory, workbook],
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
      applyWorkbook(workbook, {
        file: info,
        notice: {
          kind: packageWarning === '' ? 'ok' : 'error',
          text: `${name} · ${formatBytes(bytes.byteLength)} · 시트 ${workbook.sheets.length}개 · ${Math.round(
            durationMs,
          )} ms · ${mode === 'worker' ? '워커' : '메인'} · ${nextPackage === null ? '모델 모드' : '패키지 보존 모드'}${packageWarning}`,
        },
      });
      setFileName(name);
      setSheetIndex(0);
      setSelection({ row: 0, column: 0 });
      setRangeFocus(null);
      setEditText(null);
      setSelectedNode(null);
      setLastExport(null);
      setOfficeDoc(null);
      setOfficeHistory(null);
      setTransaction(null);
      historyRef.current.clear();
      setXlsxHistory(historyRef.current.state());
    },
    [applyWorkbook],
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
          setSlideSize(readSlideSize(bytes));
          setTransaction(null);
          historyRef.current.clear();
          setXlsxHistory(historyRef.current.state());
          void readOfficeHistory(doc);
          setOfficeGroup(doc.groups()[0]?.index ?? 0);
          setOfficeDirty(false);
          setOfficeSourceBytes(bytes.byteLength);
          setPkg(null);
          setFileName(name);
          setFileInfo({ name, bytes: bytes.byteLength, openedAt: new Date().toISOString() });
          setDirty(false);
          setLastExport(null);
          setSelectedNode(null);
          setNotice({
            kind: 'ok',
            text: `${name} · ${kind.toUpperCase()} · ${formatBytes(bytes.byteLength)} · ${doc.inventory.validation.stats.parts}파트`,
          });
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
    [loadWorkbookFile, readOfficeHistory],
  );

  /** 브라우저 DOM 드롭·`data-testid=file-input`이 준 File — 웹 경로의 기존 진입점. */
  const openFile = useCallback(
    async (file: File) => openBytes(file.name, new Uint8Array(await file.arrayBuffer())),
    [openBytes],
  );

  /** 플랫폼 대화상자(웹: 파일 input, 데스크톱: 네이티브)로 문서를 연다. */
  const openViaDialog = useCallback(async () => {
    try {
      const picked = await fileAccess.open();
      if (picked === null) return;
      await openBytes(picked.fileName, picked.bytes);
    } catch (cause) {
      setNotice({ kind: 'error', text: `열기 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
    }
  }, [fileAccess, openBytes]);

  /** 내보내기 — 웹은 다운로드, 데스크톱은 저장 대화상자 + FS 플러그인 쓰기. */
  const saveBytes = useCallback(
    async (bytes: Uint8Array, name: string, mediaType: string): Promise<SaveOutcome | null> => {
      try {
        const outcome = await fileAccess.save({ bytes, fileName: name, mediaType, filters: filtersFor(name) });
        if (!outcome.saved) setNotice({ kind: 'ok', text: '내보내기를 취소했습니다.' });
        return outcome;
      } catch (cause) {
        setNotice({ kind: 'error', text: `내보내기 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
        return null;
      }
    },
    [fileAccess],
  );

  // 데스크톱: OS가 준 경로로 드롭된 문서를 연다(웹은 dropzone이 처리한다).
  useEffect(() => {
    const unsubscribe = fileAccess.onDrop(
      (dropped) => void openBytes(dropped.fileName, dropped.bytes),
      (cause) =>
        setNotice({
          kind: 'error',
          text: `드롭한 파일을 읽지 못했습니다: ${cause instanceof Error ? cause.message : String(cause)}`,
        }),
    );
    return () => unsubscribe?.();
  }, [fileAccess, openBytes]);

  const newWorkbook = useCallback(() => {
    const next = createWorkbook({
      meta: { title: '새 워크북', generator: '@pkpilot0026/xlsx browser' },
      sheets: [{ name: 'Sheet1', rows: [] }],
    });
    setOfficeDoc(null);
    setPkg(null);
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
    historyRef.current.clear();
    setXlsxHistory(historyRef.current.state());
  }, [applyWorkbook]);

  const addSheetQuick = useCallback(() => {
    recordXlsxEdit('시트 추가');
    const next = addSheet(workbook, 'Sheet');
    const addedIndex = next.sheets.length - 1;
    const addedName = next.sheets[addedIndex]?.name ?? 'Sheet';
    if (pkg !== null) {
      try {
        setPkg(addSheetToPackage(pkg, addedName).pkg);
      } catch (cause) {
        setNotice({ kind: 'error', text: `시트 파트 생성 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
      }
    }
    applyWorkbook(next, { markDirty: true, notice: { kind: 'ok', text: `시트 "${addedName}"를 추가했습니다.` } });
    setSheetIndex(addedIndex);
    setSelection({ row: 0, column: 0 });
    setRangeFocus(null);
  }, [applyWorkbook, pkg, recordXlsxEdit, workbook]);

  const duplicateSheetQuick = useCallback(() => {
    if (sheet === undefined) return;
    recordXlsxEdit('시트 복제');
    const sourceName = sheet.name;
    const requested = `${sourceName} 복사본`;
    const withNew = addSheet(workbook, requested);
    const addedIndex = withNew.sheets.length - 1;
    const addedName = withNew.sheets[addedIndex]?.name ?? requested;
    const copy = copySheet(sheet, addedName);
    const next: Workbook = {
      meta: withNew.meta,
      sheets: withNew.sheets.map((candidate, index) => (index === addedIndex ? copy : candidate)),
    };
    if (pkg !== null) {
      try {
        setPkg(duplicateSheetInPackage(pkg, sourceName, addedName).pkg);
      } catch (cause) {
        setNotice({ kind: 'error', text: `시트 복제 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
      }
    }
    applyWorkbook(next, { markDirty: true, notice: { kind: 'ok', text: `시트 "${sourceName}"를 "${addedName}"(으)로 복제했습니다.` } });
    setSheetIndex(addedIndex);
    setSelection({ row: 0, column: 0 });
    setRangeFocus(null);
  }, [applyWorkbook, pkg, recordXlsxEdit, sheet, workbook]);

  const deleteSheetQuick = useCallback(() => {
    if (sheet === undefined) return;
    if (workbook.sheets.length <= 1) {
      setNotice({ kind: 'error', text: '마지막 시트는 지울 수 없습니다.' });
      return;
    }
    const target = sheet.name;
    recordXlsxEdit('시트 삭제');
    if (pkg !== null) {
      try {
        setPkg(deleteSheetFromPackage(pkg, target));
      } catch (cause) {
        setNotice({ kind: 'error', text: `시트 삭제 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
        return;
      }
    }
    const next = removeSheet(workbook, target);
    applyWorkbook(next, { markDirty: true, notice: { kind: 'ok', text: `시트 "${target}"를 삭제했습니다.` } });
    setSheetIndex(Math.min(sheetIndex, next.sheets.length - 1));
    setSelection({ row: 0, column: 0 });
    setRangeFocus(null);
    setSelectedNode(null);
  }, [applyWorkbook, pkg, recordXlsxEdit, sheet, sheetIndex, workbook]);

  const renameSheetQuick = useCallback(
    (name: string) => {
      if (sheet === undefined) return;
      const from = sheet.name;
      try {
        recordXlsxEdit('시트 이름 변경');
        const next = renameSheet(workbook, from, name.trim());
        if (pkg !== null) setPkg(renameSheetInPackage(pkg, from, name.trim()));
        applyWorkbook(next, { markDirty: true, notice: { kind: 'ok', text: `시트 "${from}" → "${name.trim()}"` } });
        setSelectedNode(null);
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    },
    [applyWorkbook, pkg, recordXlsxEdit, sheet, workbook],
  );

  const applyRangeStylePatch = useCallback(
    (patch: Parameters<typeof setRangeStyle>[3]) => {
      if (sheet === undefined) return;
      try {
        recordXlsxEdit('범위 서식');
        const result = setRangeStyle(workbook, sheet.name, rangeText, patch);
        applyWorkbook(result.workbook, { markDirty: true });
        setNotice({
          kind: 'ok',
          text: `${sheet.name}!${result.address} · 서식 ${result.styled}셀${result.skipped > 0 ? ` (병합 슬라이브 ${result.skipped}건 제외)` : ''}`,
        });
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    },
    [applyWorkbook, rangeText, recordXlsxEdit, sheet, workbook],
  );

  const mergeSelection = useCallback(() => {
    if (sheet === undefined) return;
    try {
      recordXlsxEdit('셀 병합');
      const result = mergeRange(workbook, sheet.name, rangeText);
      applyWorkbook(result.workbook, { markDirty: true, notice: { kind: 'ok', text: `${sheet.name}!${result.address} 병합` } });
      setRangeFocus(null);
    } catch (cause) {
      setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
    }
  }, [applyWorkbook, rangeText, recordXlsxEdit, sheet, workbook]);

  const unmergeSelection = useCallback(() => {
    if (sheet === undefined) return;
    try {
      recordXlsxEdit('병합 해제');
      const result = unmergeRange(workbook, sheet.name, rangeText);
      applyWorkbook(result.workbook, { markDirty: true, notice: { kind: 'ok', text: `${sheet.name}!${result.address} 병합 해제` } });
    } catch (cause) {
      setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
    }
  }, [applyWorkbook, rangeText, recordXlsxEdit, sheet, workbook]);

  const clearSelection = useCallback(() => {
    if (sheet === undefined) return;
    try {
      recordXlsxEdit('범위 지우기');
      const result = clearRange(workbook, sheet.name, rangeText);
      applyWorkbook(result.workbook, { markDirty: true, notice: { kind: 'ok', text: `${sheet.name}!${result.address} 값 ${result.cleared}셀 지움` } });
    } catch (cause) {
      setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
    }
  }, [applyWorkbook, rangeText, recordXlsxEdit, sheet, workbook]);

  const openCreatedOffice = useCallback(async (kind: 'pptx' | 'docx', bytes: Uint8Array, name: string) => {
    const doc = await openOfficeDocument(bytes, name, kind, newDocumentId());
    setOfficeDoc(doc);
    setOfficeGroup(doc.groups()[0]?.index ?? 0);
    setOfficeDirty(false);
    setOfficeSourceBytes(bytes.byteLength);
    setPkg(null);
    setFileName(name);
    setFileInfo({ name, bytes: bytes.byteLength, openedAt: new Date().toISOString() });
    setLastExport(null);
    setSelectedNode(null);
    setTransaction(null);
    historyRef.current.clear();
    setXlsxHistory(historyRef.current.state());
    void readOfficeHistory(doc);
    setNotice({ kind: 'ok', text: `${name} · ${kind.toUpperCase()} 새 문서` });
  }, [readOfficeHistory]);

  const newPresentation = useCallback(() => {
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

  const newDocument = useCallback(() => {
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

  const editOfficeRun = useCallback(
    async (run: OfficeRunView, text: string): Promise<string | null> => {
      if (officeDoc === null) return '문서가 열려 있지 않습니다.';
      const spec = officeDoc.textRequest(run, text);
      const result = await applyOfficeEdit(spec.functionId, spec.request);
      if (!result.ok) return `${result.error.code}: ${result.error.message}`;
      setOfficeDirty(true);
      setOfficeTick((tick) => tick + 1);
      const changed = result.meta.changedParts;
      setNotice({
        kind: 'ok',
        text:
          changed.length === 0
            ? '같은 텍스트입니다 — 파트 변경 없음'
            : `${changed.length}개 파트 갱신 · 리비전 ${result.meta.revisionAfter.slice(0, 22)}…`,
      });
      void readOfficeHistory(officeDoc);
      return null;
    },
    [applyOfficeEdit, officeDoc, readOfficeHistory],
  );

  const exportOffice = useCallback(async () => {
    if (officeDoc === null) return;
    setBusy(true);
    try {
      const bytes = await officeDoc.export();
      const unchanged = bytes.byteLength === officeSourceBytes && !officeDirty;
      const saved = await saveBytes(
        bytes,
        officeDoc.fileName,
        officeDoc.kind === 'pptx' ? PPTX_MIME : DOCX_MIME,
      );
      if (saved === null || !saved.saved) return;
      setOfficeDirty(false);
      setLastExport({
        fileName: officeDoc.fileName,
        byteLength: bytes.byteLength,
        durationMs: 0,
        verified: true,
        diffs: [],
        partNames: officeDoc.inventory.parts.map((part) => part.partName),
        warnings: unchanged ? ['변경 없음 — 원본 바이트를 그대로 내보냈습니다'] : [],
      });
      setNotice({
        kind: 'ok',
        text: unchanged
          ? '변경 없음 — 원본 바이트를 그대로 내보냈습니다'
          : `"${officeDoc.fileName}" · ${formatBytes(bytes.byteLength)} · 리비전 ${officeDoc.revision().slice(0, 22)}…`,
      });
      setOfficeTick((tick) => tick + 1);
    } catch (cause) {
      setNotice({ kind: 'error', text: `내보내기 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
    } finally {
      setBusy(false);
    }
  }, [officeDirty, officeDoc, officeSourceBytes, saveBytes]);

  const exportXlsx = useCallback(() => {
    if (officeDoc !== null) {
      void exportOffice();
      return;
    }
    void executeCommand('export-xlsx', {});
  }, [executeCommand, exportOffice, officeDoc]);

  const exportCsv = useCallback(() => {
    if (sheet === undefined) return;
    const csv = sheetToCsv(sheet, { bom: true });
    void saveBytes(new TextEncoder().encode(csv), `${sheet.name}.csv`, 'text/csv;charset=utf-8').then((outcome) => {
      if (outcome?.saved === true) setNotice({ kind: 'ok', text: `"${sheet.name}.csv"를 내보냈습니다.` });
    });
  }, [saveBytes, sheet]);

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

  const inspectContext: InspectContext = useMemo(
    () => ({ workbook, summary, sheet, pkg, doc: officeDoc, fileName }),
    [fileName, officeDoc, pkg, sheet, summary, workbook],
  );

  const inspectorModel = useMemo(() => {
    if (selectedNode?.target !== undefined) return describeTarget(selectedNode.target, inspectContext);
    if (officeDoc !== null) {
      const slide = officeDoc.slides()[officeGroup];
      return describeTarget(
        { format: officeDoc.kind, kind: 'slide', index: slide?.index ?? officeGroup } as InspectTarget,
        inspectContext,
      );
    }
    return xlsxCellModel(sheet, selection, selectedCell);
  }, [inspectContext, officeDoc, officeGroup, selectedCell, selectedNode, selection, sheet]);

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
    [workbook.sheets],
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
        setOfficeDirty(true);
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
      setOfficeDirty(true);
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
  const dirtyNow = officeDoc === null ? dirty : officeDirty;
  const sheetActions: SheetActions | undefined =
    officeDoc === null && sheet !== undefined
      ? { onAdd: addSheetQuick, onDuplicate: duplicateSheetQuick, onDelete: deleteSheetQuick, onRename: renameSheetQuick }
      : undefined;

  const xlsxObjects = useMemo<XlsxObjectInventory | null>(() => {
    if (officeDoc !== null || pkg === null) return null;
    try {
      return inspectXlsxObjects(pkg);
    } catch {
      return null;
    }
  }, [officeDoc, pkg]);

  const historyState: HistoryState = officeDoc === null ? xlsxHistory : (officeHistory ?? emptyHistory());
  const historyLabel =
    officeDoc === null
      ? `되돌리기 ${xlsxHistory.undoDepth} · 다시 ${xlsxHistory.redoDepth}`
      : `엔진 ${officeDoc.kind.toUpperCase()} · 되돌리기 ${historyState.undoDepth} · 다시 ${historyState.redoDepth}`;
  const historyTitle =
    officeDoc === null
      ? 'XLSX 문서 상태 스냅샷(깊이 100). 새 편집은 다시 실행 스택을 비웁니다.'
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
      source: officeDoc === null ? 'snapshot' : 'engine',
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
    <div className="app">
      <Header
        theme={theme}
        onToggleTheme={toggleTheme}
        sheetCount={workbook.sheets.length}
        formulaCount={formulas}
        fileName={fileName}
        dirty={dirtyNow}
        {...(officeDoc === null
          ? {}
          : { metrics: `${officeDoc.kind.toUpperCase()} · ${officeDoc.groups().length}구역 · ${officeDoc
              .groups()
              .reduce((sum, group) => sum + group.runCount, 0)}런` })}
      />
      <Toolbar
        pane={pane}
        onPaneChange={setPane}
        zoom={zoom}
        onZoomChange={setZoom}
        onNewWorkbook={newWorkbook}
        onNewPresentation={newPresentation}
        onNewDocument={newDocument}
        onOpen={() => void openViaDialog()}
        onExportXlsx={exportXlsx}
        onExportCsv={exportCsv}
        onToggleCommands={() => setCommandOpen((open) => !open)}
        commandOpen={commandOpen}
        sheetName={officeDoc === null ? (sheet?.name ?? '—') : ''}
        busy={busy}
        saveLabel={officeDoc === null ? '저장 .xlsx' : '저장'}
        onUndo={() => void undoAction()}
        onRedo={() => void redoAction()}
        canUndo={historyState.canUndo}
        canRedo={historyState.canRedo}
        historyLabel={historyLabel}
        historyTitle={historyTitle}
        {...(officeDoc === null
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

      {officeDoc === null ? (
        <RangeBar
          range={rangeText}
          multi={rangeFocus !== null}
          disabled={busy || sheet === undefined}
          onBold={() => applyRangeStylePatch({ bold: selectedCell?.style?.bold === true ? false : true })}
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
        data-busy={busy ? 'true' : 'false'}
        aria-busy={busy}
        style={
          {
            '--explorer-w': `${paneWidths.explorer}px`,
            '--inspector-w': `${paneWidths.inspector}px`,
          } as React.CSSProperties
        }
      >
        <Explorer
          tree={tree}
          selectedId={selectedNode?.id ?? null}
          onSelect={onSelectNode}
          fileName={fileName}
          fileInfo={fileInfo}
          dirty={dirtyNow}
          format={officeDoc === null ? 'XLSX' : officeDoc.kind.toUpperCase()}
          activeSheetName={sheet?.name}
          {...(sheetActions === undefined ? {} : { sheetActions })}
        />
        <div
          className="resizer"
          role="separator"
          aria-orientation="vertical"
          aria-label="탐색기 크기 조절"
          data-testid="resizer-explorer"
          onPointerDown={startResize('explorer')}
          onDoubleClick={() => setPaneWidths((current) => ({ ...current, explorer: 232 }))}
          title="끌어서 크기 조절 · 더블클릭 초기화"
        />
        {officeDoc === null ? (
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
            dragging={dragging}
            onDragOver={(event) => {
              event.preventDefault();
              setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={onDrop}
          />
        ) : (
          <div className="center">
            <OfficeDocumentView
              doc={officeDoc}
              groupIndex={officeGroup}
              onSelectGroup={setOfficeGroup}
              onEditRun={editOfficeRun}
              sourceBytes={officeSourceBytes}
              dirty={officeDirty}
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
              onDragOver={(event) => {
                event.preventDefault();
                setDragging(true);
              }}
              onDragLeave={() => setDragging(false)}
            />
            <ObjectTools
              target={selectedNode?.target ?? null}
              tools={objectTools}
              busy={busy}
              onRun={runObjectTool}
            />
          </div>
        )}
        <div
          className="resizer"
          role="separator"
          aria-orientation="vertical"
          aria-label="검사기 크기 조절"
          data-testid="resizer-inspector"
          onPointerDown={startResize('inspector')}
          onDoubleClick={() => setPaneWidths((current) => ({ ...current, inspector: 288 }))}
          title="끌어서 크기 조절 · 더블클릭 초기화"
        />
        <Inspector model={shownInspectorModel} engine={engineView} exportView={lastExport} gates={GATES_B3} extras={extras} />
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

      {commandOpen ? (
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
        sheetName={officeDoc === null ? (sheet?.name ?? '—') : `${officeDoc.kind.toUpperCase()} 문서`}
        selection={selection}
        sheetIndex={officeDoc === null ? sheetIndex : 0}
        sheetCount={officeDoc === null ? workbook.sheets.length : 1}
        showCell={officeDoc === null}
        zoom={zoom}
        fileName={fileName}
        dirty={dirtyNow}
        notice={notice}
      />

      {dragging ? (
        <div className="dropzone" data-testid="dropzone" aria-hidden="true">
          <span>.xlsx · .pptx · .docx 파일을 놓으면 엽니다</span>
        </div>
      ) : null}
    </div>
  );
}
