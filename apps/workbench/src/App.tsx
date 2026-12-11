import { useCallback, useEffect, useMemo, useRef, useState } from 'react';

import {
  BROWSER_XLSX_CAPABILITIES,
  addSheet,
  addSheetToPackage,
  cellAddress,
  clearRange,
  createWorkbook,
  deleteSheetFromPackage,
  duplicateSheetInPackage,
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
  Workbook,
} from '@pkpilot0026/xlsx';
import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';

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
import { panelCommands, runOfficeCommand } from './lib/commands';
import type { PanelCommand } from './lib/commands';
import { documentIdFor, newDocumentId } from './lib/document-id';
import { cellInputText, formatBytes } from './lib/format';
import { describeTarget, xlsxCellModel, xlsxEngineCapabilities } from './lib/inspect';
import type { InspectContext, InspectTarget } from './lib/inspect';
import type { EngineView, ExportView, GateView } from './lib/inspector-view';
import { createDocument, createPresentation, openOfficeDocument } from './lib/office';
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

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** 첫 화면 문서 — fixture와 같은 모델(수식·서식·병합·틀 고정 포함). */
const INITIAL_WORKBOOK: Workbook = createDemoWorkbook();
const INITIAL_SHEET_INDEX = Math.max(
  0,
  INITIAL_WORKBOOK.sheets.findIndex((sheet) => sheet.name === '매출 요약'),
);

const GATES_B2: readonly GateView[] = [
  { id: 'B201', label: '범위 읽기/쓰기', state: 'PASS' },
  { id: 'B202', label: '시트 추가/삭제/복제', state: 'PASS' },
  { id: 'B203', label: '셀 서식·표시 형식', state: 'PASS' },
  { id: 'B204', label: '수식·병합 제어', state: 'PASS' },
  { id: 'B205', label: 'Workbook/Document 탐색기', state: 'PASS' },
  { id: 'B206', label: '공통 객체 검사기', state: 'PASS' },
  { id: 'B207', label: '형식 인식 명령 패널', state: 'PASS' },
  { id: 'B208', label: 'DOCX 엔진 통합 (WO-0002A)', state: 'PASS' },
  { id: 'B209', label: 'Undo/Redo UI 준비 · Transaction 대기', state: 'BLOCKED' },
  { id: 'B210', label: 'Gate B2 검증·배포', state: 'PASS' },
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
    [applyWorkbook, selection.column, selection.row, sheet, workbook],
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
      try {
        const outcome = await runCommand(name, args, {
          workbook,
          fileName,
          currentSheet: sheet?.name ?? '',
          ...(pkg === null ? {} : { package: pkg }),
        });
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
        if (outcome.workbook !== undefined) {
          applyWorkbook(outcome.workbook, { markDirty: true });
          if (outcome.structure !== undefined) {
            const stillThere = sheet === undefined ? -1 : outcome.workbook.sheets.findIndex((entry) => entry.name === sheet.name);
            setSheetIndex(stillThere >= 0 ? stillThere : Math.max(0, outcome.workbook.sheets.length - 1));
          }
        }
        for (const artifact of outcome.artifacts) {
          downloadBytes(artifact.bytes, artifact.fileName, artifact.mediaType);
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
      const opened = await openWorkbook(bytes, name);
      let nextPackage: WorkbookPackage | null = null;
      let packageWarning = '';
      try {
        nextPackage = withBaseFingerprints(openWorkbookPackage(bytes, name), opened.workbook);
      } catch (cause) {
        packageWarning = ` · 패키지 증분 저장 불가(${cause instanceof Error ? cause.message : String(cause)}) — 전체 재작성으로 저장`;
      }
      const info: FileInfo = { name, bytes: bytes.byteLength, openedAt: new Date().toISOString() };
      setPkg(nextPackage);
      applyWorkbook(opened.workbook, {
        file: info,
        notice: {
          kind: packageWarning === '' ? 'ok' : 'error',
          text: `${name} · ${formatBytes(bytes.byteLength)} · 시트 ${opened.workbook.sheets.length}개 · ${Math.round(
            opened.durationMs,
          )} ms · ${nextPackage === null ? '모델 모드' : '패키지 보존 모드'}${packageWarning}`,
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
    },
    [applyWorkbook],
  );

  const openFile = useCallback(
    async (file: File) => {
      setBusy(true);
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const probe = probeFormat(bytes, file.name);

        if (probe.format === 'pptx' || probe.format === 'docx') {
          const kind = probe.format;
          const doc = await openOfficeDocument(bytes, file.name, kind, documentIdFor(file.name, bytes));
          setOfficeDoc(doc);
          setOfficeGroup(doc.groups()[0]?.index ?? 0);
          setOfficeDirty(false);
          setOfficeSourceBytes(bytes.byteLength);
          setPkg(null);
          setFileName(file.name);
          setFileInfo({ name: file.name, bytes: bytes.byteLength, openedAt: new Date().toISOString() });
          setDirty(false);
          setLastExport(null);
          setSelectedNode(null);
          setNotice({
            kind: 'ok',
            text: `${file.name} · ${kind.toUpperCase()} · ${formatBytes(bytes.byteLength)} · ${doc.inventory.validation.stats.parts}파트`,
          });
          return;
        }

        await loadWorkbookFile(bytes, file.name);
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
    [loadWorkbookFile],
  );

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
  }, [applyWorkbook]);

  const addSheetQuick = useCallback(() => {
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
  }, [applyWorkbook, pkg, workbook]);

  const duplicateSheetQuick = useCallback(() => {
    if (sheet === undefined) return;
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
  }, [applyWorkbook, pkg, sheet, workbook]);

  const deleteSheetQuick = useCallback(() => {
    if (sheet === undefined) return;
    if (workbook.sheets.length <= 1) {
      setNotice({ kind: 'error', text: '마지막 시트는 지울 수 없습니다.' });
      return;
    }
    const target = sheet.name;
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
  }, [applyWorkbook, pkg, sheet, sheetIndex, workbook]);

  const renameSheetQuick = useCallback(
    (name: string) => {
      if (sheet === undefined) return;
      const from = sheet.name;
      try {
        const next = renameSheet(workbook, from, name.trim());
        if (pkg !== null) setPkg(renameSheetInPackage(pkg, from, name.trim()));
        applyWorkbook(next, { markDirty: true, notice: { kind: 'ok', text: `시트 "${from}" → "${name.trim()}"` } });
        setSelectedNode(null);
      } catch (cause) {
        setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
      }
    },
    [applyWorkbook, pkg, sheet, workbook],
  );

  const applyRangeStylePatch = useCallback(
    (patch: Parameters<typeof setRangeStyle>[3]) => {
      if (sheet === undefined) return;
      try {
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
    [applyWorkbook, rangeText, sheet, workbook],
  );

  const mergeSelection = useCallback(() => {
    if (sheet === undefined) return;
    try {
      const result = mergeRange(workbook, sheet.name, rangeText);
      applyWorkbook(result.workbook, { markDirty: true, notice: { kind: 'ok', text: `${sheet.name}!${result.address} 병합` } });
      setRangeFocus(null);
    } catch (cause) {
      setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
    }
  }, [applyWorkbook, rangeText, sheet, workbook]);

  const unmergeSelection = useCallback(() => {
    if (sheet === undefined) return;
    try {
      const result = unmergeRange(workbook, sheet.name, rangeText);
      applyWorkbook(result.workbook, { markDirty: true, notice: { kind: 'ok', text: `${sheet.name}!${result.address} 병합 해제` } });
    } catch (cause) {
      setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
    }
  }, [applyWorkbook, rangeText, sheet, workbook]);

  const clearSelection = useCallback(() => {
    if (sheet === undefined) return;
    try {
      const result = clearRange(workbook, sheet.name, rangeText);
      applyWorkbook(result.workbook, { markDirty: true, notice: { kind: 'ok', text: `${sheet.name}!${result.address} 값 ${result.cleared}셀 지움` } });
    } catch (cause) {
      setNotice({ kind: 'error', text: cause instanceof Error ? cause.message : String(cause) });
    }
  }, [applyWorkbook, rangeText, sheet, workbook]);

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
    setNotice({ kind: 'ok', text: `${name} · ${kind.toUpperCase()} 새 문서` });
  }, []);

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
      const result = await officeDoc.setText(run, text);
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
      return null;
    },
    [officeDoc],
  );

  const exportOffice = useCallback(async () => {
    if (officeDoc === null) return;
    setBusy(true);
    try {
      const bytes = await officeDoc.export();
      const unchanged = bytes.byteLength === officeSourceBytes && !officeDirty;
      downloadBytes(
        bytes,
        officeDoc.fileName,
        officeDoc.kind === 'pptx' ? PPTX_MIME : DOCX_MIME,
      );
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
  }, [officeDirty, officeDoc, officeSourceBytes]);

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
    downloadBytes(new TextEncoder().encode(csv), `${sheet.name}.csv`, 'text/csv;charset=utf-8');
    setNotice({ kind: 'ok', text: `"${sheet.name}.csv"를 내보냈습니다.` });
  }, [sheet]);

  const onDrop = useCallback(
    (event: React.DragEvent<HTMLElement>) => {
      event.preventDefault();
      setDragging(false);
      const file = event.dataTransfer.files?.[0];
      if (file === undefined) return;
      void openFile(file);
    },
    [openFile],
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
    [commands, executeCommand, officeDoc, submitHistory],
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
      const result = await officeDoc.execute(action.functionId, request);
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
      return {
        ok: true,
        summary: `${action.label} · 파트 ${result.meta.changedParts.length}개 갱신`,
        data: { value: result.value, changedParts: result.meta.changedParts, unsupported: result.meta.unsupported },
      };
    },
    [officeDoc, officeGroup, selectedNode],
  );

  const editingValue = editText ?? cellInputText(selectedCell);
  const dirtyNow = officeDoc === null ? dirty : officeDirty;
  const sheetActions: SheetActions | undefined =
    officeDoc === null && sheet !== undefined
      ? { onAdd: addSheetQuick, onDuplicate: duplicateSheetQuick, onDelete: deleteSheetQuick, onRename: renameSheetQuick }
      : undefined;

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
        onOpen={() => fileInputRef.current?.click()}
        onExportXlsx={exportXlsx}
        onExportCsv={exportCsv}
        onToggleCommands={() => setCommandOpen((open) => !open)}
        commandOpen={commandOpen}
        sheetName={officeDoc === null ? (sheet?.name ?? '—') : ''}
        busy={busy}
        saveLabel={officeDoc === null ? '저장 .xlsx' : '저장'}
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

      <div className="layout" data-pane={pane} data-testid="workbench-layout" data-format={officeDoc === null ? 'xlsx' : officeDoc.kind}>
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
        <Inspector model={shownInspectorModel} engine={engineView} exportView={lastExport} gates={GATES_B2} />
      </div>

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
