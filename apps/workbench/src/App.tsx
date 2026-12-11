import { useCallback, useEffect, useMemo, useRef, useState } from 'react';

import {
  COMMAND_SPECS,
  addSheet,
  cellAddress,
  createWorkbook,
  isFormula,
  openWorkbook,
  probeFormat,
  runCommand,
  setCellInput,
  sheetToCsv,
  sheetNames,
  workbookSummary,
} from '@pkpilot0026/xlsx';
import type { CommandResult, ExportReport, Workbook } from '@pkpilot0026/xlsx';
import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';

import { CommandPanel } from './components/CommandPanel';
import { Explorer } from './components/Explorer';
import { OfficeDocumentView } from './components/OfficeDocumentView';
import { Header } from './components/Header';
import { Inspector } from './components/Inspector';
import { Preview } from './components/Preview';
import { StatusBar } from './components/StatusBar';
import { Toolbar } from './components/Toolbar';
import { documentIdFor, newDocumentId } from './lib/document-id';
import { cellInputText, formatBytes } from './lib/format';
import { createDocument, createPresentation, openOfficeDocument } from './lib/office';
import type { OfficeDocument, OfficeRunView } from './lib/office';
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

/** 첫 화면 문서 — fixture와 같은 모델(수식·서식·병합·틀 고정 포함). */
const INITIAL_WORKBOOK: Workbook = createDemoWorkbook();
const INITIAL_SHEET_INDEX = Math.max(
  0,
  INITIAL_WORKBOOK.sheets.findIndex((sheet) => sheet.name === '매출 요약'),
);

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

const FALLBACK_PROBE: ExportReport['probe'] = {
  format: 'xlsx',
  extension: 'xlsx',
  extensionMatches: true,
  isZip: true,
  hasContentTypes: true,
  mainPart: 'xl/workbook.xml',
  contentType: null,
  reason: '',
};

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

export function App(): React.JSX.Element {
  const { theme, toggleTheme } = useTheme();

  const [workbook, setWorkbook] = useState<Workbook>(INITIAL_WORKBOOK);
  const [fileName, setFileName] = useState('demo-workbook.xlsx');
  const [fileInfo, setFileInfo] = useState<FileInfo | null>(null);
  const [dirty, setDirty] = useState(false);
  const [sheetIndex, setSheetIndex] = useState(INITIAL_SHEET_INDEX);
  const [selection, setSelection] = useState<Selection>({ row: 1, column: 5 });
  const [zoom, setZoom] = useState(100);
  const [pane, setPane] = useState<Pane>('preview');
  const [editText, setEditText] = useState<string | null>(null);
  const [history, setHistory] = useState<CommandResult[]>([]);
  const [activeResultId, setActiveResultId] = useState<string | null>(null);
  const [lastExport, setLastExport] = useState<ExportReport | null>(null);
  const [notice, setNotice] = useState<Notice | null>(null);
  const [commandOpen, setCommandOpen] = useState(false);
  const [dragging, setDragging] = useState(false);
  const [busy, setBusy] = useState(false);
  const [officeDoc, setOfficeDoc] = useState<OfficeDocument | null>(null);
  const [officeGroup, setOfficeGroup] = useState(0);
  const [officeDirty, setOfficeDirty] = useState(false);
  const [officeSourceBytes, setOfficeSourceBytes] = useState(0);
  const [, setOfficeTick] = useState(0);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const sheet = workbook.sheets[sheetIndex] ?? workbook.sheets[0];
  const summary = useMemo(() => workbookSummary(workbook), [workbook]);
  const formulas = useMemo(() => countFormulas(workbook), [workbook]);
  const selectedCell = sheet === undefined ? undefined : sheet.rows[selection.row]?.[selection.column];

  useEffect(() => {
    if (sheetIndex >= workbook.sheets.length) setSheetIndex(Math.max(0, workbook.sheets.length - 1));
  }, [sheetIndex, workbook.sheets.length]);

  // 상태바 알림은 6초 뒤 지운다(오류는 조금 더 오래 남긴다).
  useEffect(() => {
    if (notice === null) return;
    const timer = setTimeout(() => setNotice(null), notice.kind === 'error' ? 12_000 : 6_000);
    return () => clearTimeout(timer);
  }, [notice]);

  const applyWorkbook = useCallback((next: Workbook, options: { markDirty?: boolean; file?: FileInfo; notice?: Notice } = {}) => {
    setWorkbook(next);
    if (options.file !== undefined) setFileInfo(options.file);
    if (options.markDirty === true) setDirty(true);
    if (options.file !== undefined) setDirty(false);
    if (options.notice !== undefined) setNotice(options.notice);
  }, []);

  const selectSheet = useCallback((index: number) => {
    setSheetIndex(index);
    setSelection({ row: 1, column: 0 });
    setEditText(null);
  }, []);

  const selectCell = useCallback((next: Selection) => {
    setSelection(next);
    setEditText(null);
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

  const executeCommand = useCallback(
    async (name: string, args: Record<string, string>) => {
      if (sheet === undefined) return;
      setBusy(true);
      try {
        const outcome = await runCommand(name, args, {
          workbook,
          fileName,
          currentSheet: sheet.name,
        });
        if (outcome.workbook !== undefined) {
          applyWorkbook(outcome.workbook, { markDirty: true });
        }
        for (const artifact of outcome.artifacts) {
          downloadBytes(artifact.bytes, artifact.fileName, artifact.mediaType);
          if (artifact.fileName.toLowerCase().endsWith('.xlsx')) {
            setDirty(false);
            const data = outcome.result.data as {
              readonly byteLength?: number;
              readonly durationMs?: number;
              readonly verified?: boolean;
              readonly diffs?: ExportReport['diffs'];
              readonly partNames?: string[];
              readonly sharedStrings?: number;
              readonly styleXfs?: number;
              readonly summary?: ExportReport['summary'];
              readonly probe?: ExportReport['probe'];
            };
            setLastExport({
              fileName: artifact.fileName,
              bytes: artifact.bytes,
              byteLength: data.byteLength ?? artifact.bytes.byteLength,
              durationMs: data.durationMs ?? 0,
              probe: data.probe ?? FALLBACK_PROBE,
              summary: data.summary ?? summary,
              diffs: data.diffs ?? [],
              verified: data.verified === true,
              warnings: outcome.result.warnings,
              partNames: data.partNames ?? [],
              sharedStrings: data.sharedStrings ?? 0,
              styles: data.styleXfs ?? 0,
            });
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
    [applyWorkbook, fileName, sheet, submitHistory, summary, workbook],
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
          setFileName(file.name);
          setFileInfo({ name: file.name, bytes: bytes.byteLength, openedAt: new Date().toISOString() });
          setDirty(false);
          setLastExport(null);
          setNotice({
            kind: 'ok',
            text: `${file.name} · ${kind.toUpperCase()} · ${formatBytes(bytes.byteLength)} · ${
              doc.inventory.validation.stats.parts
            }파트`,
          });
          return;
        }

        const opened = await openWorkbook(bytes, file.name);
        const info: FileInfo = {
          name: file.name,
          bytes: bytes.byteLength,
          openedAt: new Date().toISOString(),
        };
        applyWorkbook(opened.workbook, {
          file: info,
          notice: {
            kind: 'ok',
            text: `${file.name} · ${formatBytes(bytes.byteLength)} · 시트 ${opened.workbook.sheets.length}개 · ${Math.round(
              opened.durationMs,
            )} ms`,
          },
        });
        setFileName(file.name);
        setSheetIndex(0);
        setSelection({ row: 0, column: 0 });
        setEditText(null);
        setLastExport(null);
        setOfficeDoc(null);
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
    [applyWorkbook],
  );

  const newWorkbook = useCallback(() => {
    const next = createWorkbook({
      meta: { title: '새 워크북', generator: '@pkpilot0026/xlsx browser' },
      sheets: [{ name: 'Sheet1', rows: [] }],
    });
    setOfficeDoc(null);
    applyWorkbook(next, { notice: { kind: 'ok', text: '빈 워크북을 만들었습니다.' } });
    setFileName('새-워크북.xlsx');
    setFileInfo(null);
    setSheetIndex(0);
    setSelection({ row: 0, column: 0 });
    setEditText(null);
    setLastExport(null);
    setDirty(true);
  }, [applyWorkbook]);

  const addSheetQuick = useCallback(() => {
    if (sheet === undefined) return;
    const next = addSheet(workbook, 'Sheet');
    const added = sheetNames(next)[next.sheets.length - 1] ?? 'Sheet';
    applyWorkbook(next, { markDirty: true, notice: { kind: 'ok', text: `시트 "${added}"를 추가했습니다.` } });
    setSheetIndex(next.sheets.length - 1);
    setSelection({ row: 0, column: 0 });
  }, [applyWorkbook, sheet, workbook]);

  const openCreatedOffice = useCallback(async (kind: 'pptx' | 'docx', bytes: Uint8Array, name: string) => {
    const doc = await openOfficeDocument(bytes, name, kind, newDocumentId());
    setOfficeDoc(doc);
    setOfficeGroup(doc.groups()[0]?.index ?? 0);
    setOfficeDirty(false);
    setOfficeSourceBytes(bytes.byteLength);
    setFileName(name);
    setFileInfo({ name, bytes: bytes.byteLength, openedAt: new Date().toISOString() });
    setLastExport(null);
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
        officeDoc.kind === 'pptx'
          ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
          : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      );
      setOfficeDirty(false);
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

  const editingValue = editText ?? cellInputText(selectedCell);

  return (
    <div className="app">
      <Header
        theme={theme}
        onToggleTheme={toggleTheme}
        sheetCount={workbook.sheets.length}
        formulaCount={formulas}
        fileName={fileName}
        dirty={officeDoc === null ? dirty : officeDirty}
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
      <div className="layout" data-pane={pane} data-testid="workbench-layout">
        <Explorer
          workbook={workbook}
          sheetIndex={sheetIndex}
          onSelectSheet={selectSheet}
          onAddSheet={addSheetQuick}
          fileName={fileName}
          fileInfo={fileInfo}
          dirty={dirty}
        />
        <Preview
          sheet={sheet}
          sheets={workbook.sheets}
          sheetIndex={sheetIndex}
          onSelectSheet={selectSheet}
          onAddSheet={addSheetQuick}
          selection={selection}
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
        <Inspector
          sheet={sheet}
          selection={selection}
          cell={selectedCell}
          workbook={workbook}
          summary={summary}
          fileName={fileName}
          lastExport={lastExport}
        />
      </div>
      ) : (
        <OfficeDocumentView
          doc={officeDoc}
          groupIndex={officeGroup}
          onSelectGroup={setOfficeGroup}
          onEditRun={editOfficeRun}
          sourceBytes={officeSourceBytes}
          dirty={officeDirty}
        />
      )}

      {commandOpen && officeDoc === null ? (
        <CommandPanel
          specs={COMMAND_SPECS}
          currentSheet={sheet?.name ?? ''}
          history={history}
          activeResultId={activeResultId}
          onSelectResult={setActiveResultId}
          onRun={executeCommand}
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
        dirty={officeDoc === null ? dirty : officeDirty}
        notice={notice}
      />

      {dragging ? (
        <div className="dropzone" data-testid="dropzone" aria-hidden="true">
          <span>.xlsx 파일을 놓으면 엽니다</span>
        </div>
      ) : null}
    </div>
  );
}
