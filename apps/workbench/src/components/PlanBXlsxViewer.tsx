import { useEffect, useRef, useState } from 'react';
import {
  CellValueType,
  HorizontalAlign,
  LocaleType,
  createUniver,
  mergeLocales,
  type ICellData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
} from '@univerjs/presets';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import UniverPresetSheetsCoreKoKR from '@univerjs/preset-sheets-core/locales/ko-KR';
import '@univerjs/preset-sheets-core/lib/index.css';
import { isFormula, type Cell, type Sheet, type Workbook } from '@pkpilot0026/xlsx';

export interface PlanBXlsxViewerProps {
  readonly workbook: Workbook;
  readonly fileName: string;
  readonly sheetIndex?: number;
  readonly onSwitchToGrid?: () => void;
}

function colLettersToIndex(letters: string): number {
  let index = 0;
  for (let i = 0; i < letters.length; i += 1) {
    index = index * 26 + (letters.charCodeAt(i) - 64);
  }
  return index - 1;
}

function parseA1Range(ref: string): IRange | null {
  const match = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i.exec(ref.trim());
  if (match === null) return null;
  const startColumn = colLettersToIndex((match[1] ?? 'A').toUpperCase());
  const startRow = Math.max(0, Number.parseInt(match[2] ?? '1', 10) - 1);
  const endColumn = match[3] !== undefined ? colLettersToIndex(match[3].toUpperCase()) : startColumn;
  const endRow = match[4] !== undefined ? Math.max(0, Number.parseInt(match[4], 10) - 1) : startRow;
  return {
    startRow: Math.min(startRow, endRow),
    endRow: Math.max(startRow, endRow),
    startColumn: Math.min(startColumn, endColumn),
    endColumn: Math.max(startColumn, endColumn),
  };
}

function convertCellStyle(cell: Cell): IStyleData | undefined {
  const s = cell.style;
  if (s === undefined) return undefined;
  const out: IStyleData = {};
  let hasAny = false;
  if (s.bold === true) {
    out.bl = 1;
    hasAny = true;
  }
  if (s.italic === true) {
    out.it = 1;
    hasAny = true;
  }
  if (s.underline === true) {
    out.ul = { s: 1 };
    hasAny = true;
  }
  if (s.color !== undefined && s.color !== '') {
    out.cl = { rgb: s.color };
    hasAny = true;
  }
  if (s.fill !== undefined && s.fill !== '') {
    out.bg = { rgb: s.fill };
    hasAny = true;
  }
  if (s.align === 'left') {
    out.ht = HorizontalAlign.LEFT;
    hasAny = true;
  } else if (s.align === 'center') {
    out.ht = HorizontalAlign.CENTER;
    hasAny = true;
  } else if (s.align === 'right') {
    out.ht = HorizontalAlign.RIGHT;
    hasAny = true;
  }
  if (s.fontFamily !== undefined && s.fontFamily !== '') {
    out.ff = s.fontFamily;
    hasAny = true;
  }
  if (s.fontSizePt !== undefined && Number.isFinite(s.fontSizePt)) {
    out.fs = s.fontSizePt;
    hasAny = true;
  }
  if (s.numFmt !== undefined && s.numFmt !== '') {
    out.n = { pattern: s.numFmt };
    hasAny = true;
  }
  return hasAny ? out : undefined;
}

function convertCell(cell: Cell): ICellData | null {
  const style = convertCellStyle(cell);
  const val = cell.value;

  if (isFormula(val)) {
    const out: ICellData = {
      f: val.formula.startsWith('=') ? val.formula : `=${val.formula}`,
    };
    if (val.result !== undefined && val.result !== null) {
      if (typeof val.result === 'number') {
        out.v = val.result;
        out.t = CellValueType.NUMBER;
      } else if (typeof val.result === 'boolean') {
        out.v = val.result ? 1 : 0;
        out.t = CellValueType.BOOLEAN;
      } else {
        out.v = String(val.result);
        out.t = CellValueType.STRING;
      }
    }
    if (style !== undefined) out.s = style;
    return out;
  }

  if (val === null || val === undefined || val === '') {
    return style !== undefined ? { s: style } : null;
  }

  const out: ICellData = {};
  if (typeof val === 'number') {
    out.v = val;
    out.t = CellValueType.NUMBER;
  } else if (typeof val === 'boolean') {
    out.v = val ? 1 : 0;
    out.t = CellValueType.BOOLEAN;
  } else {
    out.v = String(val);
    out.t = CellValueType.STRING;
  }
  if (style !== undefined) out.s = style;
  return out;
}

export function workbookToUniverData(workbook: Workbook, fileName: string): Partial<IWorkbookData> {
  const sheetOrder: string[] = [];
  const sheets: Record<string, Partial<IWorksheetData>> = {};

  const sourceSheets: readonly Sheet[] =
    workbook.sheets.length > 0 ? workbook.sheets : [{ name: 'Sheet1', rows: [] }];

  sourceSheets.forEach((sheet, idx) => {
    const id = `sheet-${idx + 1}`;
    sheetOrder.push(id);

    const cellData: Record<number, Record<number, ICellData>> = {};
    let maxCol = 20;

    sheet.rows.forEach((row, r) => {
      if (row.length > maxCol) maxCol = row.length;
      let rowObj: Record<number, ICellData> | undefined;
      row.forEach((cell, c) => {
        const converted = convertCell(cell);
        if (converted !== null) {
          if (rowObj === undefined) {
            rowObj = {};
            cellData[r] = rowObj;
          }
          rowObj[c] = converted;
        }
      });
    });

    const mergeData: IRange[] = [];
    for (const ref of sheet.merges ?? []) {
      const parsed = parseA1Range(ref);
      if (parsed !== null) mergeData.push(parsed);
    }

    const columnData: Record<number, { w?: number; hd?: number }> = {};
    (sheet.columns ?? []).forEach((col, c) => {
      const entry: { w?: number; hd?: number } = {};
      if (col.width !== undefined && Number.isFinite(col.width)) {
        entry.w = Math.max(24, Math.round(col.width * 7.5));
      }
      if (col.hidden === true) {
        entry.hd = 1;
      }
      if (entry.w !== undefined || entry.hd !== undefined) {
        columnData[c] = entry;
      }
    });

    const ws: Partial<IWorksheetData> = {
      id,
      name: sheet.name || `Sheet${idx + 1}`,
      rowCount: Math.max(100, sheet.rows.length + 30),
      columnCount: Math.max(26, maxCol + 10),
      cellData,
      ...(mergeData.length > 0 ? { mergeData } : {}),
      ...(Object.keys(columnData).length > 0 ? { columnData } : {}),
      ...(sheet.frozen !== undefined
        ? {
            freeze: {
              xSplit: sheet.frozen.columns,
              ySplit: sheet.frozen.rows,
              startRow: sheet.frozen.rows,
              startColumn: sheet.frozen.columns,
            },
          }
        : {}),
      ...(sheet.tabColor !== undefined ? { tabColor: sheet.tabColor } : {}),
    };
    sheets[id] = ws;
  });

  return {
    id: `wb-${fileName}`,
    name: fileName,
    appVersion: '0.1.0',
    locale: LocaleType.KO_KR,
    sheetOrder,
    sheets,
  };
}

/**
 * Plan B Univer Canvas 스프레드시트 뷰어/편집기 (`@univerjs/presets` + `@univerjs/preset-sheets-core`).
 *
 * 지연 로딩 청크로 분리되어 초기 번들에 포함되지 않으며, 100% 로컬 에어갭 동작한다.
 */
export default function PlanBXlsxViewer({
  workbook,
  fileName,
  onSwitchToGrid,
}: PlanBXlsxViewerProps): React.JSX.Element {
  const containerRef = useRef<HTMLDivElement>(null);
  const [errorMsg, setErrorMsg] = useState<string>('');

  useEffect(() => {
    const container = containerRef.current;
    if (container === null) return;

    setErrorMsg('');
    let disposeFn: (() => void) | null = null;

    try {
      const { univer, univerAPI } = createUniver({
        locale: LocaleType.KO_KR,
        locales: {
          [LocaleType.KO_KR]: mergeLocales(UniverPresetSheetsCoreKoKR),
        },
        presets: [
          UniverSheetsCorePreset({
            container,
            header: true,
            toolbar: true,
            disableAutoFocus: true,
          }),
        ],
      });

      const data = workbookToUniverData(workbook, fileName);
      univerAPI.createWorkbook(data);
      disposeFn = () => {
        try {
          univer.dispose();
        } catch {
          // ignore dispose errors
        }
      };
    } catch (cause) {
      setErrorMsg(cause instanceof Error ? cause.message : String(cause));
    }

    return () => {
      disposeFn?.();
      container.innerHTML = '';
    };
  }, [workbook, fileName]);

  if (errorMsg !== '') {
    return (
      <div className="planb-viewer planb-viewer--error" data-testid="planb-xlsx-error" role="alert">
        <p>Univer 캔버스를 초기화하지 못했습니다: {errorMsg}</p>
        {onSwitchToGrid !== undefined ? (
          <button type="button" className="btn btn--tiny" onClick={onSwitchToGrid}>
            편집 그리드로 전환
          </button>
        ) : null}
      </div>
    );
  }

  return (
    <div className="planb-viewer planb-viewer--xlsx" data-testid="planb-xlsx-viewer">
      <div ref={containerRef} className="planb-xlsx__container" />
    </div>
  );
}
