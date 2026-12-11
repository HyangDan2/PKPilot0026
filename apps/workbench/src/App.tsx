import { useCallback, useMemo, useState } from 'react';

import { createDemoWorkbook } from '@pkpilot0026/xlsx/demo';
import { sheetToCsv } from '@pkpilot0026/xlsx';
import type { Workbook } from '@pkpilot0026/xlsx';

import { Explorer } from './components/Explorer';
import { Header } from './components/Header';
import { Inspector } from './components/Inspector';
import { Preview } from './components/Preview';
import { StatusBar } from './components/StatusBar';
import { Toolbar } from './components/Toolbar';
import { useTheme } from './lib/theme';

export type Pane = 'explorer' | 'preview' | 'inspector';

export interface Selection {
  readonly row: number;
  readonly column: number;
}

/** 데모 워크북 — `npm run poc:xlsx`가 만드는 fixture와 같은 모델(`demo.ts` 단일 원천). */
const WORKBOOK: Workbook = createDemoWorkbook();
const SAMPLE_SHEET = Math.max(
  0,
  WORKBOOK.sheets.findIndex((sheet) => sheet.name === '매출 요약'),
);

function countFormulas(workbook: Workbook): number {
  let count = 0;
  for (const sheet of workbook.sheets) {
    for (const row of sheet.rows) {
      for (const cell of row) {
        if (typeof cell.value === 'object' && cell.value !== null && 'formula' in cell.value) count += 1;
      }
    }
  }
  return count;
}

export function App(): React.JSX.Element {
  const { theme, toggleTheme } = useTheme();
  const [sheetIndex, setSheetIndex] = useState(SAMPLE_SHEET);
  const [selection, setSelection] = useState<Selection>({ row: 1, column: 5 });
  const [zoom, setZoom] = useState(100);
  const [pane, setPane] = useState<Pane>('preview');

  const sheet = WORKBOOK.sheets[sheetIndex] ?? WORKBOOK.sheets[0];
  const selectedCell = useMemo(
    () => sheet?.rows[selection.row]?.[selection.column],
    [sheet, selection],
  );

  const selectSheet = useCallback((index: number) => {
    setSheetIndex(index);
    setSelection({ row: 1, column: 0 });
  }, []);

  const exportCsv = useCallback(() => {
    if (sheet === undefined) return;
    const csv = sheetToCsv(sheet, { bom: true });
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = `${sheet.name}.csv`;
    anchor.click();
    URL.revokeObjectURL(url);
  }, [sheet]);

  return (
    <div className="app">
      <Header
        theme={theme}
        onToggleTheme={toggleTheme}
        sheetCount={WORKBOOK.sheets.length}
        formulaCount={countFormulas(WORKBOOK)}
      />
      <Toolbar
        pane={pane}
        onPaneChange={setPane}
        zoom={zoom}
        onZoomChange={setZoom}
        onExportCsv={exportCsv}
        sheetName={sheet?.name ?? '—'}
      />
      <div className="layout" data-pane={pane} data-testid="workbench-layout">
        <Explorer workbook={WORKBOOK} sheetIndex={sheetIndex} onSelectSheet={selectSheet} />
        <Preview
          sheet={sheet}
          sheets={WORKBOOK.sheets}
          sheetIndex={sheetIndex}
          onSelectSheet={selectSheet}
          selection={selection}
          onSelectCell={setSelection}
          zoom={zoom}
        />
        <Inspector sheet={sheet} selection={selection} cell={selectedCell} workbook={WORKBOOK} />
      </div>
      <StatusBar
        sheetName={sheet?.name ?? '—'}
        selection={selection}
        sheetIndex={sheetIndex}
        sheetCount={WORKBOOK.sheets.length}
        zoom={zoom}
      />
    </div>
  );
}
