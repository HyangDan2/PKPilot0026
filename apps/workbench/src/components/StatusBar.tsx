import { cellAddress } from '@pkpilot0026/xlsx';

import type { Selection } from '../App';

interface StatusBarProps {
  readonly sheetName: string;
  readonly selection: Selection;
  readonly sheetIndex: number;
  readonly sheetCount: number;
  readonly zoom: number;
}

export function StatusBar({
  sheetName,
  selection,
  sheetIndex,
  sheetCount,
  zoom,
}: StatusBarProps): React.JSX.Element {
  return (
    <footer className="status" data-testid="status-bar">
      <span className="status__item">
        <span className="status__strong">{sheetName}</span>
        <span>
          시트 {sheetIndex + 1}/{sheetCount}
        </span>
      </span>
      <span className="status__item">
        셀 <span className="status__strong">{cellAddress(selection.row, selection.column)}</span>
      </span>
      <span className="status__spacer" />
      <span className="status__item">확대 {zoom}%</span>
      <span className="status__item status__item--hide-sm">Office Standalone R1.0 · WO-0000B</span>
    </footer>
  );
}
