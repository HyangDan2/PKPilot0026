import { cellAddress } from '@pkpilot0026/xlsx';

import type { Notice, Selection } from '../App';

interface StatusBarProps {
  readonly sheetName: string;
  readonly selection: Selection;
  readonly sheetIndex: number;
  readonly sheetCount: number;
  readonly zoom: number;
  readonly fileName: string;
  readonly dirty: boolean;
  readonly notice: Notice | null;
  /** XLSX 화면에서만 셀 주소를 보여 준다. */
  readonly showCell?: boolean;
}

export function StatusBar({
  sheetName,
  selection,
  sheetIndex,
  sheetCount,
  zoom,
  fileName,
  dirty,
  notice,
  showCell = true,
}: StatusBarProps): React.JSX.Element {
  return (
    <footer className="status" data-testid="status-bar">
      <span className="status__item">
        <span className="status__strong">{fileName}</span>
        <span>{dirty ? '편집됨' : '저장됨'}</span>
      </span>
      <span className="status__item">
        {sheetName}
        <span>
          시트 {sheetIndex + 1}/{sheetCount}
        </span>
      </span>
      {showCell ? (
        <span className="status__item">
          셀 <span className="status__strong">{cellAddress(selection.row, selection.column)}</span>
        </span>
      ) : null}
      <span className="status__spacer" />
      {notice === null ? null : (
        <span
          className={`status__item status__notice${notice.kind === 'error' ? ' status__notice--error' : ''}`}
          data-testid="status-notice"
          role="status"
        >
          {notice.text}
        </span>
      )}
      <span className="status__item">확대 {zoom}%</span>
      <span className="status__item status__item--hide-sm">Office Standalone R1.0 · WO-0001B</span>
    </footer>
  );
}
