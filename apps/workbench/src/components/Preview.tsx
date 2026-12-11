import { useCallback } from 'react';

import { cellAddress, columnLabel, isFormula } from '@pkpilot0026/xlsx';
import type { Cell, Sheet } from '@pkpilot0026/xlsx';

import type { Selection } from '../App';
import { alignmentFor, formatCellValue } from '../lib/format';

interface PreviewProps {
  readonly sheet: Sheet | undefined;
  readonly sheets: readonly Sheet[];
  readonly sheetIndex: number;
  readonly onSelectSheet: (index: number) => void;
  readonly selection: Selection;
  readonly onSelectCell: (selection: Selection) => void;
  readonly zoom: number;
}

function cellStyle(cell: Cell): React.CSSProperties {
  const style: React.CSSProperties = {};
  if (cell.style?.bold === true) style.fontWeight = 650;
  if (cell.style?.italic === true) style.fontStyle = 'italic';
  if (cell.style?.color !== undefined) style.color = cell.style.color;
  if (cell.style?.fill !== undefined) style.background = cell.style.fill;
  return style;
}

export function Preview({
  sheet,
  sheets,
  sheetIndex,
  onSelectSheet,
  selection,
  onSelectCell,
  zoom,
}: PreviewProps): React.JSX.Element {
  const rowCount = sheet?.rows.length ?? 0;
  const columnCount = sheet?.rows.reduce((max, row) => Math.max(max, row.length), 0) ?? 0;

  const handleKeyDown = useCallback(
    (event: React.KeyboardEvent<HTMLDivElement>) => {
      const deltas: Record<string, { row: number; column: number }> = {
        ArrowUp: { row: -1, column: 0 },
        ArrowDown: { row: 1, column: 0 },
        ArrowLeft: { row: 0, column: -1 },
        ArrowRight: { row: 0, column: 1 },
      };
      const delta = deltas[event.key];
      if (delta === undefined) return;
      event.preventDefault();
      onSelectCell({
        row: Math.min(Math.max(selection.row + delta.row, 0), Math.max(rowCount - 1, 0)),
        column: Math.min(Math.max(selection.column + delta.column, 0), Math.max(columnCount - 1, 0)),
      });
    },
    [columnCount, onSelectCell, rowCount, selection],
  );

  return (
    <section className="panel panel--preview sheet" aria-label="미리보기" data-testid="pane-preview">
      <div className="sheet__bar" role="tablist" aria-label="시트">
        {sheets.map((item, index) => (
          <button
            key={item.name}
            type="button"
            role="tab"
            className="sheet__tab"
            aria-selected={index === sheetIndex}
            onClick={() => onSelectSheet(index)}
            data-testid={`sheet-tab-${index}`}
          >
            <span
              className="sheet__tab-dot"
              style={item.tabColor === undefined ? undefined : { background: item.tabColor }}
              aria-hidden="true"
            />
            {item.name}
          </button>
        ))}
      </div>

      <div
        className="sheet__scroll"
        tabIndex={0}
        onKeyDown={handleKeyDown}
        style={{ '--zoom': zoom / 100 } as React.CSSProperties}
        aria-label={`${sheet?.name ?? ''} 시트 표`}
      >
        {sheet === undefined ? (
          <p className="grid__empty">표시할 시트가 없습니다.</p>
        ) : (
          <table className="grid" data-testid="sheet-grid">
            <thead>
              <tr>
                <th aria-label="행 머리글" />
                {Array.from({ length: columnCount }, (_, column) => (
                  <th key={column} scope="col">
                    {columnLabel(column)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {sheet.rows.map((row, rowIndex) => (
                <tr key={rowIndex}>
                  <th scope="row">{rowIndex + 1}</th>
                  {Array.from({ length: columnCount }, (_, column) => {
                    const cell = row[column];
                    const isSelected = selection.row === rowIndex && selection.column === column;
                    const value = cell === undefined ? '' : formatCellValue(cell);
                    const align = cell === undefined ? 'left' : alignmentFor(cell);
                    return (
                      <td
                        key={column}
                        data-selected={isSelected}
                        style={cell === undefined ? undefined : cellStyle(cell)}
                        onClick={() => onSelectCell({ row: rowIndex, column })}
                        aria-label={cellAddress(rowIndex, column)}
                      >
                        <button
                          type="button"
                          className={`grid__cell${align === 'right' ? ' grid__cell--num' : ''}${align === 'center' ? ' grid__cell--center' : ''}`}
                          tabIndex={isSelected ? 0 : -1}
                        >
                          <span>{value}</span>
                          {cell !== undefined && isFormula(cell.value) ? (
                            <span className="grid__formula" title={`=${cell.value.formula}`}>
                              ƒ
                            </span>
                          ) : null}
                        </button>
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </section>
  );
}
