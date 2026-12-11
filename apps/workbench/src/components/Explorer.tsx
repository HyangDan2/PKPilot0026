import type { Workbook } from '@pkpilot0026/xlsx';

import type { FileInfo } from '../App';
import { formatBytes } from '../lib/format';

interface ExplorerProps {
  readonly workbook: Workbook;
  readonly sheetIndex: number;
  readonly onSelectSheet: (index: number) => void;
  readonly onAddSheet: () => void;
  readonly fileName: string;
  readonly fileInfo: FileInfo | null;
  readonly dirty: boolean;
}

const PACKAGE_GROUPS: ReadonlyArray<{ owner: string; items: readonly { name: string; note: string }[] }> = [
  {
    owner: 'B',
    items: [
      { name: 'xlsx (browser engine)', note: '동작' },
      { name: 'xlsx (exceljs driver)', note: 'Node' },
    ],
  },
  {
    owner: 'A',
    items: [
      { name: 'contracts', note: 'placeholder' },
      { name: 'core', note: 'placeholder' },
      { name: 'opc', note: 'placeholder' },
      { name: 'pptx', note: 'placeholder' },
      { name: 'docx', note: 'placeholder' },
    ],
  },
];

export function Explorer({
  workbook,
  sheetIndex,
  onSelectSheet,
  onAddSheet,
  fileName,
  fileInfo,
  dirty,
}: ExplorerProps): React.JSX.Element {
  return (
    <section className="panel panel--explorer" aria-label="탐색기" data-testid="pane-explorer">
      <div className="panel__head">
        <span>탐색기</span>
        <span className="panel__count">{workbook.sheets.length} 시트</span>
      </div>
      <div className="panel__body">
        <ul className="tree">
          <li className="tree__group">워크북</li>
          {workbook.sheets.map((sheet, index) => (
            <li key={sheet.name}>
              <button
                type="button"
                className="tree__item"
                aria-current={index === sheetIndex}
                onClick={() => onSelectSheet(index)}
                data-testid={`tree-sheet-${index}`}
              >
                <span
                  className="tree__dot"
                  style={sheet.tabColor === undefined ? undefined : { background: sheet.tabColor }}
                  aria-hidden="true"
                />
                {sheet.name}
                <span className="tree__meta">{sheet.rows.length}행</span>
              </button>
            </li>
          ))}
          <li>
            <button type="button" className="tree__item tree__item--action" onClick={onAddSheet} data-testid="tree-add-sheet">
              <span className="tree__plus" aria-hidden="true">+</span>
              시트 추가
            </button>
          </li>

          <li className="tree__group">파일</li>
          <li>
            <span className="tree__item tree__item--static" data-testid="explorer-file">
              <span className={`tree__dot${dirty ? ' tree__dot--dirty' : ''}`} aria-hidden="true" />
              {fileName}
              <span className="tree__meta">{dirty ? '편집됨' : '저장됨'}</span>
            </span>
          </li>
          <li>
            <span className="tree__item tree__item--static">
              <span className="tree__dot" aria-hidden="true" />
              {fileInfo === null ? '메모리 모델' : `${formatBytes(fileInfo.bytes)} · 열기`}
              <span className="tree__meta">{fileInfo === null ? '—' : 'OPC'}</span>
            </span>
          </li>

          {PACKAGE_GROUPS.map((group) => (
            <li key={group.owner}>
              <ul className="tree" aria-label={`Pickle ${group.owner} 패키지`}>
                <li className="tree__group">패키지 · Pickle {group.owner}</li>
                {group.items.map((item) => (
                  <li key={item.name}>
                    <span className="tree__item tree__item--static">
                      <span className="tree__dot" aria-hidden="true" />
                      {item.name}
                      <span className="tree__meta">{item.note}</span>
                    </span>
                  </li>
                ))}
              </ul>
            </li>
          ))}
        </ul>
      </div>
    </section>
  );
}
