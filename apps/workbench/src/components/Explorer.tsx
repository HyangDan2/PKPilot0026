import type { Workbook } from '@pkpilot0026/xlsx';

interface ExplorerProps {
  readonly workbook: Workbook;
  readonly sheetIndex: number;
  readonly onSelectSheet: (index: number) => void;
}

const PACKAGE_GROUPS: ReadonlyArray<{ owner: string; items: readonly string[] }> = [
  { owner: 'A', items: ['contracts', 'core', 'opc', 'pptx', 'docx'] },
  { owner: 'B', items: ['xlsx'] },
];

export function Explorer({ workbook, sheetIndex, onSelectSheet }: ExplorerProps): React.JSX.Element {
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

          <li className="tree__group">파일</li>
          <li>
            <span className="tree__item tree__item--static">
              <span className="tree__dot" aria-hidden="true" />
              demo-workbook.xlsx
              <span className="tree__meta">fixture</span>
            </span>
          </li>
          <li>
            <span className="tree__item tree__item--static">
              <span className="tree__dot" aria-hidden="true" />
              demo-workbook.json
              <span className="tree__meta">모델</span>
            </span>
          </li>

          {PACKAGE_GROUPS.map((group) => (
            <li key={group.owner}>
              <ul className="tree" aria-label={`Pickle ${group.owner} 패키지`}>
                <li className="tree__group">패키지 · Pickle {group.owner}</li>
                {group.items.map((name) => (
                  <li key={name}>
                    <span className="tree__item tree__item--static">
                      <span className="tree__dot" aria-hidden="true" />
                      @pkpilot0026/{name}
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
