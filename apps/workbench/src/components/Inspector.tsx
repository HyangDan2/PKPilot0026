import { cellAddress, isFormula, workbookSummary } from '@pkpilot0026/xlsx';
import type { Cell, Sheet, Workbook } from '@pkpilot0026/xlsx';

import type { Selection } from '../App';
import { cellKind, cellKindLabel, formatCellValue } from '../lib/format';

interface InspectorProps {
  readonly sheet: Sheet | undefined;
  readonly selection: Selection;
  readonly cell: Cell | undefined;
  readonly workbook: Workbook;
}

const GATES: ReadonlyArray<{ id: string; label: string; state: string }> = [
  { id: 'B004', label: 'ExcelJS 실행 PoC', state: 'PASS' },
  { id: 'B005', label: '수식·서식 보존', state: 'PASS' },
  { id: 'B006', label: 'PPTX/DOCX 후보 비교', state: 'PASS' },
  { id: 'B007', label: 'Grid UI 라이선스', state: 'PASS' },
  { id: 'B008', label: 'Pages 배포', state: 'PASS' },
];

export function Inspector({ sheet, selection, cell, workbook }: InspectorProps): React.JSX.Element {
  const summary = workbookSummary(workbook);
  const address = cellAddress(selection.row, selection.column);
  const kind = cell === undefined ? 'empty' : cellKind(cell);
  const formula = cell !== undefined && isFormula(cell.value) ? cell.value.formula : undefined;

  const styleTags: string[] = [];
  if (cell?.style?.bold === true) styleTags.push('bold');
  if (cell?.style?.italic === true) styleTags.push('italic');
  if (cell?.style?.color !== undefined) styleTags.push(`color ${cell.style.color}`);
  if (cell?.style?.fill !== undefined) styleTags.push(`fill ${cell.style.fill}`);
  if (cell?.style?.numFmt !== undefined) styleTags.push(`numFmt ${cell.style.numFmt}`);
  if (cell?.style?.align !== undefined) styleTags.push(`align ${cell.style.align}`);

  return (
    <section className="panel panel--inspector" aria-label="검사기" data-testid="pane-inspector">
      <div className="panel__head">
        <span>검사기</span>
        <span className="panel__count">{address}</span>
      </div>
      <div className="panel__body">
        <div className="inspect">
          <section className="card" aria-label="선택 셀">
            <h2 className="card__title">
              선택 셀
              <span className="tag">{cellKindLabel(kind)}</span>
            </h2>
            <dl className="kv">
              <dt>주소</dt>
              <dd data-testid="inspector-address">{sheet?.name} · {address}</dd>
              <dt>값</dt>
              <dd data-testid="inspector-value">{cell === undefined ? '—' : formatCellValue(cell) || '—'}</dd>
              <dt>수식</dt>
              <dd>
                {formula === undefined ? (
                  <span style={{ color: 'var(--muted)' }}>없음</span>
                ) : (
                  <code data-testid="inspector-formula">={formula}</code>
                )}
              </dd>
              <dt>서식</dt>
              <dd>
                {styleTags.length === 0 ? (
                  <span style={{ color: 'var(--muted)' }}>기본</span>
                ) : (
                  <span className="tag-row">
                    {styleTags.map((tag) => (
                      <span key={tag} className="tag">{tag}</span>
                    ))}
                  </span>
                )}
              </dd>
            </dl>
          </section>

          <section className="card" aria-label="시트 정보">
            <h2 className="card__title">시트</h2>
            <dl className="kv">
              <dt>이름</dt>
              <dd>{sheet?.name ?? '—'}</dd>
              <dt>크기</dt>
              <dd>{sheet === undefined ? '—' : `${sheet.rows.length}행 × ${Math.max(0, ...sheet.rows.map((row) => row.length))}열`}</dd>
              <dt>병합</dt>
              <dd>{sheet?.merges?.length ? sheet.merges.join(', ') : '없음'}</dd>
              <dt>틀 고정</dt>
              <dd>
                {sheet?.frozen === undefined
                  ? '없음'
                  : `행 ${sheet.frozen.rows} · 열 ${sheet.frozen.columns}`}
              </dd>
            </dl>
          </section>

          <section className="card" aria-label="문서 정보">
            <h2 className="card__title">문서</h2>
            <dl className="kv">
              <dt>제목</dt>
              <dd>{workbook.meta.title ?? '—'}</dd>
              <dt>시트</dt>
              <dd>{summary.sheets}개 · 셀 {summary.cells} · 수식 {summary.formulas}</dd>
              <dt>생성</dt>
              <dd>{workbook.meta.createdAt?.slice(0, 10) ?? '—'}</dd>
              <dt>엔진</dt>
              <dd><code>{workbook.meta.generator ?? '—'}</code></dd>
            </dl>
          </section>

          <section className="card" aria-label="Gate B0 검증">
            <h2 className="card__title">Gate B0</h2>
            <ul className="gate-list">
              {GATES.map((gate) => (
                <li key={gate.id} className="gate-list__item">
                  <span className="gate-list__id">{gate.id}</span>
                  {gate.label}
                  <span className="gate-list__state">{gate.state}</span>
                </li>
              ))}
            </ul>
          </section>
        </div>
      </div>
    </section>
  );
}
