import {
  BROWSER_XLSX_CAPABILITIES,
  ENGINE_DEPENDENCIES,
  cellAddress,
  isFormula,
  styleTags,
} from '@pkpilot0026/xlsx';
import type { Cell, ExportReport, Sheet, Workbook, WorkbookSummary } from '@pkpilot0026/xlsx';

import type { Selection } from '../App';
import { cellKind, cellKindLabel, formulaDisplay, formatBytes } from '../lib/format';

interface InspectorProps {
  readonly sheet: Sheet | undefined;
  readonly selection: Selection;
  readonly cell: Cell | undefined;
  readonly workbook: Workbook;
  readonly summary: WorkbookSummary;
  readonly fileName: string;
  readonly lastExport: ExportReport | null;
}

const GATES: ReadonlyArray<{ id: string; label: string; state: 'PASS' | 'BLOCKED' }> = [
  { id: 'B101', label: '브라우저 XLSX 생성', state: 'PASS' },
  { id: 'B102', label: '로컬 열기 · 원본 보호', state: 'PASS' },
  { id: 'B103', label: '셀 읽기/쓰기 · 수식', state: 'PASS' },
  { id: 'B104', label: 'XLSX 내보내기 · 재개방', state: 'PASS' },
  { id: 'B105', label: '워크벤치 연동 · 명령 패널', state: 'PASS' },
  { id: 'B106', label: '형식 탐지(OPC 구조)', state: 'PASS' },
  { id: 'B107', label: '실동작 E2E', state: 'PASS' },
  { id: 'B108', label: 'PPTX·DOCX 엔진 연동', state: 'PASS' },
  { id: 'B109', label: 'Fixture · 단위 테스트', state: 'PASS' },
  { id: 'B110', label: 'Pages 배포', state: 'PASS' },
];

export function Inspector({
  sheet,
  selection,
  cell,
  workbook,
  summary,
  fileName,
  lastExport,
}: InspectorProps): React.JSX.Element {
  const address = cellAddress(selection.row, selection.column);
  const kind = cell === undefined ? 'empty' : cellKind(cell);
  const formula = cell !== undefined && isFormula(cell.value) ? cell.value.formula : undefined;
  const display = cell === undefined ? { text: '', computed: false } : formulaDisplay(cell, sheet);
  const tags = styleTags(cell?.style);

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
              <dd data-testid="inspector-value">
                {display.text === '' ? '—' : display.text}
                {display.computed ? <span className="tag tag--computed">계산</span> : null}
              </dd>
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
                {tags.length === 0 ? (
                  <span style={{ color: 'var(--muted)' }}>기본</span>
                ) : (
                  <span className="tag-row">
                    {tags.map((tag) => (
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
              <dt>파일</dt>
              <dd data-testid="inspector-file">{fileName}</dd>
              <dt>제목</dt>
              <dd>{workbook.meta.title ?? '—'}</dd>
              <dt>시트</dt>
              <dd>{summary.sheets}개 · 셀 {summary.cells} · 수식 {summary.formulas}</dd>
              <dt>엔진</dt>
              <dd><code>{workbook.meta.generator ?? '—'}</code></dd>
            </dl>
          </section>

          <section className="card" aria-label="엔진">
            <h2 className="card__title">엔진</h2>
            <dl className="kv">
              <dt>모듈</dt>
              <dd><code>{BROWSER_XLSX_CAPABILITIES.name}</code></dd>
              <dt>의존성</dt>
              <dd>{ENGINE_DEPENDENCIES.join(' · ')}</dd>
              <dt>업로드</dt>
              <dd data-testid="offline-flag">{'외부 전송 0건 · 전부 이 탭에서 처리'}</dd>
            </dl>
            <span className="tag-row">
              {BROWSER_XLSX_CAPABILITIES.formulas ? <span className="tag">수식</span> : null}
              {BROWSER_XLSX_CAPABILITIES.numberFormats ? <span className="tag">표시 형식</span> : null}
              {BROWSER_XLSX_CAPABILITIES.fillsAndFonts ? <span className="tag">글꼴·채움</span> : null}
              {BROWSER_XLSX_CAPABILITIES.merges ? <span className="tag">병합</span> : null}
              {BROWSER_XLSX_CAPABILITIES.frozenPanes ? <span className="tag">틀 고정</span> : null}
              {BROWSER_XLSX_CAPABILITIES.columnWidths ? <span className="tag">열 너비</span> : null}
            </span>
          </section>

          <section className="card" aria-label="내보내기 검증">
            <h2 className="card__title">내보내기 검증</h2>
            {lastExport === null ? (
              <p className="card__hint" data-testid="export-status">
                아직 저장하지 않았습니다. <strong>저장 .xlsx</strong>를 누르면 쓰기 → 형식 검증 → 재개방 비교까지
                수행합니다.
              </p>
            ) : (
              <dl className="kv" data-testid="export-status">
                <dt>파일</dt>
                <dd>{lastExport.fileName}</dd>
                <dt>크기</dt>
                <dd>{formatBytes(lastExport.byteLength)}</dd>
                <dt>검증</dt>
                <dd data-testid="export-verified">
                  {lastExport.verified ? `통과 (차이 0건)` : `차이 ${lastExport.diffs.length}건`}
                </dd>
                <dt>파트</dt>
                <dd>{lastExport.partNames.length}개 · 공유 문자열 {lastExport.sharedStrings}</dd>
                <dt>소요</dt>
                <dd>{lastExport.durationMs} ms</dd>
              </dl>
            )}
          </section>

          <section className="card" aria-label="Gate B1 검증">
            <h2 className="card__title">Gate B1</h2>
            <ul className="gate-list">
              {GATES.map((gate) => (
                <li key={gate.id} className="gate-list__item">
                  <span className="gate-list__id">{gate.id}</span>
                  {gate.label}
                  <span className={`gate-list__state${gate.state === 'BLOCKED' ? ' gate-list__state--blocked' : ''}`}>
                    {gate.state}
                  </span>
                </li>
              ))}
            </ul>
          </section>
        </div>
      </div>
    </section>
  );
}
