import { useRef } from 'react';

import type { XlsxObjectInventory } from '@pkpilot0026/xlsx';

import type { CapabilityView } from '../lib/inspect';
import type { EngineView, ExportView, GateView, InspectorPanelProps } from '../lib/inspector-view';
import { formatBytes } from '../lib/format';
import { useFocusTrap } from '../lib/use-focus-trap';
import { Icon } from './Icon';

export interface ValidationView {
  readonly ok: boolean;
  readonly structure: string;
  readonly checks: readonly { readonly label: string; readonly state: 'pass' | 'warn' | 'fail' }[];
  readonly warnings: readonly string[];
}

export interface UndoView {
  readonly source: 'engine' | 'snapshot' | 'none';
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly undoDepth: number;
  readonly redoDepth: number;
}

export interface InspectorExtras {
  readonly objects?: XlsxObjectInventory | null;
  readonly validation?: ValidationView | null;
  readonly undo?: UndoView | null;
  readonly unsupported?: readonly string[];
}

const STATE_LABEL: Readonly<Record<CapabilityView['state'], string>> = {
  supported: '지원',
  partial: '부분',
  unsupported: '미지원',
  preserved: '보존',
};

function CapabilityList({ items }: { readonly items: readonly CapabilityView[] }): React.JSX.Element {
  return (
    <ul className="gate-list" data-testid="inspector-capabilities">
      {items.map((item) => (
        <li key={`${item.feature}:${item.state}`} className="gate-list__item">
          <span className="gate-list__id">{item.feature}</span>
          {item.note === undefined ? null : <span className="gate-list__note">{item.note}</span>}
          <span className={`gate-list__state${item.state === 'unsupported' ? ' gate-list__state--blocked' : ''}`}>
            {STATE_LABEL[item.state]}
          </span>
        </li>
      ))}
    </ul>
  );
}

function EngineCard({ engine }: { readonly engine: EngineView }): React.JSX.Element {
  return (
    <section className="card" aria-label="엔진">
      <h2 className="card__title">엔진</h2>
      <dl className="kv">
        <dt>모듈</dt>
        <dd><code data-testid="engine-name">{engine.name}</code></dd>
        <dt>구성</dt>
        <dd>{engine.detail}</dd>
        <dt>업로드</dt>
        <dd data-testid="offline-flag">외부 전송 0건 · 전부 이 탭에서 처리</dd>
      </dl>
      <CapabilityList items={engine.capabilities} />
    </section>
  );
}

function ExportCard({ exportView }: { readonly exportView: ExportView | null }): React.JSX.Element {
  return (
    <section className="card" aria-label="내보내기 검증">
      <h2 className="card__title">내보내기 검증</h2>
      {exportView === null ? (
        <p className="card__hint" data-testid="export-status">
          아직 저장하지 않았습니다. <strong>저장</strong>을 누르면 쓰기 → 형식 검증 → 재개방 비교까지 수행합니다.
        </p>
      ) : (
        <>
          <dl className="kv" data-testid="export-status">
            <dt>파일</dt>
            <dd>{exportView.fileName}</dd>
            <dt>크기</dt>
            <dd>{formatBytes(exportView.byteLength)}</dd>
            <dt>검증</dt>
            <dd data-testid="export-verified">
              {exportView.verified ? '통과 (차이 0건)' : `차이 ${exportView.diffs.length}건`}
            </dd>
            <dt>파트</dt>
            <dd>{exportView.partNames.length}개</dd>
            <dt>소요</dt>
            <dd>{exportView.durationMs} ms</dd>
          </dl>
          {exportView.preservedSheetParts === undefined ? null : (
            <p className="card__hint" data-testid="export-preserved">
              원본 바이트 보존 {exportView.preservedSheetParts.length}개 파트 · 다시 쓴 파트{' '}
              {exportView.rewrittenParts?.length ?? 0}개
              {exportView.stylesPatched === true ? ' · styles.xml 증분' : ''}
            </p>
          )}
          {exportView.diffs.length === 0 ? null : (
            <ul className="command__warnings" data-testid="export-diffs">
              {exportView.diffs.slice(0, 8).map((diff) => (
                <li key={diff.path}>
                  {diff.path}: {diff.expected} ≠ {diff.actual}
                </li>
              ))}
            </ul>
          )}
          {exportView.warnings.length === 0 ? null : (
            <ul className="command__warnings">
              {exportView.warnings.slice(0, 6).map((warning) => (
                <li key={warning}>{warning}</li>
              ))}
            </ul>
          )}
        </>
      )}
    </section>
  );
}

function ObjectsCard({ objects }: { readonly objects: XlsxObjectInventory }): React.JSX.Element {
  const counts = Object.entries(objects.counts).filter(([, count]) => count > 0);
  return (
    <section className="card" aria-label="객체 인벤토리" data-testid="inspector-objects">
      <h2 className="card__title">객체 인벤토리</h2>
      {counts.length === 0 ? <p className="card__hint">시트에 붙은 표·차트·개체가 없습니다.</p> : null}
      <span className="tag-row">
        {counts.map(([kind, count]) => (
          <span key={kind} className="tag">
            {kind} {count}
          </span>
        ))}
      </span>
      <dl className="kv">
        <dt>표</dt>
        <dd data-testid="inspector-tables">
          {objects.tables.length === 0 ? '없음' : objects.tables.map((table) => `${table.displayName} (${table.ref})`).join(' · ')}
        </dd>
        <dt>차트</dt>
        <dd data-testid="inspector-charts">
          {objects.charts.length === 0
            ? '없음'
            : objects.charts.map((chart) => `${chart.title ?? chart.chartTypes[0] ?? '차트'} (${chart.series.length}시리즈)`).join(' · ')}
        </dd>
        <dt>편집 가능</dt>
        <dd>{objects.supportedEdits.join(' · ')}</dd>
      </dl>
      {objects.unsupported.length === 0 ? null : (
        <ul className="command__warnings">
          {objects.unsupported.map((entry) => (
            <li key={entry}>{entry}</li>
          ))}
        </ul>
      )}
    </section>
  );
}

function ValidationCard({ validation, undo, unsupported }: { readonly validation: ValidationView; readonly undo?: UndoView | null; readonly unsupported?: readonly string[] }): React.JSX.Element {
  const hasIssue = validation.checks.some((check) => check.state === 'fail');
  const hasWarn = validation.checks.some((check) => check.state === 'warn');
  const verdict = hasIssue || !validation.ok ? '실패' : hasWarn ? '확인 필요' : '통과';
  return (
    <section className="card" aria-label="검증" data-testid="inspector-validation">
      <h2 className="card__title">
        검증
        <span className={`tag${verdict === '통과' ? '' : ' tag--warn'}`}>{verdict}</span>
      </h2>
      <dl className="kv">
        <dt>구조</dt>
        <dd>{validation.structure}</dd>
        <dt>되돌리기</dt>
        <dd data-testid="inspector-undo">
          {undo === undefined || undo === null
            ? '—'
            : `${undo.canUndo ? `가능 ${undo.undoDepth}` : '없음'} · 다시 실행 ${undo.canRedo ? undo.redoDepth : 0} (${undo.source === 'engine' ? '엔진' : '스냅샷'})`}
        </dd>
      </dl>
      <ul className="gate-list">
        {validation.checks.map((check) => (
          <li key={check.label} className="gate-list__item">
            <span className="gate-list__id">{check.label}</span>
            <span className={`gate-list__state${check.state === 'fail' ? ' gate-list__state--blocked' : ''}`}>
              {check.state === 'pass' ? 'PASS' : check.state === 'warn' ? 'WARN' : 'FAIL'}
            </span>
          </li>
        ))}
      </ul>
      {validation.warnings.length === 0 ? null : (
        <ul className="command__warnings">
          {validation.warnings.map((warning) => (
            <li key={warning}>{warning}</li>
          ))}
        </ul>
      )}
      {unsupported === undefined || unsupported.length === 0 ? null : (
        <p className="card__hint" data-testid="inspector-unsupported">
          미지원(데이터는 보존): {unsupported.join(' · ')}
        </p>
      )}
    </section>
  );
}

function GatesCard({ gates }: { readonly gates: readonly GateView[] }): React.JSX.Element {
  return (
    <section className="card" aria-label="Gate B3 검증">
      <h2 className="card__title">Gate B3</h2>
      <ul className="gate-list">
        {gates.map((gate) => (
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
  );
}

export interface InspectorChromeProps {
  /** 아이콘 레일로 접힌 상태 — 버튼 하나만 남긴다(요구사항 2). */
  readonly collapsed?: boolean;
  readonly onCollapse?: () => void;
  readonly onExpand?: () => void;
  /** 모바일 드로어 상태 — Esc·포커스 트랩. */
  readonly drawerOpen?: boolean;
  readonly onCloseDrawer?: () => void;
}

/** 형식 공통 객체 검사기 (B206·B308·B313) — 개발자 모드 전용 표면. */
export function Inspector({
  model,
  engine,
  exportView,
  gates,
  extras,
  collapsed = false,
  onCollapse,
  onExpand,
  drawerOpen = false,
  onCloseDrawer,
}: InspectorPanelProps & { readonly extras?: InspectorExtras } & InspectorChromeProps): React.JSX.Element {
  const panelRef = useRef<HTMLElement>(null);
  useFocusTrap(panelRef, drawerOpen, onCloseDrawer);

  if (collapsed) {
    return (
      <aside className="panel panel--rail panel--rail-right" aria-label="검사기 (접힘)" data-testid="pane-inspector-rail">
        <button
          type="button"
          className="rail__btn"
          onClick={onExpand}
          aria-label="검사기 열기"
          title="검사기 열기"
          data-testid="panel-expand-inspector"
        >
          <Icon name="sliders" size={18} />
        </button>
        <span className="rail__label" aria-hidden="true">검사</span>
      </aside>
    );
  }

  return (
    <section className="panel panel--inspector" aria-label="검사기" data-testid="pane-inspector" ref={panelRef}>
      <div className="panel__head">
        <span>검사기</span>
        <span className="panel__actions">
          <span className="panel__count">{model.kindLabel}</span>
          {onCollapse === undefined ? null : (
            <button
              type="button"
              className="icon-btn icon-btn--xs panel__collapse"
              onClick={onCollapse}
              aria-label="검사기 접기"
              title="검사기 접기"
              data-testid="panel-collapse-inspector"
            >
              <Icon name="chevron-right" size={15} />
            </button>
          )}
          {onCloseDrawer === undefined ? null : (
            <button
              type="button"
              className="icon-btn icon-btn--xs drawer-close"
              onClick={onCloseDrawer}
              aria-label="패널 닫기"
              title="패널 닫기"
              data-testid="drawer-close-inspector"
            >
              <Icon name="close" size={15} />
            </button>
          )}
        </span>
      </div>
      <div className="panel__body">
        <div className="inspect">
          <section className="card" aria-label="선택 객체" data-testid="inspector-target" data-empty={model.empty === true ? 'true' : 'false'}>
            {model.empty === true ? (
              <h2 className="card__title" data-testid="inspector-empty">선택 없음</h2>
            ) : (
              <>
                <h2 className="card__title">
                  {model.title}
                  <span className="tag">{model.kindLabel}</span>
                </h2>
                {model.subtitle === undefined ? null : <p className="card__hint">{model.subtitle}</p>}
                <dl className="kv">
                  {model.rows.map((row) => (
                    <span key={row.label} style={{ display: 'contents' }}>
                      <dt>{row.label}</dt>
                      <dd data-testid={row.testId}>
                        {row.mono === true ? <code>{row.value}</code> : row.value}
                      </dd>
                    </span>
                  ))}
                </dl>
                {model.tags.length === 0 ? null : (
                  <span className="tag-row">
                    {model.tags.map((tag) => (
                      <span key={tag} className="tag">{tag}</span>
                    ))}
                  </span>
                )}
              </>
            )}
          </section>

          <section className="card" aria-label="지원 범위">
            <h2 className="card__title">이 형식에서 실제로 되는 것</h2>
            <CapabilityList items={model.capabilities} />
          </section>

          {extras?.objects === undefined || extras.objects === null ? null : <ObjectsCard objects={extras.objects} />}
          {extras?.validation === undefined || extras.validation === null ? null : (
            <ValidationCard validation={extras.validation} undo={extras.undo} unsupported={extras.unsupported} />
          )}
          {engine === undefined ? null : <EngineCard engine={engine} />}
          <ExportCard exportView={exportView} />
          {gates === undefined ? null : <GatesCard gates={gates} />}
        </div>
      </div>
    </section>
  );
}
