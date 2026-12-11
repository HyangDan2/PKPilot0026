import type { CapabilityView } from '../lib/inspect';
import type { EngineView, ExportView, GateView, InspectorPanelProps } from '../lib/inspector-view';
import { formatBytes } from '../lib/format';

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

function GatesCard({ gates }: { readonly gates: readonly GateView[] }): React.JSX.Element {
  return (
    <section className="card" aria-label="Gate B2 검증">
      <h2 className="card__title">Gate B2</h2>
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

/** 형식 공통 객체 검사기 (B206). */
export function Inspector({ model, engine, exportView, gates }: InspectorPanelProps): React.JSX.Element {
  return (
    <section className="panel panel--inspector" aria-label="검사기" data-testid="pane-inspector">
      <div className="panel__head">
        <span>검사기</span>
        <span className="panel__count">{model.kindLabel}</span>
      </div>
      <div className="panel__body">
        <div className="inspect">
          <section className="card" aria-label="선택 객체" data-testid="inspector-target">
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
          </section>

          <section className="card" aria-label="지원 범위">
            <h2 className="card__title">이 형식에서 실제로 되는 것</h2>
            <CapabilityList items={model.capabilities} />
          </section>

          {engine === undefined ? null : <EngineCard engine={engine} />}
          <ExportCard exportView={exportView} />
          {gates === undefined ? null : <GatesCard gates={gates} />}
        </div>
      </div>
    </section>
  );
}
