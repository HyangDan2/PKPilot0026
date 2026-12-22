import { useRef } from 'react';

import { useFocusTrap } from '../lib/use-focus-trap';
import { Icon } from './Icon';

export interface ContextRow {
  readonly label: string;
  readonly value: string;
  readonly mono?: boolean;
  readonly testId?: string;
}

export interface ContextAction {
  readonly id: string;
  readonly label: string;
  readonly testId: string;
  readonly disabled?: boolean;
  readonly title?: string;
  readonly onClick: () => void;
}

export interface ContextSection {
  readonly id: string;
  readonly title: string;
  readonly rows?: readonly ContextRow[];
  readonly actions?: readonly ContextAction[];
  readonly hint?: string;
}

interface ContextPanelProps {
  readonly sections: readonly ContextSection[];
  readonly onClose: () => void;
  /** 모바일 드로어로 열린 상태 — Esc·포커스 트랩이 켜진다. */
  readonly drawerOpen: boolean;
  readonly onCloseDrawer: () => void;
}

/**
 * 컨텍스트 속성 패널 (R1.3 Gate 1) — 일반 모드에서 필요할 때만 여는 오른쪽 패널.
 *
 * 내용은 App이 현재 선택(셀/슬라이드·도형/문단·표)과 엔진 읽기 값으로 구성하고,
 * 모든 동작 버튼은 실제 엔진 op(공용 엔진 경유)만 연결한다. 개발자 검사기와 별개라
 * 일반 모드에는 개발자 표면이 드러나지 않는다.
 */
export function ContextPanel({ sections, onClose, drawerOpen, onCloseDrawer }: ContextPanelProps): React.JSX.Element {
  const panelRef = useRef<HTMLElement>(null);
  useFocusTrap(panelRef, drawerOpen, onCloseDrawer);

  return (
    <aside className="panel panel--context" aria-label="속성" data-testid="context-inspector" ref={panelRef}>
      <div className="panel__head">
        <span>속성</span>
        <span className="panel__actions">
          <button
            type="button"
            className="icon-btn icon-btn--xs panel__collapse"
            onClick={onClose}
            aria-label="속성 패널 닫기"
            title="속성 패널 닫기"
            data-testid="context-close"
          >
            <Icon name="close" size={15} />
          </button>
          <button
            type="button"
            className="icon-btn icon-btn--xs drawer-close"
            onClick={onCloseDrawer}
            aria-label="패널 닫기"
            title="패널 닫기"
            data-testid="drawer-close-context"
          >
            <Icon name="close" size={15} />
          </button>
        </span>
      </div>
      <div className="panel__body context__body">
        {sections.map((section) => (
          <section key={section.id} className="context__section" data-testid={`context-section-${section.id}`}>
            <h2 className="context__title">{section.title}</h2>
            {section.rows !== undefined && section.rows.length > 0 ? (
              <dl className="kv context__kv">
                {section.rows.map((row) => (
                  <div key={row.label} className="context__row" data-testid={row.testId}>
                    <dt>{row.label}</dt>
                    <dd className={row.mono === true ? 'context__mono' : undefined}>{row.value}</dd>
                  </div>
                ))}
              </dl>
            ) : null}
            {section.actions !== undefined && section.actions.length > 0 ? (
              <div className="context__actions">
                {section.actions.map((action) => (
                  <button
                    key={action.id}
                    type="button"
                    className="btn btn--tiny"
                    data-testid={action.testId}
                    disabled={action.disabled === true}
                    title={action.title ?? action.label}
                    onClick={action.onClick}
                  >
                    {action.label}
                  </button>
                ))}
              </div>
            ) : null}
            {section.hint === undefined ? null : <p className="context__hint">{section.hint}</p>}
          </section>
        ))}
      </div>
    </aside>
  );
}
