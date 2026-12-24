import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from 'react';

// 패널과 함께 지연 로딩되는 전용 스타일 — 꺼진 Workbench의 기본 CSS를 늘리지 않는다.
import '../styles/mcp-panel.css';

import {
  MCP_OFFICE_MODULE_VERSION,
  type McpManifestSummary,
  type McpPermission,
  type McpRegisterFileRequest,
} from '../lib/mcp/contract';
import {
  CONNECTION_PHASE_LABEL,
  MODULE_STATE_LABEL,
  McpIntegrationController,
} from '../lib/mcp/controller';
import { detectMcpHostBridge } from '../lib/mcp/host';
import { loadOfficeMcpManifest } from '../lib/mcp/manifest';
import { formatBytes } from '../lib/format';
import { useFocusTrap } from '../lib/use-focus-trap';
import { Icon } from './Icon';

interface McpPanelProps {
  /** 현재 열린 문서(없으면 null) — 세션 파일 등록 후보. */
  readonly currentFile: McpRegisterFileRequest | null;
  readonly onClose: () => void;
}

const PERMISSION_LABEL: Readonly<Record<McpPermission, string>> = {
  allow: '허용(allow)',
  ask: '승인(ask)',
  deny: '거부(deny)',
};

/**
 * MCP 연동 (선택 모듈) 설정 패널 — WO-PK0026-R20-0001-REV00 B 범위.
 *
 * - 기본은 꺼짐. 꺼짐 상태의 Workbench는 MCP·네트워크 없이 R1.3과 똑같이 동작한다.
 * - 도구 manifest/권한 요약은 `adapters/mcp` 기술자에서 나온 정적 데이터라 브라우저 단독
 *   빌드에서도 보인다.
 * - 모듈 등록/해제·연결/재연결/취소·세션 파일 등록은 **네이티브 호스트 브리지가 있을 때만**
 *   동작한다. 브라우저 단독 빌드에서는 안내만 보여 주고 어떤 실행도 시도하지 않는다.
 */
export function McpPanel({ currentFile, onClose }: McpPanelProps): React.JSX.Element {
  const dialogRef = useRef<HTMLDivElement>(null);
  useFocusTrap(dialogRef, true, onClose);

  const [controller] = useState(
    () => new McpIntegrationController({ bridge: detectMcpHostBridge() }),
  );
  const subscribe = useCallback((listener: () => void) => controller.subscribe(listener), [controller]);
  const getSnapshot = useCallback(() => controller.getState(), [controller]);
  const state = useSyncExternalStore(subscribe, getSnapshot, getSnapshot);

  const [manifest, setManifest] = useState<McpManifestSummary | null>(null);
  const [manifestError, setManifestError] = useState<string | null>(null);

  // 패널을 다시 열었을 때, 켜져 있고 호스트가 있으면 현재 호스트 상태를 새로 읽는다.
  useEffect(() => {
    const initial = controller.getState();
    if (initial.enabled && initial.host.present) void controller.refresh();
  }, [controller]);

  useEffect(() => {
    let cancelled = false;
    void loadOfficeMcpManifest()
      .then((summary) => {
        if (!cancelled) setManifest(summary);
      })
      .catch((cause: unknown) => {
        if (!cancelled) {
          setManifestError(cause instanceof Error ? cause.message : String(cause));
        }
      });
    return () => {
      cancelled = true;
    };
  }, []);

  const idle = state.busy === 'idle';
  const canHostAction = state.enabled && state.host.present && idle;
  const connecting = state.connection.state === 'connecting' || state.connection.state === 'reconnecting';
  const canCancel = state.enabled && state.host.present && (state.busy === 'connecting' || state.busy === 'reconnecting');
  const moduleRegistered = state.module.state !== 'NOT_REGISTERED';
  const permissionCounts = manifest?.permissionCounts ?? { allow: 0, ask: 0, deny: 0 };

  const registerFile = (): void => {
    if (currentFile === null) return;
    void controller.registerFile(currentFile);
  };

  return (
    <div className="guard" data-testid="mcp-panel-root">
      <div
        className="guard__dialog mcp-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="mcp-panel-title"
        data-testid="mcp-panel"
        ref={dialogRef}
      >
        <div className="mcp-head">
          <h2 className="guard__title" id="mcp-panel-title">
            MCP 연동 (선택 모듈)
          </h2>
          <button
            type="button"
            className="icon-btn"
            aria-label="MCP 연동 닫기"
            title="닫기"
            data-testid="mcp-close"
            onClick={onClose}
          >
            <Icon name="close" size={16} />
          </button>
        </div>
        <p className="guard__detail">
          Office Common Engine은 그대로이고, 이 패널은 선택 모듈인 Office MCP Module의 상태와 권한
          정책만 보여 줍니다. 꺼짐 상태의 Workbench는 MCP·네트워크 없이 R1.3과 동일하게 동작합니다.
        </p>

        <section className="mcp-section" aria-label="MCP 연동 켜기와 끄기">
          <div className="mcp-row">
            <span className="mcp-row__label">MCP 연동</span>
            <button
              type="button"
              role="switch"
              aria-checked={state.enabled}
              className={`btn${state.enabled ? ' btn--accent' : ''}`}
              data-testid="mcp-toggle"
              onClick={() => void controller.setEnabled(!state.enabled)}
            >
              {state.enabled ? '켜짐' : '꺼짐'}
            </button>
          </div>
          <p className="mcp-note" data-testid="mcp-enable-note">
            {state.enabled
              ? 'MCP 연동이 켜져 있습니다 — 선택 모듈과만 연결하며, 독립 실행 기능에는 관여하지 않습니다.'
              : '꺼짐 — 독립 실행(오프라인)은 MCP 없이 그대로 동작합니다.'}
          </p>
          <div className="mcp-row">
            <span className="mcp-row__label">네이티브 호스트</span>
            <span data-testid="mcp-host-status" data-present={state.host.present ? 'true' : 'false'}>
              {state.host.present
                ? `${state.host.name ?? 'native'} ${state.host.version ?? ''}`.trim()
                : '없음 — 브라우저 단독 실행'}
            </span>
          </div>
          {state.host.present ? null : (
            <p className="mcp-note mcp-note--warn" data-testid="mcp-native-only-note">
              브라우저 단독 빌드는 셸 명령이나 로컬 서버를 실행하지 않습니다. 모듈 등록·연결·파일
              등록은 네이티브 호스트(데스크톱 셸)에서만 가능합니다.
            </p>
          )}
        </section>

        <section className="mcp-section" data-testid="mcp-module-section" aria-label="모듈 등록과 상태">
          <h3 className="mcp-section__title">모듈</h3>
          <dl className="mcp-kv">
            <div>
              <dt>모듈 ID</dt>
              <dd data-testid="mcp-module-id">{state.module.moduleId}</dd>
            </div>
            <div>
              <dt>버전</dt>
              <dd data-testid="mcp-module-version">{state.module.version}</dd>
            </div>
            <div>
              <dt>상태</dt>
              <dd data-testid="mcp-module-state" data-state={state.module.state}>
                {state.module.state} · {MODULE_STATE_LABEL[state.module.state]}
              </dd>
            </div>
            <div>
              <dt>도구</dt>
              <dd data-testid="mcp-module-toolcount">{state.module.toolCount}개</dd>
            </div>
          </dl>
          <div className="mcp-actions">
            <button
              type="button"
              className="btn"
              data-testid="mcp-register"
              disabled={!canHostAction}
              onClick={() => void controller.registerModule()}
            >
              모듈 등록
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-unregister"
              disabled={!canHostAction || !moduleRegistered}
              onClick={() => void controller.unregisterModule()}
            >
              등록 해제
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-refresh"
              disabled={!canHostAction}
              onClick={() => void controller.refresh()}
            >
              상태 새로고침
            </button>
          </div>
        </section>

        <section className="mcp-section" data-testid="mcp-connection-section" aria-label="MCP 연결 상태">
          <h3 className="mcp-section__title">연결</h3>
          <p className="mcp-row" data-testid="mcp-connection-row">
            <span className="mcp-row__label">상태</span>
            <span data-testid="mcp-connection-state" data-state={state.connection.state}>
              {CONNECTION_PHASE_LABEL[state.connection.state]} ({state.connection.state})
            </span>
            <span className="mcp-note" data-testid="mcp-connection-generation">
              세대 {state.connection.generation ?? '—'}
            </span>
          </p>
          {state.connection.lastError === null ? null : (
            <p className="guard__error" role="alert" data-testid="mcp-connection-error">
              {state.connection.lastError.code}: {state.connection.lastError.message}
              {state.connection.lastError.documentUnchanged === true ? ' · 문서 무변경' : ''}
            </p>
          )}
          <div className="mcp-actions">
            <button
              type="button"
              className="btn"
              data-testid="mcp-connect"
              disabled={!canHostAction || connecting || state.connection.state === 'connected'}
              onClick={() => void controller.connect()}
            >
              연결
            </button>
            <button
              type="button"
              className="btn"
              data-testid="mcp-reconnect"
              disabled={!canHostAction}
              onClick={() => void controller.reconnect()}
            >
              재연결
            </button>
            <button
              type="button"
              className="btn btn--danger"
              data-testid="mcp-cancel"
              disabled={!canCancel}
              onClick={() => void controller.cancel()}
            >
              취소
            </button>
          </div>
        </section>

        <section className="mcp-section" data-testid="mcp-file-section" aria-label="세션 파일 등록">
          <h3 className="mcp-section__title">파일 등록</h3>
          <p className="mcp-note" data-testid="mcp-current-file">
            {currentFile === null
              ? '열린 문서 없음'
              : `${currentFile.fileName} · ${formatBytes(currentFile.byteLength)} · ${
                  currentFile.documentId === null ? '문서 ID 없음(미저장 세션)' : currentFile.documentId
                }`}
          </p>
          <div className="mcp-actions">
            <button
              type="button"
              className="btn"
              data-testid="mcp-register-file"
              disabled={!canHostAction || currentFile === null}
              onClick={registerFile}
            >
              현재 문서 등록
            </button>
          </div>
          {state.files.length === 0 ? (
            <p className="mcp-note" data-testid="mcp-file-list-empty">
              등록된 세션 파일 없음
            </p>
          ) : (
            <ul className="mcp-files" data-testid="mcp-file-list">
              {state.files.map((file) => (
                <li key={file.fileId} data-testid={`mcp-file-${file.fileId}`}>
                  <code>{file.fileId}</code> · {file.fileName} · {formatBytes(file.byteLength)}
                </li>
              ))}
            </ul>
          )}
        </section>

        {state.feedback === null ? null : (
          <p
            className={`mcp-feedback mcp-feedback--${state.feedback.kind}`}
            role={state.feedback.kind === 'error' ? 'alert' : 'status'}
            data-testid="mcp-feedback"
            data-kind={state.feedback.kind}
            data-code={state.feedback.code ?? ''}
          >
            {state.feedback.text}
          </p>
        )}

        <section className="mcp-section" data-testid="mcp-manifest-section" aria-label="도구 manifest와 권한 정책">
          <h3 className="mcp-section__title">
            도구 manifest · 권한 정책{' '}
            <span className="chip chip--wide" data-testid="mcp-manifest-candidate">
              A 계약 정렬 · office@{MCP_OFFICE_MODULE_VERSION}
            </span>
          </h3>
          {manifest === null ? (
            <p className="mcp-note" data-testid="mcp-manifest-loading">
              {manifestError === null ? '도구 목록 불러오는 중…' : `도구 목록을 불러오지 못했습니다: ${manifestError}`}
            </p>
          ) : (
            <>
              <p className="mcp-counts" data-testid="mcp-manifest-summary">
                <span>
                  전체 <strong data-testid="mcp-tool-count">{manifest.toolCount}</strong>개 (엔진{' '}
                  <span data-testid="mcp-engine-count">{manifest.engineCount}</span> · 생명주기{' '}
                  <span data-testid="mcp-lifecycle-count">{manifest.lifecycleCount}</span>)
                </span>
                <span data-testid="mcp-format-counts">
                  xlsx {manifest.formatCounts.xlsx} · pptx {manifest.formatCounts.pptx} · docx{' '}
                  {manifest.formatCounts.docx} · 생명주기 {manifest.formatCounts.all}
                </span>
                <span data-testid="mcp-perm-allow" data-perm="allow">
                  {PERMISSION_LABEL.allow} {permissionCounts.allow}
                </span>
                <span data-testid="mcp-perm-ask" data-perm="ask">
                  {PERMISSION_LABEL.ask} {permissionCounts.ask}
                </span>
                <span data-testid="mcp-perm-deny" data-perm="deny">
                  {PERMISSION_LABEL.deny} {permissionCounts.deny}
                </span>
              </p>
              <p className="mcp-note" data-testid="mcp-policy-note">
                정본 정책(@pkpilot0026/office-mcp-module): read/validate/session allow · mutation/create
                ask(host 승인 훅) · delete deny · external-send/미등록 deny. 도구 이름은 functionId의 '.' →
                '_' 기계적 투영(예: pptx_text_set). 출처: office-mcp-module registry · 모듈{' '}
                {manifest.moduleId}@{manifest.moduleVersion} · 도구 manifest {manifest.toolManifestVersion} ·
                계약 {manifest.contractVersion} · digest {manifest.digest.slice(0, 16)}…
              </p>
              <ul className="mcp-tools" data-testid="mcp-tool-list">
                {manifest.tools.map((tool) => (
                  <li
                    key={tool.name}
                    data-testid={`mcp-tool-${tool.name}`}
                    data-permission={tool.permission}
                    data-effect={tool.effect}
                    data-kind={tool.kind}
                    data-destructive={tool.destructive ? 'true' : 'false'}
                    data-function-id={tool.functionId ?? ''}
                    title={`${tool.permissionReason} · functionId ${tool.functionId ?? '—'}`}
                  >
                    <code>{tool.name}</code>
                    <span className="mcp-badge" data-perm={tool.permission}>
                      {tool.permission}
                    </span>
                    <span className="mcp-tool__title">{tool.titleKo}</span>
                  </li>
                ))}
              </ul>
            </>
          )}
        </section>
      </div>
    </div>
  );
}
